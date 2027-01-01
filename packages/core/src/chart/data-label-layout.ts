import { labelSourceText, wordShadowOfHeldSpaces } from './chart-number-format.js';
import type { ChartLabelSource } from './chart-number-format.js';
import type { ChartManualLayout } from '../types/chart';
import { resolveManualLayoutRect } from './layout.js';

export interface DataLabelRect {
  x: number;
  y: number;
  w: number;
  h: number;
}

export type DataLabelAnchor =
  | {
      kind: 'point'; x: number; y: number; position?: string; markerGap?: number;
      /** Place the label as Office does in 2-D charts ({@link placeOfficeLabel}). */
      office?: boolean;
    }
  | { kind: 'box'; rect: DataLabelRect; position?: string }
  | {
      /** A pie slice: centre and radius of the pie, the canvas angle through the
       * middle of the slice, the angle it takes and its way out of the pie. */
      kind: 'slice';
      x: number; y: number; radius: number; angle: number; sweep: number; explosion: number;
      /** Anything but the two ends is the automatic place. */
      position: string;
      /** The text boxes of the labels at the automatic place so far, by the angle of
       * their slice. */
      placed: Map<number, DataLabelRect>;
      /** The chart without its title and legend, which the automatic place keeps free. */
      room: DataLabelRect;
      office: true;
    }
  | {
      kind: 'bar';
      rect: DataLabelRect;
      orientation: 'vertical' | 'horizontal';
      negative: boolean;
      position?: string;
      office?: boolean;
      stacked?: boolean;
      /** `rect` is the bar as the plot does not cut it. The label moves into the
       * bounds rather than be cut, before a manual layout shifts it (inferred). */
      held?: boolean;
      /** Distance of an outside label's box from the end of the bar, else half
       * the font size. */
      gapPx?: number;
    };

export interface DataLabelPlacement {
  x: number;
  y: number;
  textAlign: CanvasTextAlign;
  textBaseline: CanvasTextBaseline;
  maxWidth: number;
  maxHeight: number;
  clip: DataLabelRect;
  /** Resolved authored/automatic label box before clipping. */
  rect: DataLabelRect;
  /** Manual layout moved the label box from its automatic position. */
  manualPositionChanged: boolean;
}

const finiteRect = (rect: DataLabelRect): boolean =>
  [rect.x, rect.y, rect.w, rect.h].every(Number.isFinite) && rect.w > 0 && rect.h > 0;

function intersection(a: DataLabelRect, b: DataLabelRect): DataLabelRect | null {
  const x = Math.max(a.x, b.x);
  const y = Math.max(a.y, b.y);
  const right = Math.min(a.x + a.w, b.x + b.w);
  const bottom = Math.min(a.y + a.h, b.y + b.h);
  if (right <= x || bottom <= y) return null;
  // `x + w - x` can end just below `w`, which would leave no room for a text
  // measured to fill the rectangle, so an uncut side keeps its length.
  const span = (from: number, to: number, start: number, length: number): number =>
    from === start && to === start + length ? length : to - from;
  return { x, y, w: span(x, right, a.x, a.w), h: span(y, bottom, a.y, a.h) };
}

function clamp(value: number, min: number, max: number): number {
  return Math.min(Math.max(value, min), max);
}

/** The widest label box takes this part of the chart's width: a fifth. */
const OFFICE_LABEL_WIDTH_PARTS = 5;

/** Room for the text of a label in a 2-D chart: the box with its insets takes at
 * most a fifth of the chart's width and half of its height, the other way round
 * when it is turned by 90 degrees. Measured in PDFs of Word, PowerPoint and Excel
 * for Windows. At least one line and one em are left (inferred). A word or number
 * wider than that is broken inside: PowerPoint draws "355.00" in 20 pt as "355." and
 * "00" in a chart 234 pt wide, and Word "Research" in two parts in one of 160 pt. */
export function officeLabelRoom(
  chart: { w: number; h: number },
  insets: { left: number; top: number; right: number; bottom: number },
  radians: number,
  fontSizePx: number,
  /** The widest text of a label that does not follow Office, which has no highest. */
  ownWidth?: number,
): { maxWidth: number; maxHeight: number } {
  if (ownWidth !== undefined) return { maxWidth: Math.max(fontSizePx, ownWidth), maxHeight: Number.MAX_VALUE };
  const turned = Math.abs(Math.cos(radians)) < 1e-6;
  return {
    maxWidth: Math.max(fontSizePx, (turned ? chart.h / 2 : chart.w / OFFICE_LABEL_WIDTH_PARTS) - insets.left - insets.right),
    maxHeight: Math.max(fontSizePx * 1.15, (turned ? chart.w / OFFICE_LABEL_WIDTH_PARTS : chart.h / 2) - insets.top - insets.bottom),
  };
}

/** Distances between the box of a label and its bar, or the marker of its point.
 * A point without a marker counts as one of 5 pt. */
const OFFICE_LABEL_GAP_PT = 3;
const OFFICE_LABEL_MARKER_RADIUS_PT = 2.5;

/** The automatic place on a slice of more than 180 degrees, as a part of the radius.
 * Not an Office rule: Office moves these labels off the ray in a way not yet known. */
const LARGE_SLICE_LABEL_RADIUS = 0.88;

/** An automatic label outside the pie stands at most this many em from the rim of its
 * slice. Office goes to 3.4 in 62 pies, and farther only in one with six names on
 * slices of 5 degrees; here a label is rather left out than read as another's. */
const LABEL_REACH_EM = 3.5;

/** The centre of the box of a pie label, from PDFs of Office for Windows, or null
 * if there is no free place. The ends are fitted to 134 labels of Word, each within
 * 1.4 pt; 627 of PowerPoint at the inner end are within 0.4 pt. The automatic place
 * on slices up to 180 degrees is fitted to labels of PowerPoint. On 22 charts of
 * PowerPoint drawn after the rule 74 of 151 such labels are within 5 pt and 96 within
 * 10 pt: Office moves many of them off the ray through the middle of the slice or
 * keeps them inside, in a way not yet known. */
function officeSliceLabelCentre(
  { x: cx, y: cy, radius, angle, sweep, explosion, position, placed, room }: Extract<DataLabelAnchor, { kind: 'slice' }>,
  w: number,
  h: number,
  ptToPx: number,
  fontSizePx: number,
  moved: boolean,
): { x: number; y: number } | null {
  const [dx, dy] = [Math.cos(angle), Math.sin(angle)];
  const [ax, ay] = [Math.abs(dx), Math.abs(dy)];
  const at = (r: number): { x: number; y: number } => ({
    x: cx + (r + explosion) * dx, y: cy + (r + explosion) * dy,
  });
  // Beside the pie the label touches a circle with the middle of a side, above and
  // below it with a corner or its middle.
  const beside = (circle: number, turn = 0): { x: number; y: number } => {
    const [ux, uy] = [Math.cos(angle + turn), Math.sin(angle + turn)];
    const [bx, by] = [Math.abs(ux), Math.abs(uy)];
    return {
      x: cx + explosion * dx + circle * ux + Math.sign(ux) * Math.min(1, 3 * bx / by) * w / 2,
      y: cy + explosion * dy + circle * uy + Math.sign(uy) * Math.min(1, by / bx) * h / 2,
    };
  };
  // The ray through the middle of the slice leaves the label just inside the rim.
  if (position === 'inEnd') return at(0.963 * radius - Math.min(w / ax, h / ay) / 2);
  if (position === 'outEnd') return beside(1.042 * radius);
  const [tw, th] = [w / 2 - 3 * ptToPx, h / 2 - 1.5 * ptToPx];
  const place = (c: { x: number; y: number }): { x: number; y: number } => {
    if (!moved) placed.set(angle, { x: c.x - tw, y: c.y - th, w: 2 * tw, h: 2 * th });
    return c;
  };
  if (sweep > Math.PI + 1e-6) return place(at(LARGE_SLICE_LABEL_RADIUS * radius));
  // A label that the file moves away counts from its own place, whatever is there.
  const others = moved ? [] : [...placed].filter(([slice]) => slice !== angle)
    .map(([slice, box]) => ({ slice, box, x: box.x + box.w / 2, y: box.y + box.h / 2 }));
  const free = (c: { x: number; y: number }): boolean => !others.some(({ box, x, y }) =>
    Math.abs(c.x - x) < tw + box.w / 2 && Math.abs(c.y - y) < th + box.h / 2);
  // Inside, the far corner of the box is on the rim, if the text fits the slice. A
  // box that is wider than the pie has no such place (NaN).
  const across = (ax * w + ay * h) / 2;
  const inner = Math.sqrt(across ** 2 - (w * w + h * h) / 4 + (0.99 * radius) ** 2) - across;
  const fits = (part: number): boolean => inner > 0 && free(at(inner))
    && [[tw, th], [tw, -th], [-tw, th], [-tw, -th]].every(([px, py]) =>
      (inner + part * (px * dx + py * dy)) * Math.sin(sweep / 2)
        >= part * Math.abs(py * dx - px * dy) * Math.cos(sweep / 2));
  if (fits(1)) return place(at(inner));
  // Outside, the edge of the room moves the label along the rim of the pie. An
  // authored offset counts from the place before that (one label of PowerPoint).
  const outside = (turn: number, out: number): { x: number; y: number } => {
    let { x, y } = beside(1.01 * radius + out, turn);
    const held = clamp(y, room.y + h / 2, Math.max(room.y + h / 2, room.y + room.h - h / 2));
    if (held !== y) {
      y = held;
      const near = Math.max(0, Math.abs(y - cy) - h / 2);
      if (near < radius && !moved) {
        x = cx + Math.sign(Math.cos(angle + turn))
          * Math.max(Math.abs(x - cx), w / 2 + Math.sqrt(radius ** 2 - near ** 2));
      }
    }
    return { x: clamp(x, room.x + w / 2, Math.max(room.x + w / 2, room.x + room.w - w / 2)), y };
  };
  // In the way of another, it goes to the nearest free place that still belongs to its
  // slice: near its rim, and around the pie in the order of the slices.
  const rim = at(radius);
  const turned = (from: number, to: number): number => Math.sin(to - from);
  const belongs = (c: { x: number; y: number }): boolean =>
    Math.hypot(Math.max(0, Math.abs(c.x - rim.x) - tw), Math.max(0, Math.abs(c.y - rim.y) - th))
      <= LABEL_REACH_EM * fontSizePx
    && others.every(({ slice, x, y }) => Math.cos(slice - angle) < 0
      || turned(slice, angle) * turned(Math.atan2(y - cy, x - cx), Math.atan2(c.y - cy, c.x - cx)) > 0);
  const wanted = outside(0, 0);
  let best: { x: number; y: number } | null = moved ? wanted : null;
  let shortest = moved ? 0 : Infinity;
  for (let turn = 0; turn <= 20 && shortest > 0; turn = turn > 0 ? -turn : 1 - turn) {
    for (let step = 0; step <= 10; step++) {
      const c = outside(turn * Math.PI / 60, step * h / 4);
      const way = Math.hypot(c.x - wanted.x, c.y - wanted.y);
      if (way < shortest && free(c) && belongs(c)) [best, shortest] = [c, way];
    }
  }
  // Without one it stays inside, if at least half of it fits the slice, as for all 640
  // labels that Office keeps inside, or is left out.
  best ??= fits(0.5) ? at(inner) : null;
  return best && place(best);
}

/** The box of a label as Office places it in 2-D charts, whatever its text size
 * (PDFs of Word, PowerPoint and Excel for Windows). A label inside a bar that is
 * too short for it keeps its distance from the base and passes the end. The whole
 * box stays in `bounds`, also when the file moves it. Text that may not wrap runs
 * over both sides of the widest box. */
function placeOfficeLabel(
  anchor: Exclude<DataLabelAnchor, { kind: 'box' }>,
  bounds: DataLabelRect,
  { w, h }: { w: number; h: number },
  ptToPx: number,
  manualLayout: ChartManualLayout | undefined,
  chart: DataLabelRect,
  fontSizePx: number,
  widest = chart.w / OFFICE_LABEL_WIDTH_PARTS,
): DataLabelPlacement | null {
  let x: number;
  let y: number;
  const boxWidth = Math.min(w, widest);
  if (anchor.kind === 'point') {
    ({ x, y } = anchor);
    const gap = OFFICE_LABEL_GAP_PT * ptToPx
      + (anchor.markerGap || OFFICE_LABEL_MARKER_RADIUS_PT * ptToPx);
    switch (anchor.position ?? 'r') {
      case 'l': x -= gap + boxWidth / 2; break;
      case 't': y -= gap + h / 2; break;
      case 'b': y += gap + h / 2; break;
      case 'ctr': case 'inEnd': case 'bestFit': break;
      default: x += gap + boxWidth / 2;
    }
  } else if (anchor.kind === 'slice') {
    const centre = officeSliceLabelCentre(anchor, boxWidth, h, ptToPx, fontSizePx, manualLayout != null);
    if (!centre) return null;
    ({ x, y } = centre);
  } else {
    const { rect, position } = anchor;
    const vertical = anchor.orientation === 'vertical';
    if (!((vertical ? rect.w : rect.h) > 0)) return null;
    const start = vertical ? rect.y : rect.x;
    const length = vertical ? rect.h : rect.w;
    // The direction from the base of the bar to its end.
    const out = vertical === anchor.negative ? 1 : -1;
    const base = out > 0 ? start : start + length;
    const end = base + out * length;
    const reach = (vertical ? h : boxWidth) / 2 + OFFICE_LABEL_GAP_PT * ptToPx;
    let at = end + out * reach;
    if (position === 'inBase' || position === 'inEnd' || position === 'ctr') {
      at = position === 'inBase' ? base + out * reach : position === 'inEnd' ? end - out * reach : (base + end) / 2;
      // The label of a single bar keeps its distance from the base and rather passes
      // the end; in a stack it passes either.
      if (!anchor.stacked && (at - base) * out < reach) at = base + out * reach;
    }
    x = vertical ? rect.x + rect.w / 2 : at;
    y = vertical ? at : rect.y + rect.h / 2;
  }
  const hold = (box: DataLabelRect): DataLabelRect => ({
    ...box,
    x: Math.max(bounds.x, Math.min(box.x, bounds.x + bounds.w - box.w)),
    y: Math.max(bounds.y, Math.min(box.y, bounds.y + bounds.h - box.h)),
  });
  const automatic = hold({ x: x - w / 2, y: y - h / 2, w, h });
  const moved = manualLayout ? resolveManualLayoutRect(manualLayout, chart, automatic) : automatic;
  if (!moved || !finiteRect(moved) || !finiteRect(bounds)) return null;
  const rect = hold(moved);
  return {
    x: rect.x + rect.w / 2,
    y: rect.y + rect.h / 2,
    textAlign: 'center',
    textBaseline: 'middle',
    maxWidth: rect.w,
    maxHeight: rect.h,
    clip: bounds,
    rect,
    manualPositionChanged: rect.x !== automatic.x || rect.y !== automatic.y,
  };
}

/**
 * Resolve the shared, intentionally simple chart data-label anchor.
 *
 * OOXML defines position tokens but not their exact automatic geometry. We use
 * one half-em inset for every family, keep authored manual layout ahead of the
 * automatic anchor, and bound the result to the caller's plot/slice rectangle.
 * An inside-bar label is omitted when the bar cannot contain one text line.
 * Labels of 2-D charts follow {@link placeOfficeLabel} instead.
 */
export function resolveDataLabelPlacement(
  anchor: DataLabelAnchor,
  bounds: DataLabelRect,
  textSize: { w: number; h: number },
  fontSizePx: number,
  manualLayout?: ChartManualLayout,
  layoutReferenceRect: DataLabelRect = bounds,
  ptToPx = 1,
  /** {@link officeLabelRoom} had a width of its own: the box takes all of its text. */
  ownWidth?: number,
): DataLabelPlacement | null {
  if (anchor.kind !== 'box' && anchor.office) {
    return placeOfficeLabel(
      anchor, bounds, textSize, ptToPx, manualLayout, layoutReferenceRect, fontSizePx,
      ownWidth === undefined ? undefined : Infinity,
    );
  }
  if (!finiteRect(bounds) || !finiteRect(layoutReferenceRect) ||
      !Number.isFinite(fontSizePx) || fontSizePx <= 0 ||
      ![textSize.w, textSize.h].every(Number.isFinite) || textSize.w < 0 || textSize.h <= 0) {
    return null;
  }

  const inset = fontSizePx * 0.5;
  let constraint = bounds;
  let x: number;
  let y: number;
  let clipWithoutReanchoring = false;
  let textAlign: CanvasTextAlign = 'center';
  let textBaseline: CanvasTextBaseline = 'middle';

  if (anchor.kind === 'point') {
    if (![anchor.x, anchor.y, anchor.markerGap ?? 0].every(Number.isFinite)) return null;
    const gap = inset + Math.max(0, anchor.markerGap ?? 0);
    x = anchor.x;
    y = anchor.y;
    switch (anchor.position ?? 'r') {
      case 'l': x -= gap + textSize.w / 2; textAlign = 'right'; break;
      case 't': y -= gap + textSize.h / 2; textBaseline = 'bottom'; break;
      case 'b': y += gap + textSize.h / 2; textBaseline = 'top'; break;
      case 'ctr': case 'inEnd': case 'bestFit': break;
      default: x += gap + textSize.w / 2; textAlign = 'left'; break;
    }
  } else if (anchor.kind === 'box') {
    if (![anchor.rect.x, anchor.rect.y, anchor.rect.w, anchor.rect.h].every(Number.isFinite) ||
        anchor.rect.w <= 0 || anchor.rect.h <= 0) return null;
    const box = intersection(anchor.rect, bounds);
    if (!box) return null;
    const pos = anchor.position ?? 'ctr';
    x = box.x + box.w / 2;
    y = box.y + box.h / 2;
    if (pos === 'inBase') {
      constraint = { x: box.x + inset, y: box.y + inset, w: box.w - inset, h: box.h - inset };
      x = constraint.x + textSize.w / 2;
      y = constraint.y + textSize.h / 2;
      textAlign = 'left';
      textBaseline = 'top';
    } else if (pos === 'inEnd') {
      constraint = { x: box.x + inset, y: box.y, w: box.w - inset, h: box.h - inset };
      x = constraint.x + textSize.w / 2;
      y = constraint.y + constraint.h - textSize.h / 2;
      textAlign = 'left';
      textBaseline = 'bottom';
    } else if (pos === 'l') {
      constraint = { x: box.x + inset, y: box.y + inset, w: box.w - inset, h: box.h - inset * 2 };
      x = constraint.x + textSize.w / 2;
      textAlign = 'left';
    } else if (pos === 'r' || pos === 'outEnd') {
      constraint = { x: box.x, y: box.y + inset, w: box.w - inset, h: box.h - inset * 2 };
      x = constraint.x + constraint.w - textSize.w / 2;
      textAlign = 'right';
    } else if (pos === 't') {
      constraint = { x: box.x + inset, y: box.y + inset, w: box.w - inset * 2, h: box.h - inset };
      y = constraint.y + textSize.h / 2;
      textBaseline = 'top';
    } else if (pos === 'b') {
      constraint = { x: box.x + inset, y: box.y, w: box.w - inset * 2, h: box.h - inset };
      y = constraint.y + constraint.h - textSize.h / 2;
      textBaseline = 'bottom';
    } else {
      constraint = {
        x: box.x + inset,
        y: box.y + inset,
        w: box.w - inset * 2,
        h: box.h - inset * 2,
      };
    }
  } else {
    if (![anchor.rect.x, anchor.rect.y, anchor.rect.w, anchor.rect.h].every(Number.isFinite) ||
        anchor.rect.w < 0 || anchor.rect.h < 0) return null;
    const pos = anchor.position ?? 'outEnd';
    const inside = pos === 'inBase' || pos === 'inEnd' || pos === 'ctr';
    clipWithoutReanchoring = !inside;
    if (inside && !anchor.held) {
      const bar = intersection(anchor.rect, bounds);
      if (!bar) return null;
      constraint = bar;
    } else if ((anchor.orientation === 'vertical' && anchor.rect.w <= 0) ||
               (anchor.orientation === 'horizontal' && anchor.rect.h <= 0)) {
      return null;
    }
    const cx = anchor.rect.x + anchor.rect.w / 2;
    const cy = anchor.rect.y + anchor.rect.h / 2;
    x = cx;
    y = cy;
    if (anchor.orientation === 'vertical') {
      const end = anchor.negative ? anchor.rect.y + anchor.rect.h : anchor.rect.y;
      const base = anchor.negative ? anchor.rect.y : anchor.rect.y + anchor.rect.h;
      if (pos === 'inBase') {
        y = base + (anchor.negative ? 1 : -1) * (inset + textSize.h / 2);
        textBaseline = anchor.negative ? 'top' : 'bottom';
      } else if (pos === 'inEnd') {
        y = end + (anchor.negative ? -1 : 1) * (inset + textSize.h / 2);
        textBaseline = anchor.negative ? 'bottom' : 'top';
      } else if (pos !== 'ctr') {
        y = end + (anchor.negative ? 1 : -1) * ((anchor.gapPx ?? inset) + textSize.h / 2);
        textBaseline = anchor.negative ? 'top' : 'bottom';
      }
    } else {
      const end = anchor.negative ? anchor.rect.x : anchor.rect.x + anchor.rect.w;
      const base = anchor.negative ? anchor.rect.x + anchor.rect.w : anchor.rect.x;
      if (pos === 'inBase') {
        x = base + (anchor.negative ? -1 : 1) * (inset + textSize.w / 2);
        textAlign = anchor.negative ? 'right' : 'left';
      } else if (pos === 'inEnd') {
        x = end + (anchor.negative ? 1 : -1) * (inset + textSize.w / 2);
        textAlign = anchor.negative ? 'left' : 'right';
      } else if (pos !== 'ctr') {
        x = end + (anchor.negative ? -1 : 1) * (inset + textSize.w / 2);
        textAlign = anchor.negative ? 'right' : 'left';
      }
    }
  }

  if (anchor.kind === 'bar' && anchor.held && !clipWithoutReanchoring) {
    // An inside label may use the length of the whole bar. That room follows the
    // label into the bounds, so a cut bar keeps its label.
    const room = (at: number, size: number, start: number, length: number, low: number, extent: number) => {
      const half = Math.min(size, length) / 2;
      const span = Math.min(length, extent);
      const center = clamp(at, start + half, start + length - half);
      return { center, from: clamp(center - span / 2, low, low + extent - span), span };
    };
    const { rect } = anchor;
    const across = intersection(anchor.orientation === 'vertical'
      ? { ...rect, y: bounds.y, h: bounds.h } : { ...rect, x: bounds.x, w: bounds.w }, bounds);
    if (!across) return null;
    if (anchor.orientation === 'vertical') {
      const along = room(y, textSize.h, rect.y, rect.h, bounds.y, bounds.h);
      y = along.center;
      constraint = { ...across, y: along.from, h: along.span };
    } else {
      const along = room(x, textSize.w, rect.x, rect.w, bounds.x, bounds.w);
      x = along.center;
      constraint = { ...across, x: along.from, w: along.span };
    }
  }

  const minLineWidth = Math.max(2, fontSizePx * 0.5);
  const minLineHeight = Math.max(2, fontSizePx * 0.9);
  if (constraint.w < minLineWidth || constraint.h < minLineHeight) return null;

  let resolved = {
    x: x - Math.min(textSize.w, constraint.w) / 2,
    y: y - Math.min(textSize.h, constraint.h) / 2,
    w: Math.min(textSize.w, constraint.w),
    h: Math.min(textSize.h, constraint.h),
  };
  if (anchor.kind === 'bar' && anchor.held) {
    resolved.x = clamp(resolved.x, constraint.x, constraint.x + constraint.w - resolved.w);
    resolved.y = clamp(resolved.y, constraint.y, constraint.y + constraint.h - resolved.h);
  }
  let manualPositionChanged = false;
  if (manualLayout) {
    const manual = resolveManualLayoutRect(manualLayout, layoutReferenceRect, resolved);
    if (!manual) return null;
    manualPositionChanged = manual.x !== resolved.x || manual.y !== resolved.y;
    resolved = manual;
    textAlign = 'center';
    textBaseline = 'middle';
    const visibleManual = intersection(manual, bounds);
    if (!visibleManual) return null;
    constraint = visibleManual;
    if (constraint.w < minLineWidth || constraint.h < minLineHeight) return null;
  }

  const fittedW = Math.min(Math.max(minLineWidth, resolved.w), constraint.w);
  const fittedH = Math.min(Math.max(minLineHeight, resolved.h), constraint.h);
  const halfW = fittedW / 2;
  const halfH = fittedH / 2;
  const centerX = (clipWithoutReanchoring || manualLayout)
    ? resolved.x + resolved.w / 2
    : clamp(resolved.x + resolved.w / 2, constraint.x + halfW, constraint.x + constraint.w - halfW);
  const centerY = (clipWithoutReanchoring || manualLayout)
    ? resolved.y + resolved.h / 2
    : clamp(resolved.y + resolved.h / 2, constraint.y + halfH, constraint.y + constraint.h - halfH);
  if (![centerX, centerY].every(Number.isFinite)) return null;
  const drawX = textAlign === 'left' ? centerX - halfW : textAlign === 'right' ? centerX + halfW : centerX;
  const drawY = textBaseline === 'top' ? centerY - halfH : textBaseline === 'bottom' ? centerY + halfH : centerY;
  return {
    x: drawX,
    y: drawY,
    textAlign,
    textBaseline,
    maxWidth: constraint.w,
    maxHeight: constraint.h,
    clip: constraint,
    rect: resolved,
    manualPositionChanged,
  };
}

const MAX_LABEL_CHARS = 4096;
const MAX_LABEL_LINES = 4;

function elide(
  text: string,
  maxWidth: number,
  measure: (value: string) => number,
): string {
  if (measure(text) <= maxWidth) return text;
  const ellipsis = '…';
  if (measure(ellipsis) > maxWidth) return '';
  let lo = 0;
  const characters = Array.from(text);
  let hi = characters.length;
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (measure(`${characters.slice(0, mid).join('')}${ellipsis}`) <= maxWidth) lo = mid;
    else hi = mid - 1;
  }
  return `${characters.slice(0, lo).join('')}${ellipsis}`;
}

export function boundDataLabelText(text: string): { value: string; truncated: boolean } {
  let value = '';
  let count = 0;
  for (const character of text) {
    if (count >= MAX_LABEL_CHARS) return { value, truncated: true };
    value += character;
    count++;
  }
  return { value, truncated: false };
}

/** The words of `paragraph` at the token boundaries of its `shadow`. */
function heldWords(paragraph: string, shadow: string): string[] {
  const words: string[] = [];
  for (const match of shadow.matchAll(/\S+\s*|\s+/g)) {
    words.push(paragraph.substr(match.index, match[0].length));
  }
  return words;
}

/** Shared bounded wrapping/elision for all automatic chart data labels. */
export function fitDataLabelLines(
  text: ChartLabelSource,
  maxWidth: number,
  maxHeight: number,
  lineHeight: number,
  measure: (value: string) => number,
  /** As Office does in 2-D charts: only the height limits the lines, and the
   * space after a word may stand beyond the line. */
  office = false,
): string[] {
  if (![maxWidth, maxHeight, lineHeight].every(Number.isFinite) ||
      maxWidth <= 0 || maxHeight < lineHeight || lineHeight <= 0) return [];
  const lineLimit = Math.max(1, Math.min(office ? Infinity : MAX_LABEL_LINES, Math.floor(maxHeight / lineHeight)));
  const bounded = boundDataLabelText(labelSourceText(text));
  // A group separator the number format generated is not a word boundary,
  // even when it is a space (fr-FR U+202F): words are found on a shadow of
  // the text in which those positions are not spaces. Everything is measured
  // and painted from the text itself, and a token too wide for the line is
  // split by code point as always. A plain string has no such position.
  const shadow = typeof text === 'string'
    ? null : wordShadowOfHeldSpaces(bounded.value, text.heldBreaks);
  const paragraphs = bounded.value.split(/\r?\n/);
  // The shadow differs from the text only at held spaces, never at a line
  // break, so it splits into the same paragraphs: one pass, no offsets.
  const shadowParagraphs = shadow === null ? null : shadow.split(/\r?\n/);
  const lines: string[] = [];
  let truncated = bounded.truncated;
  const splitMeasuredToken = (token: string): string[] => {
    const chunks: string[] = [];
    let chunk = '';
    for (const character of Array.from(token)) {
      const candidate = `${chunk}${character}`;
      if (chunk && measure(candidate) > maxWidth) {
        chunks.push(chunk);
        chunk = character;
      } else {
        chunk = candidate;
      }
    }
    if (chunk) chunks.push(chunk);
    return chunks.filter(value => measure(value) <= maxWidth);
  };
  for (const [paragraphIndex, paragraph] of paragraphs.entries()) {
    if (measure(paragraph) <= maxWidth) {
      lines.push(paragraph);
      continue;
    }
    const words = shadowParagraphs === null
      ? paragraph.match(/\S+\s*|\s+/g) ?? []
      : heldWords(paragraph, shadowParagraphs[paragraphIndex]);
    if (words.length <= 1) {
      lines.push(...splitMeasuredToken(paragraph));
    } else {
      let current = '';
      for (const word of words) {
        const candidate = `${current}${word}`;
        if (measure(office ? candidate.trimEnd() : candidate) <= maxWidth) current = candidate;
        else {
          if (current) lines.push(current);
          // Only the space after the word may be too wide.
          const chunks = measure(word.trimEnd()) <= maxWidth ? [word] : splitMeasuredToken(word);
          current = chunks.pop() ?? '';
          lines.push(...chunks);
        }
      }
      if (current) lines.push(current);
    }
  }
  truncated ||= lines.length > lineLimit;
  const result = lines.slice(0, lineLimit).map(line => office ? line.trimEnd() : line);
  if (truncated && result.length > 0 && !result[result.length - 1].endsWith('…')) {
    const line = result[result.length - 1];
    let cut = elide(`${line}…`, maxWidth, measure);
    // Office drops the whole word that does not fit beside the ellipsis.
    const kept = cut.length - 1;
    const space = office && kept < line.length && line[kept] !== ' ' ? cut.lastIndexOf(' ') : 0;
    if (space > 0) cut = `${cut.slice(0, space)}…`;
    result[result.length - 1] = cut;
  }
  return result;
}
