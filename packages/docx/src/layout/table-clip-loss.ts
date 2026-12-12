import { composeAffine, translationAffine } from './affine.js';
import { resourcePlacementOutline } from './resource-outline.js';
import type {
  BorderSegment, LayoutRect, LineLayout, Matrix2DData, PointPt, RetainedGlyphPaintOperation, TableLayout,
} from './types.js';

/** Project retained paint onto the page's vertical axis. Cell transforms
 * are translations and exact quarter turns (§17.4.72), so only one local
 * coordinate contributes. Line spacing (§17.3.1.33) is not glyph ink. */
function visitLineInk(
  line: LineLayout,
  frame: Matrix2DData,
  visit: (top: number, bottom: number, escapesCellClip?: boolean) => void,
): void {
  const inline = frame.b !== 0;
  const axis = inline ? 'xPt' : 'yPt';
  const sign = inline ? frame.b : frame.d;
  function span(start: number, end: number, escapes?: boolean) {
    if (end <= start) return;
    if (sign > 0) visit(frame.f + start, frame.f + end, escapes);
    else visit(frame.f - end, frame.f - start, escapes);
  }
  function box(rect: LayoutRect, escapes?: boolean) {
    span(rect[axis], rect[axis] + (inline ? rect.widthPt : rect.heightPt), escapes);
  }
  function points(path: readonly PointPt[], radius: number, escapes?: boolean) {
    let start = Infinity;
    let end = -Infinity;
    for (const point of path) {
      start = Math.min(start, point[axis]);
      end = Math.max(end, point[axis]);
    }
    span(start - radius, end + radius, escapes);
  }
  function stroke(segment: Pick<BorderSegment, 'from' | 'to' | 'widthPt'> & { path?: readonly PointPt[] }) {
    points(segment.path ?? [segment.from, segment.to], segment.widthPt / 2);
  }
  function glyph(op: RetainedGlyphPaintOperation) {
    const ink = op.inkBounds;
    const base = op.origin[axis];
    if (ink) {
      span(base + (inline ? ink.xMinPt : -ink.ascentPt), base + (inline ? ink.xMaxPt : ink.descentPt));
    } else if (inline || op.turnedColumn) {
      // A vertical guide cell is centred at its origin unless sideways.
      const width = op.advancePt ?? 0;
      const start = op.glyphOrientation === 'upright' || op.glyphOrientation === 'rotate'
        ? base - width / 2 : base;
      span(start, start + width);
    } else if (op.faceBoxPt) {
      span(base - op.faceBoxPt.ascentPt, base + op.faceBoxPt.descentPt);
    }
  }

  for (const rule of line.barTabRules ?? []) stroke(rule);
  for (const item of line.placements) {
    if (item.kind === 'anchor-host') continue;
    if (item.kind === 'resource' || item.kind === 'drawing') {
      if (item.lineClip || (item.kind === 'resource' && item.rotationDeg)) {
        points(resourcePlacementOutline(item), 0, item.escapesCellClip);
      } else box(item.bounds, item.escapesCellClip);
      continue;
    }
    for (const decoration of item.decorations ?? []) stroke(decoration);
    if (item.kind === 'tab') {
      for (const leader of item.leaderGlyphs ?? []) glyph(leader);
      continue;
    }
    for (const border of item.runBorderFragments ?? []) stroke(border);
    for (const mark of item.emphasis?.glyphs ?? []) glyph(mark);
    for (const path of item.emphasis?.paths ?? []) points(path.points, path.stroke === null ? 0 : path.strokeWidthPt / 2);
    for (const guide of item.ruby?.paintOps ?? []) glyph(guide);
    if (item.highlightFragments) {
      for (const fragment of item.highlightFragments) box(fragment.rect);
    } else if (item.background || item.highlight) box(item.bounds);

    for (const op of item.paintOps) {
      if (!/[^\s\u00ad]/u.test(op.text)) continue;
      const ink = op.inkBounds;
      const block = op.blockAxisInkBounds;
      const base = item.origin[axis] + op.offset[axis];
      let start: number;
      let end: number;
      if (!inline && block) {
        start = base + block.startPt;
        end = base + block.endPt;
      } else if (ink && !op.glyphOrientation) {
        const pen = base + (op.glyphOffsetPt?.[axis] ?? 0);
        start = pen + (inline ? ink.xMinPt * op.scaleX : -ink.ascentPt);
        end = pen + (inline ? ink.xMaxPt * op.scaleX : ink.descentPt);
      } else {
        // No tight metrics for this operation. Prefer the retained font
        // box to the full advance, especially for rotated glyph cells.
        box(item.highlightBounds ?? item.bounds);
        continue;
      }
      const effects = item.textEffects;
      const radius = (effects?.outlineWidthPt ?? 0) / 2;
      const relief = effects?.relief;
      const shift = relief ? (relief.kind === 'emboss' ? -2 : 2) * relief.stepPt
        : effects?.shadow?.offset[axis] ?? 0;
      span(start + Math.min(-radius, shift), end + Math.max(radius, shift));
    }
  }
}

/** What a page clip takes from one unit of selected source paint: all of
 * it (`hidden`) or its end. `row` and `cell` place the unit in the
 * fragment's own rows (logical row, cell position). */
export type ClipLoss = Readonly<{ hidden: boolean; row: number; cell: number }>;

/** The selected source paint a fragment loses to page clips, per unit:
 * each retained glyph operation, decoration, fill or inline object of a
 * line, named by its paragraph's source identity, the line's source range
 * and its place in the line, which no pagination choice changes. Even
 * later lines are consumed by a Word cantSplit row (MS-OI29500 §2.1.120).
 * An exact cell's own clip (§17.4.80) applies under every choice, so paint
 * it takes is not charged to the page. */
export function sourceClipLoss(fragment: TableLayout, epsilonPt: number): ReadonlyMap<string, ClipLoss> {
  const loss = new Map<string, ClipLoss>();
  function bottom(frame: Matrix2DData, rect?: LayoutRect): number {
    if (!rect) return Infinity;
    // Same quarter turns as visitLineInk. Avoid constructing corners
    // for every cell on a page with repeated headers.
    return frame.f + frame.b * rect.xPt + frame.d * rect.yPt
      + Math.max(0, frame.b * rect.widthPt) + Math.max(0, frame.d * rect.heightPt);
  }
  function walk(
    table: TableLayout, frame: Matrix2DData, pageEnd: number, authoredEnd: number,
    owner?: Pick<ClipLoss, 'row' | 'cell'>,
  ) {
    const end = Math.min(pageEnd, bottom(frame, table.clipBounds));
    table.rows.forEach((row, rowIndex) => {
      // An unfragmented nested layout has only original occurrences.
      if ('ownership' in row && row.ownership === 'repeated-header') return;
      row.cells.forEach((cell, cellIndex) => {
        if (cell.verticalMerge === 'continue' && cell.visualMergeOwnership !== 'continuation') return;
        const place = owner ?? {
          row: 'logicalRowIndex' in row ? row.logicalRowIndex as number : rowIndex, cell: cellIndex,
        };
        const cellEnd = Math.min(authoredEnd, bottom(frame, cell.clipBounds));
        const contentEnd = end >= cellEnd ? cellEnd : Math.min(cellEnd, bottom(frame, cell.contentClipBounds));
        const vertical = cell.verticalText;
        const local = vertical ? composeAffine(frame, vertical.transform) : frame;
        for (const { layout, offsetPt } of cell.blocks) {
          if (layout.kind === 'paragraph' && end >= cellEnd) continue;
          // Match canvas-table's paintPlacedChild. Only a horizontal
          // nested table keeps its own indentation in the cell frame.
          const normalize = !!vertical || layout.kind === 'paragraph';
          const child = composeAffine(local, translationAffine(
            cell.contentBounds.xPt - (normalize ? layout.flowBounds.xPt : 0),
            (vertical ? 0 : cell.flowBounds.yPt) + offsetPt - (normalize ? layout.flowBounds.yPt : 0),
          ));
          if (layout.kind === 'table') {
            walk(layout, child, end, cellEnd, place);
            continue;
          }
          const paragraphEnd = bottom(child, layout.clipBounds);
          const paragraph = layout.source.path.join('.');
          for (const line of layout.lines) {
            let unit = 0;
            visitLineInk(line, child, (top, bottomPt, escapes) => {
              const key = `${paragraph}:${line.range.start}:${unit++}`;
              const visibleEnd = Math.min(bottomPt, paragraphEnd, escapes ? cellEnd : contentEnd);
              if (top >= visibleEnd || visibleEnd <= end + epsilonPt) return;
              const hidden = top >= end;
              // A merged cell can be walked once per fragment row.
              if (hidden || !loss.has(key)) loss.set(key, { hidden, ...place });
            });
          }
        }
      });
    });
  }
  walk(fragment, translationAffine(0, 0), Infinity, Infinity);
  return loss;
}

/** Whether layout `after` shows source paint that `before` loses
 * (`restores`), or loses some that `before` shows (`worse`). A unit one
 * layout does not select continues on a later page, so it is not lost.
 * A unit that both layouts cut is restored by neither, however much of
 * it each shows. */
export function compareClipLoss(
  before: ReadonlyMap<string, ClipLoss>,
  after: ReadonlyMap<string, ClipLoss>,
): 'restores' | 'same' | 'worse' {
  for (const [key, unit] of after) {
    const was = before.get(key);
    if (!was || (unit.hidden && !was.hidden)) return 'worse';
  }
  for (const [key, was] of before) {
    const unit = after.get(key);
    if (!unit || (was.hidden && !unit.hidden)) return 'restores';
  }
  return 'same';
}
