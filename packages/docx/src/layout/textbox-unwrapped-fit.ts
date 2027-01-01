// The size a text box without text wrapping takes from its text.
import type { ParagraphAcquisitionInput, ParagraphShapeRun } from './text.js';
import type { TextBoxLayout } from './types.js';
import { retainedTextBoxVerticalMode, type TextBoxShape } from './textbox-geometry.js';

/** What one pass of acquireShapeTextBoxLayout over an unwrapped body
 * (bodyPr wrap="none") found; written by the pass. */
export type UnwrappedTextBoxPass = {
  /** The inset band width and the inline insets. */
  inlineBandPt: number;
  inlineInsetsPt: number;
  /** The inline extent [start, end] of every paragraph line box, from the
   * start of the inset band, in story order. */
  lines: (readonly [number, number])[];
  /** The widest band the parent container allows a line; +Infinity without
   * a container. */
  maximumBandPt: number;
  /** Whether a paragraph was broken at `maximumBandPt`. */
  brokenAtMaximum: boolean;
};

export type UnwrappedTextBoxFit = Readonly<{ extentPt: number; layout: TextBoxLayout; found: UnwrappedTextBoxPass }>;

/** Whether a shape's outline is its whole box: the rect preset, or the path
 * through the four corners that a VML text box writes. */
function outlineIsBox(shape: TextBoxShape): boolean {
  if (shape.presetGeometry) return shape.presetGeometry === 'rect';
  const corners = new Set<string>();
  for (const command of shape.subpaths.length === 1 ? shape.subpaths[0]! : []) {
    if (command.cmd === 'close') continue;
    if ((command.cmd !== 'moveTo' && command.cmd !== 'lineTo')
      || (command.x !== 0 && command.x !== 1) || (command.y !== 0 && command.y !== 1)) return false;
    corners.add(`${command.x} ${command.y}`);
  }
  return corners.size === 4;
}

/** WORD_UNWRAPPED_TEXT_BOX_EXTENT: whether an unwrapped box takes the extent
 * of its text whatever its autofit. Another outline than a rectangle, and a
 * vertical, turned or grouped box, is not measured. */
export function unwrappedBoxTakesTextExtent(shape: TextBoxShape): boolean {
  return outlineIsBox(shape) && retainedTextBoxVerticalMode(shape.textVert) === undefined && !shape.rotation
    && !(shape as Partial<Pick<ParagraphShapeRun, 'anchorAcquisitionInput'>>).anchorAcquisitionInput?.group;
}

/** The box laid out at the extent of its widest line, or undefined when it is
 * no wider than that, or holds a table, a tab or no text. */
export function unwrappedTextBoxShrunk(
  from: UnwrappedTextBoxFit,
  layOut: (extentPt: number) => UnwrappedTextBoxFit | undefined,
): UnwrappedTextBoxFit | undefined {
  const linePt = from.found.lines.reduce((widest, [startPt, endPt]) => Math.max(widest, endPt - startPt), 0);
  const extentPt = linePt + from.found.inlineInsetsPt;
  if (linePt <= UNWRAPPED_FIT_TOLERANCE_PT || extentPt >= from.extentPt - UNWRAPPED_FIT_TOLERANCE_PT
    || from.layout.story.blocks.some((block) => block.kind !== 'paragraph'
      || block.lines.some((line) => line.placements.some((placement) => placement.kind === 'tab')))) return undefined;
  return layOut(extentPt);
}

/** The layout of the box at its container's extent, or undefined when it has
 * no container or already reaches that extent. */
export function unwrappedTextBoxContainerFit(
  from: UnwrappedTextBoxFit,
  layOut: (extentPt: number) => UnwrappedTextBoxFit | undefined,
): UnwrappedTextBoxFit | undefined {
  const extentPt = from.found.maximumBandPt + from.found.inlineInsetsPt;
  return Number.isFinite(extentPt) && extentPt > from.extentPt + UNWRAPPED_FIT_TOLERANCE_PT ? layOut(extentPt) : undefined;
}

/** How far each line of a fit runs past the start and the end of its band. */
function unwrappedTextBoxOverhangs(fit: UnwrappedTextBoxFit): (readonly [number, number])[] {
  return fit.found.lines.map(([startPt, endPt]) => [
    Math.max(0, -startPt), Math.max(0, endPt - fit.found.inlineBandPt),
  ] as const);
}

/** The inline extent of an unwrapped text box laid out as
 * `base`: one of the layouts it laid out, `base` included. In order:
 * 1. the smallest extent tried, from `base` up, whose layout holds every
 *    line in its band;
 * 2. the smallest extent tried whose layout holds every line but for an
 *    overhang no extent removes: a line of unchanged width that an indent
 *    keeps outside the edge it is aligned to;
 * 3. the container's extent, where the paragraph breaks or, when it cannot,
 *    runs out of the box; `base` without a container.
 * Growth moves the end edge only. How far a line's two edges follow it
 * depends on its alignment, indents and tabs, so that is measured: from
 * `base` and the latest grown layout, the growth that brings every line in
 * is solved for and laid out; when that asks for no more while a line growth
 * moves is still outside (a tab changed its width), the box grows by what is
 * outside. At most UNWRAPPED_FIT_EXTRA_LAYOUTS layouts are tried, and one
 * more at the container's extent. Every returned layout was laid out and
 * tested, never extrapolated. */
export function unwrappedTextBoxFit(
  base: UnwrappedTextBoxFit,
  layOut: (extentPt: number) => UnwrappedTextBoxFit | undefined,
): UnwrappedTextBoxFit {
  const EPS = UNWRAPPED_FIT_TOLERANCE_PT;
  const overhangs = unwrappedTextBoxOverhangs(base);
  const outside = (fit: UnwrappedTextBoxFit, fixedStart?: readonly boolean[], fixedEnd?: readonly boolean[]) =>
    unwrappedTextBoxOverhangs(fit).reduce((most, [start, end], index) => Math.max(
      most, (fixedStart?.[index] ? 0 : start) + (fixedEnd?.[index] ? 0 : end)), 0);
  const maximumGrowthPt = Math.max(0, base.found.maximumBandPt - base.found.inlineBandPt);
  // The first trial holds every line whichever way it is aligned.
  let growthPt = Math.min(maximumGrowthPt, outside(base));
  if (growthPt <= EPS) return base;
  const tried: UnwrappedTextBoxFit[] = [base];
  // Lines whose start (end) overhang growth does not reduce.
  let fixedStart: boolean[] = [];
  let fixedEnd: boolean[] = [];
  for (let extra = 0; extra < UNWRAPPED_FIT_EXTRA_LAYOUTS; extra += 1) {
    const extentPt = base.found.inlineBandPt + growthPt + base.found.inlineInsetsPt;
    if (extentPt <= base.extentPt + EPS || tried.some((fit) => Math.abs(fit.extentPt - extentPt) <= EPS)) break;
    const latest = layOut(extentPt);
    if (!latest || latest.found.lines.length !== overhangs.length || latest.found.brokenAtMaximum) break;
    const actualGrowthPt = latest.found.inlineBandPt - base.found.inlineBandPt;
    if (actualGrowthPt <= EPS) break;
    tried.push(latest);
    if (outside(latest) <= EPS) break;
    let neededPt = 0;
    fixedStart = [];
    fixedEnd = [];
    overhangs.forEach(([start, end], index) => {
      const startShare = (latest.found.lines[index]![0] - base.found.lines[index]![0]) / actualGrowthPt;
      const endShare = (latest.found.lines[index]![1] - base.found.lines[index]![1]) / actualGrowthPt;
      // A line growth widens (a tab follows the band) is not held outside by
      // an indent: no extent tried holds it.
      const sameWidth = Math.abs(endShare - startShare) * actualGrowthPt <= EPS;
      fixedStart.push(sameWidth && startShare <= 1e-3);
      fixedEnd.push(sameWidth && endShare >= 1 - 1e-3);
      if (startShare > 1e-3) neededPt = Math.max(neededPt, start / startShare);
      if (endShare < 1 - 1e-3) neededPt = Math.max(neededPt, end / (1 - endShare));
    });
    const movable = outside(latest, fixedStart, fixedEnd);
    growthPt = Math.min(maximumGrowthPt,
      movable > EPS && neededPt <= actualGrowthPt + EPS ? actualGrowthPt + movable : neededPt);
    if (growthPt <= EPS) break;
  }
  const smallest = (fits: readonly UnwrappedTextBoxFit[]) => [...fits].sort((a, b) => a.extentPt - b.extentPt)[0];
  const holding = smallest(tried.filter((fit) => outside(fit) <= EPS))
    ?? smallest(tried.filter((fit) => outside(fit, fixedStart, fixedEnd) <= EPS));
  if (holding) return holding;
  return tried.find((fit) => Math.abs(fit.found.inlineBandPt - base.found.maximumBandPt) <= EPS)
    ?? unwrappedTextBoxContainerFit(base, layOut) ?? base;
}

/** Lengths closer than this are one length to the unwrapped text-box fit. */
const UNWRAPPED_FIT_TOLERANCE_PT = 1e-4;

/** The most grown layouts one fit of an unwrapped spAutoFit text box tries
 * before it settles on one of them or on the container's extent. The fit
 * runs once more from the extent it found, to confirm it. */
const UNWRAPPED_FIT_EXTRA_LAYOUTS = 3;

/** Whether a shape is an unwrapped text box whose fitted extent
 * (acquireShapeTextBoxLayout) an inline drawing must take before its line is
 * laid out (fitInlineUnwrappedTextBoxes). */
export function fittedUnwrappedTextBox(run: ParagraphAcquisitionInput['runs'][number]): boolean {
  return run.type === 'shape' && run.inline === true && run.textWrap === 'none'
    && (run as import('./types.js').ShapeTextBodyAcquisitionFacts).textVertOverflow !== 'ellipsis'
    && (run.textAutofit === 'sp' || unwrappedBoxTakesTextExtent(run))
    && run.textVert !== 'wordArtVert' && run.textVert !== 'wordArtVertRtl'
    && (run.textBoxInput?.kind === 'complete' ? run.textBoxInput.blockCount > 0
      : (run.textBoxInput?.paragraphs.length ?? run.textBlocks?.length ?? 0) > 0);
}
