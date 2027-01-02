// The reference frames and wrap bands an anchor or its host line resolves
// against.
import { compatOf, type DocxCompatProfile } from './compat-profile.js';
import { WORD_SQUARE_WRAP_LEAST_GAP_PT } from './compatibility.js';
import { firstFreeGapLeftPt, polygonMeetsRect, type FloatRect } from './float-wrap.js';
import type { AnchorAcquisitionInput } from './anchor-input.js';
import { getDefaultFontSize } from '../line-layout.js';
import {
  resolveAnchorObjectSize,
  type AnchorFrameRect,
  type AnchorReferenceFramesInput,
} from './anchor-frame.js';
import { uprightPhysicalPageFrames } from './context.js';
import { transformPoint, transformRect } from './coordinate-space.js';
import type { ParagraphAcquisitionInput } from './text.js';
import type {
  LineLayout,
  LayoutRect,
  Matrix2DData,
  WritingMode,
  ParagraphLayout,
  ParagraphPlacement,
  WrapExclusion,
} from './types.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import type { AnchoredPayloadRun } from './run-drawing.js';

export function usesCarriedNoteMargin(input: AnchorAcquisitionInput | undefined): boolean {
  return input?.storyPagePosition === true && input.vertical.relativeFrom === 'margin'
    && (input.vertical.choice.kind === 'align' || input.vertical.choice.kind === 'percent');
}

/** WORD_ROTATED_CELL_FLOATING_PICTURE: the turn of the rotated cell that
 * holds this anchor, when the anchor is one the rule covers. */
export function rotatedCellPictureTurn(
  payloads: readonly Readonly<{ run: AnchoredPayloadRun }>[],
  options: ParagraphAcquisitionOptions,
): import('./types.js').UprightResourceOrientation | undefined {
  const run = payloads[0]!.run;
  const anchor = run.anchorAcquisitionInput!;
  return run.type === 'image' && anchor.group === null && anchor.vml !== true
    && anchor.behavior.layoutInCell === true && options.anchorCellBounds !== undefined
    && options.environment.verticalPageFrame !== true
    ? options.environment.verticalCellPictureTurn : undefined;
}

/** Project retained wrap exclusions onto the float-wrap geometry authority. */
export function wrapExclusionFloatRects(
  exclusions: readonly WrapExclusion[],
  squareWrapGap: DocxCompatProfile['squareWrapGap'] = 'fit',
): FloatRect[] {
  return exclusions.map((exclusion, index) => ({
    kind: 'shape' as const,
    mode: exclusion.wrap === 'topAndBottom' ? 'topAndBottom' as const : 'square' as const,
    authoredWrap: exclusion.wrap,
    wrapPolygon: exclusion.polygon,
    imageKey: exclusion.id,
    imageX: exclusion.bounds.xPt,
    imageY: exclusion.bounds.yPt,
    imageW: exclusion.bounds.widthPt,
    imageH: exclusion.bounds.heightPt,
    xLeft: exclusion.bounds.xPt,
    xRight: exclusion.bounds.xPt + exclusion.bounds.widthPt,
    yTop: exclusion.bounds.yPt,
    yBottom: exclusion.bounds.yPt + exclusion.bounds.heightPt,
    side: exclusion.wrapSide ?? 'bothSides',
    distLeft: 0, distRight: 0, distTop: 0, distBottom: 0,
    paraId: index,
    ...(exclusion.anchorLineExemptTopPt === undefined
      ? {} : { exemptLineTopPt: exclusion.anchorLineExemptTopPt }),
    ...(exclusion.topEdgeInclusiveFromYPt === undefined
      ? {} : { topEdgeInclusiveFromYPt: exclusion.topEdgeInclusiveFromYPt }),
    ...(exclusion.bandStartInclusive === true ? { bandStartInclusive: true as const } : {}),
    ...(exclusion.leastBoundedGapPt !== undefined ? { leastBoundedGapPt: exclusion.leastBoundedGapPt }
      // A drawing; before mode 15 a positioned table too, which has no anchor
      // occurrence and, unlike a frame, belongs to the page.
      : squareWrapGap !== 'fit' && exclusion.wrap === 'square' && (exclusion.anchorOccurrenceId !== undefined
        || (squareWrapGap === 'sole' && exclusion.verticalOwnership === 'page'))
        ? { leastBoundedGapPt: WORD_SQUARE_WRAP_LEAST_GAP_PT } : {}),
    ...(exclusion.dropCap === true ? { dropCap: true as const } : {}),
  }));
}

/** WORD_MODE14_COLUMN_LINE_START_ORIGIN: the left edge of the first free gap
 * of the anchor paragraph first-line band, around other paragraphs' floats. */
export function wordMode14ColumnLineStartOrigin(
  column: AnchorFrameRect,
  externalExclusions: readonly WrapExclusion[],
  paragraphOccurrenceIds: ReadonlySet<string>,
  bandTopPt: number,
  bandHeightPt: number,
): number {
  const others = externalExclusions.filter((exclusion) =>
    exclusion.anchorOccurrenceId === undefined
      || !paragraphOccurrenceIds.has(exclusion.anchorOccurrenceId));
  if (others.length === 0) return column.xPt;
  return firstFreeGapLeftPt(
    wrapExclusionFloatRects(others),
    bandTopPt,
    bandHeightPt,
    column.xPt,
    column.xPt + column.widthPt,
  ) ?? column.xPt;
}

/** WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP: host lines (laid out without their
 * own objects) whose content the unpadded tight polygon does not meet. */
export function wordMode14AnchorLineExemptions(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  layout: ParagraphLayout,
  ownedExclusions: readonly WrapExclusion[],
): ReadonlyMap<string, number> {
  const exemptions = new Map<string, number>();
  if (!compatOf(options.environment).mode14TightAnchor) return exemptions;
  for (const exclusion of ownedExclusions) {
    if (exclusion.wrap !== 'tight' || exclusion.anchorOccurrenceId === undefined) continue;
    const line = layout.lines.find((candidate) => candidate.placements.some((placement) =>
      placement.kind === 'anchor-host'
        && placement.anchorOccurrenceId === exclusion.anchorOccurrenceId));
    if (!line) continue;
    let left = Number.POSITIVE_INFINITY;
    let right = Number.NEGATIVE_INFINITY;
    for (const placement of line.placements) {
      if (placement.kind !== 'text' && placement.kind !== 'resource' && placement.kind !== 'tab') continue;
      const bounds = placement.bounds;
      if (!bounds || !(bounds.widthPt > 0)) continue;
      left = Math.min(left, bounds.xPt);
      right = Math.max(right, bounds.xPt + bounds.widthPt);
    }
    if (!(right > left)) {
      // An empty line holds only the paragraph mark, one mark em wide.
      left = line.bounds.xPt;
      right = left + getDefaultFontSize(paragraph);
    }
    if (!polygonMeetsRect(exclusion.polygon, line.bounds.yPt, line.bounds.heightPt, left, right)) {
      exemptions.set(exclusion.anchorOccurrenceId, line.bounds.yPt);
    }
  }
  return exemptions;
}

/**
 * Reference frames of a drawing anchored in a vertical section, all on the
 * upright physical page that `word-vertical-section-physical-drawing-layer`
 * resolves positionH/positionV on, so no anchor mixes the section-logical and
 * physical coordinate spaces.
 *
 * `page` and `margin` invert the section's logical page box and margins
 * exactly ({@link uprightPhysicalPageFrames}). The flow-owned references are
 * the physical images of the logical flow geometry: the block axis of a
 * vertical section is the physical horizontal axis and its inline axis the
 * physical vertical one. Their placement rules are the registered
 * `word-vertical-section-flow-anchor-frames` observation:
 * - `column` (positionH) starts at the image of the anchor paragraph's
 *   block-start edge and ends at the physical right edge of the column box;
 * - `character` (positionH) holds the object against the physical left edge
 *   of the anchor line, outside the line when lines progress leftward and
 *   from that edge when they progress rightward;
 * - `paragraph` (positionV) starts at the column's physical top;
 * - `line` (positionV) starts at the start of the character before the
 *   anchor, or at the line start when none precedes it.
 * The `character` and `line` frames carry no extent of their own: alignment
 * against them keeps the offset-zero position.
 */
export function verticalSectionReferenceFrames(input: Readonly<{
  frames: NonNullable<ParagraphAcquisitionOptions['anchorFrames']>;
  logicalToPhysical: Matrix2DData;
  writingMode: WritingMode;
  cellBounds: LayoutRect | null;
  paragraphTopPt: number;
  /** The line extent of a paragraph that does not stand in `frames.column`. */
  paragraphLine: Readonly<Pick<LayoutRect, 'xPt' | 'widthPt'>> | null;
  line: LineLayout;
  host: Extract<ParagraphPlacement, { kind: 'anchor-host' }>;
  acquisition: Readonly<AnchorAcquisitionInput>;
}>): AnchorReferenceFramesInput {
  const { frames, logicalToPhysical: toPhysical } = input;
  const pageFrames = uprightPhysicalPageFrames(
    { page: frames.page ?? null, margin: frames.margin ?? null },
    input.writingMode,
  );
  const cell = input.cellBounds ? transformRect(toPhysical, input.cellBounds) : null;
  // The character frame holds the object by its edge, so it needs the size
  // the frame resolution will use: wp14:sizeRelH/sizeRelV resolve against the
  // page and margin frames only. The column, paragraph and line frames leave
  // all size arithmetic (alignment) to `resolveAnchorFrame`.
  const objectWidthPt = resolveAnchorObjectSize(input.acquisition, {
    page: cell ?? pageFrames.page,
    margin: cell ?? pageFrames.margin,
    column: null,
    paragraph: null,
    line: null,
    character: null,
    pageParity: frames.pageParity ?? null,
  })?.widthPt ?? 0;
  const logicalColumn = frames.column ?? frames.margin ?? frames.page;
  const column = logicalColumn ? transformRect(toPhysical, logicalColumn) : null;
  const paragraph = logicalColumn && input.paragraphLine
    ? transformRect(toPhysical, { ...logicalColumn, ...input.paragraphLine }) : column;
  const lineBox = transformRect(toPhysical, input.line.bounds);
  // Sign of the physical x advance per logical block-axis advance: negative
  // when lines progress leftward (vertical-rl), positive when rightward.
  const linesProgressLeftward = toPhysical.c < 0;
  const paragraphEdgeX = transformPoint(toPhysical, {
    xPt: input.line.bounds.xPt,
    yPt: input.paragraphTopPt,
  }).xPt;
  const precedingStartPt = precedingCharacterStartPt(input.line, input.host);
  const lineOriginY = transformPoint(toPhysical, {
    xPt: precedingStartPt,
    yPt: input.line.bounds.yPt,
  }).yPt;
  const characterX = linesProgressLeftward
    ? lineBox.xPt - objectWidthPt
    : lineBox.xPt;
  return {
    page: cell ?? pageFrames.page,
    margin: cell ?? pageFrames.margin,
    column: cell ?? (column ? {
      xPt: paragraphEdgeX,
      yPt: column.yPt,
      widthPt: Math.max(0, column.xPt + column.widthPt - paragraphEdgeX),
      heightPt: column.heightPt,
    } : null),
    paragraph: paragraph ? { ...paragraph } : null,
    line: { xPt: lineBox.xPt, yPt: lineOriginY, widthPt: lineBox.widthPt, heightPt: 0 },
    character: {
      xPt: characterX,
      yPt: lineBox.yPt,
      widthPt: Math.max(0, objectWidthPt),
      heightPt: lineBox.heightPt,
    },
    pageParity: frames.pageParity ?? null,
    pageBandDistances: frames.pageBandDistances ?? null,
  };
}

/** Logical inline start of the last text character placed before `host` on
 * its line, or the line start when no character precedes it. */
function precedingCharacterStartPt(
  line: LineLayout,
  host: Extract<ParagraphPlacement, { kind: 'anchor-host' }>,
): number {
  const hostPt = host.bounds.xPt;
  let bestEnd = -Infinity;
  let bestStart = line.bounds.xPt;
  for (const placement of line.placements) {
    if (placement.kind !== 'text') continue;
    for (const cluster of placement.clusters) {
      const start = placement.origin.xPt + cluster.offset.xPt;
      const end = start + cluster.advancePt;
      if (end <= hostPt + 1e-6 && end > bestEnd) {
        bestEnd = end;
        bestStart = start;
      }
    }
  }
  return bestStart;
}

export function wordMode14ColumnOriginApplies(
  acquisition: AnchorAcquisitionInput,
  options: ParagraphAcquisitionOptions,
): boolean {
  return compatOf(options.environment).mode14ColumnLineStartOrigin
    && options.ordinaryFlow
    && acquisition.simplePosition.enabled !== true
    && acquisition.horizontal.relativeFromStatus === 'valid'
    && acquisition.horizontal.relativeFrom === 'column'
    && acquisition.horizontal.choice.kind === 'offset';
}

export const CELL_BOX_VERTICAL_FRAMES: ReadonlySet<string> = new Set(['page', 'margin', 'topMargin', 'bottomMargin']);
