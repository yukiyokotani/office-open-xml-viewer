// Paragraph borders, shading and the effective background behind its text.
import { autoContrastColor } from '@silurus/ooxml-core';
import { wordAutoTextOnShading } from './paint-compatibility.js';
import { paragraphBorderHangingOutsetPt } from './paragraph-border-adjacency.js';
import type { ParagraphAcquisitionInput } from './text.js';
import type { LineLayout, LayoutRect, TextPlacement } from './types.js';
import { sealLineCopy } from './paragraph-slice.js';

function retainedHexColor(value: string | null | undefined): string | undefined {
  if (!value) return undefined;
  return value.startsWith('#') ? value : `#${value}`;
}

export function retainEffectiveTextBackground(
  lines: readonly LineLayout[],
  paragraphShading: string | null | undefined,
  containerShading: string | null | undefined,
): readonly LineLayout[] {
  // `word-auto-text-contrast-effective-background`
  const behind = retainedHexColor(paragraphShading) ?? retainedHexColor(containerShading);
  const contrast = (own: string | undefined): TextPlacement['color'] => own
    ? { kind: 'auto', background: own }
    : { kind: 'explicit', color: wordAutoTextOnShading(behind!) };
  return lines.map((line) => {
    let changed = false;
    const placements = line.placements.map((placement) => {
      if (placement.kind !== 'text') return placement;
      if (placement.paintSpans) {
        // Each stretch of the piece contrasts with what is behind it.
        if (!placement.paintSpans.some((span) => (span.background ?? behind) && span.color.kind !== 'explicit')) {
          return placement;
        }
        changed = true;
        return {
          ...placement,
          paintSpans: placement.paintSpans.map((span) => (span.background ?? behind) && span.color.kind !== 'explicit'
            ? { ...span, color: contrast(span.background) }
            : span),
        } satisfies TextPlacement;
      }
      // The highlight paints over the run shading, so it is the visible colour.
      const own = placement.highlight ?? placement.background;
      if (!(own ?? behind) || placement.color.kind === 'explicit') return placement;
      changed = true;
      return { ...placement, color: contrast(own) } satisfies TextPlacement;
    });
    // An unchanged line keeps its identity: planLine sealed it as a deeply
    // frozen root, which the paragraph freeze walk skips. A copy would make
    // that walk re-enter every placement of the line.
    return changed ? sealLineCopy({ ...line, placements }, [line]) : line;
  });
}

export function visibleParagraphBorder(
  edge: NonNullable<ParagraphAcquisitionInput['borders']>['top'],
): edge is NonNullable<typeof edge> {
  return edge != null && edge.style !== 'none';
}

/** `word-paragraph-box-side-reach`: the fill of a line beside a float reaches
 * past both ends of each gap the line occupies. */
export function withWrapFillReach(lines: readonly LineLayout[], reachPt: number): readonly LineLayout[] {
  if (!lines.some((line) => line.wrapBounds || line.wrapFragments)) return lines;
  const reach = (rect: LayoutRect): LayoutRect =>
    ({ ...rect, xPt: rect.xPt - reachPt, widthPt: rect.widthPt + 2 * reachPt });
  return lines.map((line) => line.wrapBounds || line.wrapFragments ? sealLineCopy({
    ...line,
    ...(line.wrapBounds ? { wrapBounds: reach(line.wrapBounds) } : {}),
    ...(line.wrapFragments ? { wrapFragments: line.wrapFragments.map(reach) } : {}),
  }, [line]) : line);
}

export function paragraphDecorationBox(
  paragraph: ParagraphAcquisitionInput,
  lines: readonly LineLayout[],
  paragraphXPt: number,
  availableWidthPt: number,
  contentTopPt: number,
  contentHeightPt: number,
  topSpacePt: number,
  bottomSpacePt: number,
  sideReachPt: number,
): LayoutRect {
  let leftPt = paragraphXPt;
  let rightPt = paragraphXPt + availableWidthPt;
  const hangingOutset = paragraphBorderHangingOutsetPt(paragraph);
  leftPt -= hangingOutset.leftPt;
  rightPt += hangingOutset.rightPt;
  for (const placement of lines.flatMap((line) => line.placements)) {
    const marker = placement.kind === 'text' && placement.role === 'numbering-marker'
      || placement.kind === 'resource' && placement.resourceKind === 'picture-bullet';
    if (!marker || !placement.bounds) continue;
    leftPt = Math.min(leftPt, placement.bounds.xPt);
    rightPt = Math.max(rightPt, placement.bounds.xPt + placement.bounds.widthPt);
  }
  const borders = paragraph.borders;
  // `word-paragraph-shading-border-box`
  const leftSpacePt = visibleParagraphBorder(borders?.left ?? null) ? borders!.left!.space ?? 0 : 0;
  const rightSpacePt = visibleParagraphBorder(borders?.right ?? null) ? borders!.right!.space ?? 0 : 0;
  return {
    xPt: leftPt - leftSpacePt - sideReachPt,
    yPt: contentTopPt - topSpacePt,
    widthPt: rightPt - leftPt + leftSpacePt + rightSpacePt + 2 * sideReachPt,
    heightPt: contentHeightPt + topSpacePt + bottomSpacePt,
  };
}

export function retainedColorString(color: TextPlacement['color']): string {
  if (color.kind === 'explicit') return color.color;
  if (color.kind === 'auto') return autoContrastColor(color.background ?? '#FFFFFF');
  return '#000000';
}
