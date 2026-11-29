import type { BodyElement, FramePr } from '../types.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import type {
  ParagraphMeasurementEnvironment,
  TextMeasurer,
} from '../paragraph-measure.js';
import { stableFingerprint } from './fingerprint.js';
import { isSwallowedHiddenParagraph } from './paragraph-visibility.js';
import type { NumberingMarkerGeometry } from './numbering-marker.js';
import { measureParagraphIntrinsicWidths } from './intrinsic-width.js';
import {
  resolveParagraphBorderEdges,
  type ParagraphBorderEdges,
} from './paragraph-border-adjacency.js';
import type { LayoutParagraphBlock, LayoutStoryBlock } from './layout-source-store.js';
import type { ParagraphLayoutSource } from './text.js';

/** Parser-private effective CT_FramePr state required for grouping, not API. */
type EffectiveFramePr = FramePr & Readonly<{ __anchorLock?: boolean }>;

export interface BodyFrameGroup<Paragraph extends ParagraphLayoutSource = ParagraphLayoutSource> {
  readonly id: string;
  /** The member that registers the frame, carries its admission and decides
   * its page: the first member laid out in flow. A vanished mark that joins
   * the next paragraph (isSwallowedHiddenParagraph) never owns a frame other
   * members share. */
  readonly owner: Paragraph;
  /** Every member is such a vanished mark: the group forms no frame, as an
   * empty vanished framed mark forms none (WORD_ANCHOR_HOST_NO_LINE_METRIC). */
  readonly vanished: boolean;
  readonly members: readonly Paragraph[];
  readonly sourceIndices: readonly number[];
  readonly framePr: FramePr;
}

/**
 * Resolve a paragraph's non-wrapping natural width, capped by its real anchor
 * band. ECMA-376 §17.3.1.11 leaves an absent frame width to the application,
 * but the admissible width is still bounded by the frame's anchor container.
 * Keeping both the no-wrap policy and that bound explicit avoids the former
 * synthetic "very wide page" measurement.
 *
 * The returned width is only the intrinsic-width probe. Callers must acquire
 * the paragraph again at the selected final width; this probe is never retained
 * as final line geometry.
 */
export function measureParagraphIntrinsicWidth(
  paragraph: ParagraphLayoutSource,
  context: ParagraphLayoutContext,
  maximumWidthPt: number,
  measurer: TextMeasurer,
  environment: ParagraphMeasurementEnvironment,
  numbering?: NumberingMarkerGeometry,
): number {
  return measureParagraphIntrinsicWidths(
    paragraph,
    context,
    maximumWidthPt,
    measurer,
    environment,
    numbering,
  ).maxWidthPt;
}

/**
 * ECMA-376 §17.3.1.11 groups adjacent paragraphs only when every effective
 * framePr value is identical. The explicit tuple is intentional: the parser's
 * private wire facts participate without making object property order or a
 * future unrelated runtime property part of document identity.
 */
export function effectiveFrameIdentity(framePr: FramePr): string {
  const frame = framePr as EffectiveFramePr;
  return stableFingerprint('w:framePr', [
    frame.dropCap, frame.lines, frame.wrap, frame.hAnchor, frame.vAnchor,
    frame.hRule, frame.hSpace, frame.vSpace,
    frame.w ?? null, frame.h ?? null, frame.x ?? null, frame.y ?? null,
    frame.xAlign ?? null, frame.yAlign ?? null,
    frame.__anchorLock === true,
  ]);
}

/** Build the body-local adjacency groups once, before pagination mutates pages. */
export function collectBodyFrameGroups(
  body: readonly (BodyElement | LayoutStoryBlock)[],
): WeakMap<ParagraphLayoutSource, BodyFrameGroup> {
  const result = new WeakMap<ParagraphLayoutSource, BodyFrameGroup>();
  for (let index = 0; index < body.length;) {
    const element = body[index];
    if (element?.type !== 'paragraph' || !element.framePr) {
      index += 1;
      continue;
    }
    const identity = effectiveFrameIdentity(element.framePr);
    const members: ParagraphLayoutSource[] = [element];
    const sourceIndices: number[] = [index];
    let next = index + 1;
    while (next < body.length) {
      const candidate = body[next];
      if (
        candidate?.type !== 'paragraph'
        || !candidate.framePr
        || effectiveFrameIdentity(candidate.framePr) !== identity
      ) break;
      members.push(candidate);
      sourceIndices.push(next);
      next += 1;
    }
    const owner = members.find((member) => !isSwallowedHiddenParagraph(member));
    const group = Object.freeze({
      id: `${identity}:${index}`,
      owner: owner ?? element,
      vanished: owner === undefined,
      members: Object.freeze(members),
      sourceIndices: Object.freeze(sourceIndices),
      framePr: element.framePr,
    });
    for (const member of members) result.set(member, group);
    index = next;
  }
  return result;
}

const bodyFrameGroups = new WeakMap<ParagraphLayoutSource, BodyFrameGroup>();
const bodyParagraphBorderEdges = new WeakMap<ParagraphLayoutSource, ParagraphBorderEdges>();

/** Prepare body identity/adjacency metadata independently of layout services. */
export function prepareBodyFrameMetadata(body: readonly (BodyElement | LayoutStoryBlock)[]): void {
  const groups = collectBodyFrameGroups(body);
  for (let index = 0; index < body.length; index += 1) {
    const element = body[index]!;
    if (element.type !== 'paragraph') continue;
    const group = groups.get(element);
    if (group) bodyFrameGroups.set(element, group);
    const previous = body[index - 1];
    const next = body[index + 1];
    const groupedPrevious = previous?.type === 'paragraph' && groups.get(previous) === group
      ? previous : null;
    const groupedNext = next?.type === 'paragraph' && groups.get(next) === group
      ? next : null;
    bodyParagraphBorderEdges.set(element, resolveParagraphBorderEdges(
      group ? groupedPrevious : previous?.type === 'paragraph' ? previous : null,
      element,
      group ? groupedNext : next?.type === 'paragraph' ? next : null,
      group !== undefined,
    ));
  }
}

export const bodyFrameGroupFor = (
  paragraph: LayoutParagraphBlock,
): BodyFrameGroup<LayoutParagraphBlock> | undefined =>
  bodyFrameGroups.get(paragraph) as BodyFrameGroup<LayoutParagraphBlock> | undefined;

export const bodyParagraphBorderEdgesFor = (
  paragraph: ParagraphLayoutSource,
): ParagraphBorderEdges | undefined => bodyParagraphBorderEdges.get(paragraph);
