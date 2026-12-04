import type { BodyElement, FramePr } from '../types.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import type {
  ParagraphMeasurementEnvironment,
  TextMeasurer,
} from '../paragraph-measure.js';
import { stableFingerprint } from './fingerprint.js';
import type { NumberingMarkerGeometry } from './numbering-marker.js';
import { measureParagraphIntrinsicWidths } from './intrinsic-width.js';
import {
  resolveParagraphBorderEdges,
  type ParagraphBorderEdges,
} from './paragraph-border-adjacency.js';
import type { LayoutParagraphBlock, LayoutStoryBlock } from './layout-source-store.js';
import { isSwallowedHiddenParagraph } from './paragraph-visibility.js';
import type { ParagraphLayoutSource } from './text.js';

/** Parser-private effective CT_FramePr state required for grouping, not API. */
type EffectiveFramePr = FramePr & Readonly<{ __anchorLock?: boolean }>;

export interface BodyFrameGroup<Paragraph extends ParagraphLayoutSource = ParagraphLayoutSource> {
  readonly id: string;
  readonly owner: Paragraph;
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

type FrameGroupBlock<Paragraph extends ParagraphLayoutSource> =
  | Exclude<BodyElement | LayoutStoryBlock, { type: 'paragraph' }>
  | (Paragraph & Readonly<{ type: 'paragraph' }>);

/**
 * Gate of WORD_FRAME_MEMBER_PAGE_BREAK_SPLITS_FRAME
 * (body-pagination-compatibility.ts): a laid-out member after the first that
 * carries pageBreakBefore (§17.3.1.23) starts a new frame group, and a new
 * frame run, on the next page. Only body flow paginates, so story groups
 * (cells, headers, notes) are never split.
 */
export function startsFrameContinuationPage(paragraph: ParagraphLayoutSource): boolean {
  return paragraph.pageBreakBefore === true && !isSwallowedHiddenParagraph(paragraph);
}

/**
 * Whether `body[index]` opens the continuation of a shared frame split by
 * {@link startsFrameContinuationPage}: an earlier laid-out paragraph with the
 * identical framePr is adjacent to it. A break on the first member of a
 * differing frame is not a split.
 */
export function splitsSharedFrameAt(
  body: readonly (BodyElement | LayoutStoryBlock)[],
  index: number,
): boolean {
  const current = body[index];
  if (current?.type !== 'paragraph' || !current.framePr || !startsFrameContinuationPage(current)) {
    return false;
  }
  const identity = effectiveFrameIdentity(current.framePr);
  for (let previous = index - 1; previous >= 0; previous -= 1) {
    const candidate = body[previous];
    if (candidate?.type !== 'paragraph' || !candidate.framePr
      || effectiveFrameIdentity(candidate.framePr) !== identity) return false;
    if (!isSwallowedHiddenParagraph(candidate)) return true;
  }
  return false;
}

/** Build the body-local adjacency groups once, before pagination mutates pages. */
export function collectBodyFrameGroups<Paragraph extends ParagraphLayoutSource>(
  body: readonly FrameGroupBlock<Paragraph>[],
  laysOut: (paragraph: Paragraph) => boolean = (paragraph) => !isSwallowedHiddenParagraph(paragraph),
  splitsAtPageBreak = false,
): WeakMap<ParagraphLayoutSource, BodyFrameGroup> {
  const result = new WeakMap<ParagraphLayoutSource, BodyFrameGroup>();
  for (let index = 0; index < body.length;) {
    const element = body[index];
    if (element?.type !== 'paragraph' || !element.framePr) {
      index += 1;
      continue;
    }
    const identity = effectiveFrameIdentity(element.framePr);
    const members: Paragraph[] = [];
    const sourceIndices: number[] = [];
    // Source adjacency determines the group. A swallowed mark contributes no
    // layout, so the first remaining member owns the frame's page and exclusion.
    let next = index;
    for (; next < body.length; next += 1) {
      const candidate = body[next];
      if (
        candidate?.type !== 'paragraph'
        || !candidate.framePr
        || (next !== index && effectiveFrameIdentity(candidate.framePr) !== identity)
      ) break;
      if (!laysOut(candidate)) continue;
      if (splitsAtPageBreak && members.length > 0 && startsFrameContinuationPage(candidate)) break;
      members.push(candidate);
      sourceIndices.push(next);
    }
    const owner = members[0];
    if (owner) {
      const group = Object.freeze({
        id: `${identity}:${index}`,
        owner,
        members: Object.freeze(members),
        sourceIndices: Object.freeze(sourceIndices),
        framePr: element.framePr,
      });
      for (const member of members) result.set(member, group);
    }
    index = next;
  }
  return result;
}

const bodyFrameGroups = new WeakMap<ParagraphLayoutSource, BodyFrameGroup>();
const bodyParagraphBorderEdges = new WeakMap<ParagraphLayoutSource, ParagraphBorderEdges>();

/** Prepare body identity/adjacency metadata independently of layout services. */
export function prepareBodyFrameMetadata(
  body: readonly (BodyElement | LayoutStoryBlock)[],
  splitChangedBorderBox: boolean,
): void {
  const groups = collectBodyFrameGroups<ParagraphLayoutSource>(body, undefined, true);
  for (let index = 0; index < body.length; index += 1) {
    const element = body[index]!;
    if (element.type !== 'paragraph') continue;
    const group = groups.get(element);
    if (group) {
      if (element === group.owner) {
        group.members.forEach((member, memberIndex) => {
          bodyFrameGroups.set(member, group);
          bodyParagraphBorderEdges.set(member, resolveParagraphBorderEdges(
            group.members[memberIndex - 1] ?? null,
            member,
            group.members[memberIndex + 1] ?? null,
            true,
          ));
        });
      }
      continue;
    }
    const previous = body[index - 1];
    const next = body[index + 1];
    bodyParagraphBorderEdges.set(element, resolveParagraphBorderEdges(
      previous?.type === 'paragraph' ? previous : null,
      element,
      next?.type === 'paragraph' ? next : null,
      false,
      splitChangedBorderBox,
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
