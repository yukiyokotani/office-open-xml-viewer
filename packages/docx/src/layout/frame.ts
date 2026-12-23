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
import { paragraphGapFoldOf } from './paragraph-spacing.js';
import type { DocxCompatProfile } from './compat-profile.js';
import type { LayoutParagraphBlock, LayoutStoryBlock } from './layout-source-store.js';
import { WORD_INLINE_BREAK_CONTINUATION } from './body-pagination-compatibility.js';
import { isSwallowedHiddenParagraph } from './paragraph-visibility.js';
import type { ParagraphLayoutSource } from './text.js';

/** Parser-private effective CT_FramePr state required for grouping, not API. */
type EffectiveFramePr = FramePr & Readonly<{ __anchorLock?: boolean; __wAutomatic?: boolean }>;

export interface BodyFrameGroup<Paragraph extends ParagraphLayoutSource = ParagraphLayoutSource> {
  readonly id: string;
  readonly owner: Paragraph;
  readonly members: readonly Paragraph[];
  readonly sourceIndices: readonly number[];
  readonly framePr: FramePr;
  /** This group continues a shared frame split before its owner by
   * {@link splitsFrameBeforeMember}; it starts a new frame run. */
  readonly continuesSplitFrame?: true;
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
    frame.__anchorLock === true, frame.__wAutomatic === true,
  ]);
}

type FrameGroupBlock<Paragraph extends ParagraphLayoutSource> =
  | Exclude<BodyElement | LayoutStoryBlock, { type: 'paragraph' }>
  | (Paragraph & Readonly<{ type: 'paragraph' }>);

/**
 * Gate of WORD_FRAME_MEMBER_PAGE_BREAK_SPLITS_FRAME
 * (body-pagination-compatibility.ts): a member after the first laid-out one
 * that carries pageBreakBefore (§17.3.1.23) starts a new frame group, and a
 * new frame run, on the next page. Measured for text-anchored frames only
 * (vAnchor=text, not a drop cap, the frames whose runs follow their anchor
 * paragraph); page- and margin-anchored frames and drop caps keep the break
 * dropped. The caller has already decided that the member lays out. Only
 * body flow paginates, so story groups (cells, headers, notes) never split.
 */
export function splitsFrameBeforeMember(paragraph: ParagraphLayoutSource): boolean {
  return paragraph.pageBreakBefore === true
    && paragraph.framePr?.vAnchor === 'text'
    && paragraph.framePr.dropCap === 'none';
}

/** Build the body-local adjacency groups once, before pagination mutates pages. */
export function collectBodyFrameGroups<Paragraph extends ParagraphLayoutSource>(
  body: readonly FrameGroupBlock<Paragraph>[],
  laysOut: (paragraph: Paragraph) => boolean = (paragraph) => !isSwallowedHiddenParagraph(paragraph),
  splitsAtPageBreak = false,
): WeakMap<ParagraphLayoutSource, BodyFrameGroup> {
  const result = new WeakMap<ParagraphLayoutSource, BodyFrameGroup>();
  let continuesSplitFrame = false;
  for (let index = 0; index < body.length;) {
    const element = body[index];
    if (element?.type !== 'paragraph' || !element.framePr) {
      index += 1;
      continue;
    }
    const identity = effectiveFrameIdentity(element.framePr);
    const continuation = continuesSplitFrame;
    continuesSplitFrame = false;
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
      if (splitsAtPageBreak && members.length > 0 && splitsFrameBeforeMember(candidate)) {
        continuesSplitFrame = true;
        break;
      }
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
        ...(continuation ? { continuesSplitFrame: true as const } : {}),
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
  compat: Pick<DocxCompatProfile, 'paragraphBorderBoxSplitsOnEdgeChange' | 'additiveParagraphGap'>,
): void {
  const fold = paragraphGapFoldOf(compat);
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
            false,
            fold,
          ));
        });
      }
      continue;
    }
    const previous = body[index - 1];
    const next = body[index + 1];
    const edges = resolveParagraphBorderEdges(
      previous?.type === 'paragraph' ? previous : null,
      element,
      next?.type === 'paragraph' ? next : null,
      false,
      compat.paragraphBorderBoxSplitsOnEdgeChange,
      fold,
    );
    void WORD_INLINE_BREAK_CONTINUATION;
    // The box stays open at the cut.
    const afterNext = body[index + 2];
    const opensTop = element.continuesParagraph === true;
    const opensBottom = (next?.type === 'pageBreak' || next?.type === 'columnBreak')
      && afterNext?.type === 'paragraph' && afterNext.continuesParagraph === true;
    bodyParagraphBorderEdges.set(element, opensTop || opensBottom ? Object.freeze({
      ...edges,
      ...(opensTop ? { top: 'none' as const } : {}),
      ...(opensBottom ? { bottom: 'none' as const } : {}),
    }) : edges);
  }
}

export const bodyFrameGroupFor = (
  paragraph: LayoutParagraphBlock,
): BodyFrameGroup<LayoutParagraphBlock> | undefined =>
  bodyFrameGroups.get(paragraph) as BodyFrameGroup<LayoutParagraphBlock> | undefined;

export const bodyParagraphBorderEdgesFor = (
  paragraph: ParagraphLayoutSource,
): ParagraphBorderEdges | undefined => bodyParagraphBorderEdges.get(paragraph);
