// Acquisition of a group of framed paragraphs (w:framePr).
import { compatOf } from './compat-profile.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import type { ParagraphMeasurementEnvironment, TextMeasurer } from '../paragraph-measure.js';
import { stableFingerprint } from './fingerprint.js';
import type { ParagraphBorderEdges } from './paragraph-border-adjacency.js';
import { paragraphGapFoldOf, paragraphGapPt } from './paragraph-spacing.js';
import { translateParagraphLayout } from './retained-geometry-translation.js';
import {
  commitParagraphWrapRegistry,
  createParagraphWrapRegistry,
} from './paragraph-wrap-registry.js';
import { paragraphAcquisitionCacheOf, referenceResultsOf } from './runtime-state.js';
import { wordFrameAuthoredWidthPt } from './anchor-compatibility.js';
import { wordBorderedFrameExclusion, wordExactFrameBox } from './paint-compatibility.js';
import { wordFramePositionExtendsLineBox } from './body-pagination-compatibility.js';
import { measureParagraphIntrinsicWidth, type BodyFrameGroup } from './frame.js';
import type { ParagraphAcquisitionInput, ParagraphLayoutSource } from './text.js';
import type { LayoutRect, ParagraphLayout, SourceRef } from './types.js';
import { acquireParagraphResult } from './paragraph.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import { retainedNumberingPlan } from './paragraph-numbering.js';
import { layoutParagraph } from './paragraph-slice.js';

export interface RetainedFrameGroupAcquisition {
  readonly box: Readonly<{
    bounds: LayoutRect;
    exclusionBounds: LayoutRect;
    exclusionId: string;
  }>;
  readonly members: readonly Readonly<{
    paragraph: ParagraphLayoutSource;
    fragment: ParagraphLayout;
    source: SourceRef;
  }>[];
}

export interface RetainedFrameGroupOptions {
  readonly contexts: readonly ParagraphLayoutContext[];
  readonly inputs: readonly ParagraphAcquisitionInput[];
  readonly borderEdges: readonly (ParagraphBorderEdges | undefined)[];
  readonly borderExtentsPt: readonly number[];
  readonly measurer: TextMeasurer;
  readonly environment: ParagraphMeasurementEnvironment;
  readonly containerShading?: string | null;
  readonly anchorFrames: NonNullable<ParagraphAcquisitionOptions['anchorFrames']>;
  readonly pageOpeningMargins?: ParagraphAcquisitionOptions['pageOpeningMargins'];
  /** Lays out the stories of the text boxes anchored in the members. Bound to
   * the section and page of the frame, so its identity is part of the key. */
  readonly acquireCompleteStory?: ParagraphAcquisitionOptions['acquireCompleteStory'];
  /** C1 still owns legacy frame placement in renderer. This point-space seam
   * lets retained acquisition choose final content geometry without depending
   * on display scale or renderer state. */
  readonly maximumWidthPt: number;
  /** Identity of the owning measurement state. Acquisitions cannot outlive or
   * leak across the session whose resource/font facts produced their geometry. */
  readonly acquisitionSession: object;
  readonly placementSignature: string;
  /** Owning story of the grouped paragraphs; `sourceIndices` are paths in its
   * root block list. Defaults to the main body. */
  readonly story?: Readonly<{ story: SourceRef['story']; storyInstance: string }>;
  readonly place: (
    contentWidthPt: number,
    contentHeightPt: number,
  ) => Readonly<{ bounds: LayoutRect; exclusionBounds: LayoutRect }>;
}

// A frame session retains complete descendant layouts under one stable bidi
// provider. Changing the provider requires a fresh pagination/layout session;
// local paragraph/memo invalidation does not revise retained frame groups.
const retainedFrameGroupCache = new WeakMap<object, Map<string, RetainedFrameGroupAcquisition>>();
// The member-derived part of a frame acquisition key, fingerprinted once per
// set of member arrays and interned per session: every member of a long
// frame group asks for the same group, and re-serialising all members on
// each ask made a group of n members cost O(n^2).
const retainedFrameMemberKeys = new WeakMap<object, Readonly<{
  session: object;
  inputs: RetainedFrameGroupOptions['inputs'];
  borderEdges: RetainedFrameGroupOptions['borderEdges'];
  borderExtentsPt: RetainedFrameGroupOptions['borderExtentsPt'];
  key: number;
}>>();
const retainedFrameMemberKeyIds = new WeakMap<object, Map<string, number>>();

function retainedFrameMemberKey(options: RetainedFrameGroupOptions): number {
  const known = retainedFrameMemberKeys.get(options.contexts);
  if (
    known
    && known.session === options.acquisitionSession
    && known.inputs === options.inputs
    && known.borderEdges === options.borderEdges
    && known.borderExtentsPt === options.borderExtentsPt
  ) return known.key;
  const fingerprint = stableFingerprint('w:frame-members', [
    frameFingerprintValue(options.contexts),
    frameFingerprintValue(options.inputs),
    frameFingerprintValue(options.borderEdges),
    frameFingerprintValue(options.borderExtentsPt),
  ]);
  let ids = retainedFrameMemberKeyIds.get(options.acquisitionSession);
  if (!ids) {
    ids = new Map();
    retainedFrameMemberKeyIds.set(options.acquisitionSession, ids);
  }
  let key = ids.get(fingerprint);
  if (key === undefined) {
    key = ids.size;
    ids.set(fingerprint, key);
  }
  retainedFrameMemberKeys.set(options.contexts, Object.freeze({
    session: options.acquisitionSession,
    inputs: options.inputs,
    borderEdges: options.borderEdges,
    borderExtentsPt: options.borderExtentsPt,
    key,
  }));
  return key;
}

function frameFingerprintValue(value: unknown): unknown {
  if (value === undefined) return null;
  if (value instanceof Date) return { date: value.toISOString() };
  if (value instanceof Set) return {
    set: [...value].map(frameFingerprintValue)
      .sort((left, right) => JSON.stringify(left).localeCompare(JSON.stringify(right))),
  };
  if (value instanceof Map) return {
    map: [...value.entries()].map(([key, item]) => [
      frameFingerprintValue(key),
      frameFingerprintValue(item),
    ]).sort((left, right) => JSON.stringify(left[0]).localeCompare(JSON.stringify(right[0]))),
  };
  if (Array.isArray(value)) return value.map(frameFingerprintValue);
  if (value && typeof value === 'object') {
    return Object.fromEntries(Object.entries(value).map(([key, item]) => [
      key,
      frameFingerprintValue(item),
    ]));
  }
  return value;
}

/** Acquire a complete adjacent frame group into immutable final-width layouts. */
export function acquireRetainedFrameGroup(
  group: BodyFrameGroup,
  options: RetainedFrameGroupOptions,
): RetainedFrameGroupAcquisition {
  if (
    options.contexts.length !== group.members.length
    || options.inputs.length !== group.members.length
    || options.borderEdges.length !== group.members.length
    || options.borderExtentsPt.length !== group.members.length
  ) throw new Error('Frame acquisition metadata must align with every group member');
  if (!Number.isFinite(options.maximumWidthPt) || options.maximumWidthPt < 0) {
    throw new RangeError('Frame maximumWidthPt must be finite and non-negative');
  }
  let cache = retainedFrameGroupCache.get(options.acquisitionSession);
  if (!cache) {
    cache = new Map();
    retainedFrameGroupCache.set(options.acquisitionSession, cache);
  }
  const owner = options.story ?? { story: 'body' as const, storyInstance: 'body' };
  const framePrefix = owner.story === 'body'
    ? 'body-frame'
    : `${owner.story}:${owner.storyInstance}:frame`;
  const cacheKey = stableFingerprint('w:frame-acquisition', [
    owner.story,
    owner.storyInstance,
    group.id,
    options.placementSignature,
    options.maximumWidthPt,
    options.environment.pageIndex,
    options.environment.totalPages,
    options.environment.displayPageNumber ?? null,
    options.environment.pageNumberFormat ?? null,
    options.environment.currentDateMs ?? null,
    (options.environment.layoutServices && referenceResultsOf(options.environment.layoutServices)) ?? null,
    options.environment.documentHasEastAsianText,
    options.environment.layoutServices?.text.fingerprint ?? null,
    options.environment.layoutServices?.images.fingerprint ?? null,
    options.environment.layoutServices?.math.fingerprint ?? null,
    options.environment.layoutServices?.verticalGlyphFingerprint ?? null,
    retainedFrameMemberKey(options),
    options.containerShading ?? null,
    frameFingerprintValue(options.anchorFrames),
    frameFingerprintValue(options.pageOpeningMargins ?? null),
    options.acquireCompleteStory && options.environment.layoutServices
      ? paragraphAcquisitionCacheOf(options.environment.layoutServices)?.objectIdentity(options.acquireCompleteStory) ?? null
      : null,
  ]);
  const cached = cache.get(cacheKey);
  if (cached) return cached;
  const fp = group.framePr;
  // WORD_FRAME_ZERO_WIDTH_AUTOMATIC: an authored w="0" is automatic width.
  const authoredWidthPt = wordFrameAuthoredWidthPt(fp);
  const finalWidthPt = authoredWidthPt != null
    ? Math.max(0, authoredWidthPt)
    : Math.max(0, ...group.members.map((paragraph, index) =>
        measureParagraphIntrinsicWidth(
          paragraph,
          options.contexts[index]!,
          options.maximumWidthPt,
          options.measurer,
          options.environment,
          retainedNumberingPlan(
            options.inputs[index]!,
            options.contexts[index]!,
            options,
          ),
        )));
  const layoutWidthPt = Math.max(1, finalWidthPt);

  const acquireLocalStack = (): Readonly<{
    heightPt: number;
    members: RetainedFrameGroupAcquisition['members'];
  }> => {
    let wrapRegistry = createParagraphWrapRegistry(`${framePrefix}:${group.id}`);
    let cursorPt = 0;
    let previous: ParagraphLayoutSource | null = null;
    let previousAfterPt = 0;
    let previousBorderExtentPt = 0;
    const retained: Array<RetainedFrameGroupAcquisition['members'][number]> = [];
    group.members.forEach((paragraph, memberIndex) => {
      const context = options.contexts[memberIndex]!;
      const gapPt = Math.max(
        paragraphGapPt(previous, paragraph, previousAfterPt, context.spaceBeforePt,
          paragraphGapFoldOf(compatOf(options.environment))),
        previousBorderExtentPt,
      );
      const placement = {
        startYPt: cursorPt + gapPt,
        paragraphXPt: 0,
        availableWidthPt: layoutWidthPt,
        maximumYPt: Number.POSITIVE_INFINITY,
        suppressSpaceBefore: true,
      };
      const borderExtentPt = options.borderExtentsPt[memberIndex] ?? 0;
      const source: SourceRef = {
        story: owner.story,
        storyInstance: owner.storyInstance,
        path: [group.sourceIndices[memberIndex]!],
      };
      const acquired = acquireParagraphResult(
        options.inputs[memberIndex]!,
        {
          id: `${framePrefix}:${group.id}:${memberIndex}`,
          source,
          flowDomainId: `${framePrefix}:${group.id}`,
          ordinaryFlow: false,
          context,
          placement,
          measurer: options.measurer,
          // `word-lowered-drop-cap-box`: only a drop cap keeps its authored
          // line count/height when its glyph is lowered. Ordinary frames keep
          // positioned ink in their line boxes.
          environment: {
            ...options.environment,
            positionExtendsLineBox: wordFramePositionExtendsLineBox(group.framePr.dropCap),
          },
          exclusions: wrapRegistry.exclusions,
          anchorCollisions: wrapRegistry.collisions,
          containerShading: options.containerShading,
          paragraphBorderEdges: options.borderEdges[memberIndex],
          frameGroupMember: true,
          trailingExtentPt: Math.max(context.spaceAfterPt, borderExtentPt),
          anchorFrames: options.anchorFrames,
          ...(options.pageOpeningMargins ? { pageOpeningMargins: options.pageOpeningMargins } : {}),
          ...(options.acquireCompleteStory ? { acquireCompleteStory: options.acquireCompleteStory } : {}),
        },
      );
      const { measured, layout: fragment } = acquired;
      wrapRegistry = commitParagraphWrapRegistry(wrapRegistry, fragment);
      retained.push({ paragraph, fragment, source });
      cursorPt = measured.contentEndYPt;
      previous = paragraph;
      previousAfterPt = measured.requestedSpaceAfterPt;
      previousBorderExtentPt = borderExtentPt;
    });
    return {
      heightPt: Math.max(
        0,
        cursorPt + Math.max(previousAfterPt, previousBorderExtentPt),
      ),
      members: retained,
    };
  };

  const local = acquireLocalStack();
  const placed = options.place(finalWidthPt, local.heightPt);
  const exact = fp.hRule === 'exact' && fp.h != null;
  const members = Object.freeze(local.members.map((member, index) => {
    const translated = translateParagraphLayout(member.fragment, {
      xPt: placed.bounds.xPt,
      yPt: placed.bounds.yPt,
    });
    const laidOut = layoutParagraph(exact
      ? wordExactFrameBox(translated, placed.bounds, index === local.members.length - 1)
      : translated);
    // w:framePr box height remains retained geometry, but a positioned frame
    // contributes no block advance to the ordinary paragraph flow that anchors it.
    const fragment = Object.freeze({ ...laidOut, advancePt: 0 });
    return Object.freeze({ ...member, fragment });
  }));
  const acquired = Object.freeze({
    box: Object.freeze({
      bounds: placed.bounds,
      exclusionBounds: fp.dropCap === 'drop' || fp.dropCap === 'margin'
        ? placed.exclusionBounds
        : wordBorderedFrameExclusion(placed.exclusionBounds, placed.bounds, members.map((member) => member.fragment)),
      exclusionId: `frame:${group.id}`,
    }),
    members,
  });
  cache.set(cacheKey, acquired);
  return acquired;
}
