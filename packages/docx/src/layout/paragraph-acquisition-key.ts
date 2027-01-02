// Cache keys of paragraph acquisition, and the cached line breaking they name.
import { hasRtlDecimalTabCapability } from '../line-breaker/tabs.js';
import { compatOf } from './compat-profile.js';
import { revisionIsOmitted } from './revision-visibility.js';
import {
  measureParagraph,
  type MeasuredParagraph,
  type ParagraphPlacement as MeasurementPlacement,
} from '../paragraph-measure.js';
import type { LayoutLine } from '../line-layout.js';
import type { BreakRunLayoutFacts } from '../types.js';
import { lineOrderEngineIdentity } from '../bidi-line.js';
import { referenceResultsOf, type ParagraphAcquisitionRuntimeCache } from './runtime-state.js';
import type { ParagraphAcquisitionInput } from './text.js';
import { drawingMLCollisionEntriesVersion } from './drawingml-collision-registry.js';
import type { DrawingMLCollisionEntryPt, LayoutRect } from './types.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import {
  numberedWindowScopeEligible,
  wordAutoMultipleOverhangScope,
} from './paragraph-numbering.js';
import { anchoredPayloadRun, percentageHorizontalRuleRun } from './run-drawing.js';

const EMPTY_NOTE_NUMBERS: ReadonlyMap<string, number> = new Map();

/** The entries of `frames` for the anchor occurrences of `paragraph`, in
 * run order, as a key; null when it holds none of them. */
function ownAnchorFramesKey(
  paragraph: ParagraphAcquisitionInput,
  frames: ReadonlyMap<string, LayoutRect> | undefined,
): string | null {
  if (!frames || frames.size === 0) return null;
  let own: Array<readonly [string, LayoutRect]> | null = null;
  for (const run of paragraph.runs) {
    if (!anchoredPayloadRun(run)) continue;
    const occurrenceId = run.anchorAcquisitionInput!.occurrenceId;
    const frame = frames.get(occurrenceId);
    if (frame) (own ??= []).push([occurrenceId, frame]);
  }
  return own ? JSON.stringify(own) : null;
}

/**
 * The line key keeps the weak-map paragraph identity (runs, paragraph mark,
 * numbering) plus every input read by measureParagraph/buildSegments/layoutLines:
 * width/X, paragraph context, measurer, text/math services, vertical glyphs,
 * document compatibility settings, continuation, and field/note values only
 * for runs that consume them. Page/flow IDs, source, border/shading/trailing
 * extent, anchor frames/collisions, source-range rebasing, and page writing
 * frame are consumed by retained placement, so only the exact v1 key owns them.
 * startYPt, maximumYPt, and suppressed space-before are also exact-placement
 * inputs. Active line grids and wrap authorities are gated below before line
 * reuse; the exact key still includes all of their original facts.
 */
const NO_ANCHOR_COLLISIONS: readonly DrawingMLCollisionEntryPt[] = Object.freeze([]);

function referenceKey(cache: ParagraphAcquisitionRuntimeCache, services: import('./types.js').LayoutServices | undefined): number | null {
  const results = services && referenceResultsOf(services);
  return results ? cache.objectIdentity(results) : null;
}

export function paragraphAcquisitionKey(
  cache: ParagraphAcquisitionRuntimeCache,
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  continuation?: Parameters<typeof measureParagraph>[5],
  lineOnly = false,
): string {
  const layoutServices = options.environment.layoutServices;
  const verticalGlyphMeasurement = options.environment.verticalGlyphMeasurement;
  const anchorFrames = options.anchorFrames;
  const hasAnchoredPayload = !lineOnly && paragraph.runs.some(anchoredPayloadRun);
  const hasCompleteTextBox = !lineOnly && paragraph.runs.some((run) =>
    run.type === 'shape' && run.textBoxInput?.kind === 'complete');
  const {
    wrap,
    clearStopYPt,
    columnEndYPt,
    ...plainPlacement
  } = options.placement;
  // The clear stop changes only a paragraph with a clearing break (§17.3.3.1
  // w:clear); every other paragraph keeps its key without it.
  const clears = !lineOnly && paragraph.runs.some((run) =>
    run.type === 'break' && (run as BreakRunLayoutFacts).clear !== undefined);
  const context = options.context;
  const environment = options.environment;
  // Decimal acquisition consumes the active provider before final placement.
  // Key both exact results and reusable measured lines by its existing identity
  // ordinals. The provider stays stable during this synchronous acquisition;
  // later lifecycle/method changes must miss. Default/nondecimal paths perform
  // no provider read or instantiation, and keep their original identity tuple.
  const orderingEngine = (hasRtlDecimalTabCapability(context.baseRtl, context.tabStops)
    || (environment.nativeUnitMinimumBandPt !== undefined
      && layoutServices?.text.acquireProjectableNativeUnits !== undefined))
    ? lineOrderEngineIdentity() : undefined;
  // Page-field values (ECMA-376 Part 1 §17.16.5.44 PAGE, §17.16.5.42 NUMPAGES,
  // §17.16.5.13 DATE, §17.16.5.65 TIME) reach measurement only through a field
  // run's result (resolveFieldText), and note numbers (§17.11) only through a
  // note reference mark (segment-builder). A paragraph of nothing but text,
  // break and ptab runs therefore lays out identically under any of them, so
  // its key must not carry them: field convergence re-acquires the whole
  // document once the page count is known, and every unchanged placement would
  // otherwise miss again (each miss charged to the session's operational miss
  // budget, runtime-state.ts). Any other run kind hands the whole environment
  // to a nested acquisition (text box story, anchor, math), so its exact
  // placement stays keyed by all of them. The line key, consumed only by
  // measureParagraph, keeps its narrower gate.
  const hasFieldRun = paragraph.runs.some((run) => run.type === 'field');
  const hasNoteReference = paragraph.runs.some((run) =>
    run.type === 'text' && run.noteRef !== undefined);
  const nestsEnvironment = !lineOnly && paragraph.runs.some((run) =>
    run.type !== 'text' && run.type !== 'field' && run.type !== 'break' && run.type !== 'ptab');
  const keysPageFields = hasFieldRun || nestsEnvironment;
  const keysNotes = hasNoteReference || nestsEnvironment;
  // Placement's wrap identity preceded measurer identities in the original
  // tuple. Preserve that ordinal assignment order while keeping the default
  // path to its one existing two-element array (no empty spread allocation).
  const wrapIdentity = !lineOnly && wrap ? cache.objectIdentity(wrap) : null;
  const measurementIdentities = [
    cache.objectIdentity(options.measurer.context),
    cache.objectIdentity(options.measurer.fontFamilyClasses),
  ];
  if (orderingEngine) measurementIdentities.push(
    cache.objectIdentity(orderingEngine.engine),
    cache.objectIdentity(orderingEngine.token),
    cache.objectIdentity(orderingEngine.compute),
    cache.objectIdentity(orderingEngine.reorder),
  );
  // Fixed-order tuples avoid the recursive generic fingerprint cost on this hot
  // path. A different property insertion order may conservatively miss for the
  // explicitly JSON-valued geometry below, but can never alias different facts.
  return `${lineOnly ? 'paragraph-line-breaking-v1' : 'paragraph-acquisition-v1'}:${JSON.stringify([
    lineOnly ? null : options.id,
    lineOnly ? null : [options.source.story, options.source.storyInstance, options.source.path],
    lineOnly ? null : options.flowDomainId,
    lineOnly ? null : options.ordinaryFlow,
    // Story/ordinary-flow/cell ownership now changes first-line measurement,
    // not merely retained placement. Own the same admission in both keys.
    numberedWindowScopeEligible(options),
    // Retained line page-edge overhang (WORD_AUTO_MULTIPLE_LINE_PAGE_FIT).
    wordAutoMultipleOverhangScope(paragraph, options),
    lineOnly
      ? [plainPlacement.paragraphXPt, plainPlacement.availableWidthPt, plainPlacement.noWrap ?? false]
      : [
          plainPlacement.startYPt,
          plainPlacement.paragraphXPt,
          plainPlacement.availableWidthPt,
          plainPlacement.maximumYPt,
          plainPlacement.suppressSpaceBefore,
          plainPlacement.noWrap ?? false,
          wrapIdentity,
          ...(clears ? [clearStopYPt ?? null] : []),
          ...(columnEndYPt === undefined ? [] : ['end', columnEndYPt]),
          ...(plainPlacement.keepsLinesInStrip === undefined ? []
            : plainPlacement.keepsLinesInStrip === 'afterFirst' ? ['afterFirst']
              : ['all', plainPlacement.keepsLinesInStrip.pageExtentPt ?? null]),
        ],
    [
      context.lineGrid.active,
      context.lineGrid.pitchPt,
      context.sectionDocumentGrid === true,
      context.characterGrid.active,
      context.characterGrid.kind,
      context.characterGrid.deltaPt,
      context.rightIndentGrid.pitchPt,
      context.rightIndentGrid.paragraphAllowsAdjustment,
      context.physicalIndentLeftPt,
      context.physicalIndentRightPt,
      context.firstIndentPt,
      context.lineSpacing
        ? [
            context.lineSpacing.value,
            context.lineSpacing.rule,
            context.lineSpacing.explicit ?? null,
          ]
        : null,
      context.spaceBeforePt,
      context.spaceAfterPt,
      context.baseRtl,
      // Decimal-tab acquisition also consumes the final ordering policy.
      context.runDirectionUnauthored === true,
      context.isJustified,
      context.stretchLastLine,
      context.tabStops.map((stop) => [stop.pos, stop.alignment, stop.leader]),
      context.hasRuby,
      context.hasEastAsianText,
      cache.kinsokuKey(context.kinsoku),
      // Tagged optional fields cannot collide with one another or shift an
      // untagged scalar into another semantic position. Document rules own
      // compatibility textbox children even when this host is paragraph-OFF.
      ...(context.lineEdgeRules ? [['line-edge-rules', cache.kinsokuKey(context.lineEdgeRules)]] : []),
      ...(context.documentKinsoku ? [['textbox-document-rules', cache.kinsokuKey(context.documentKinsoku)]] : []),
      // The established rules a paragraph falls back to (WORD_KINSOKU_TABLES,
      // paragraph-measure.ts) are derived from the same settings but not
      // from the per-language tables alone.
      ...(context.established ? [['established-rules', cache.kinsokuKey(context.established.kinsoku),
        context.established.lineEdgeRules ? cache.kinsokuKey(context.established.lineEdgeRules) : null,
        context.established.documentKinsoku ? cache.kinsokuKey(context.established.documentKinsoku) : null,
        context.established.cjkClosingMarkHang ?? null]] : []),
      context.defaultTabPt,
      context.overflowPunct ?? true,
      context.cjkClosingMarkHang ?? null,
      context.numberingMarkerGeometry
        ? JSON.stringify(context.numberingMarkerGeometry)
        : null,
      context.mathDefJc ?? null,
      ...(lineOnly ? [context.characterGrid.pitchPt] : []),
      // A percentage horizontal rule takes its length from the page width
      // without margins (WORD_VML_HORIZONTAL_RULE_PERCENT), which reusable
      // lines (keyed without the anchor frames) would otherwise not see.
      paragraph.runs.some(percentageHorizontalRuleRun)
        ? ['hr-reference', options.anchorFrames?.margin?.widthPt ?? null] : null,
    ],
    measurementIdentities,
    [
      keysPageFields ? environment.pageIndex : null,
      keysPageFields ? environment.totalPages : null,
      keysPageFields ? environment.displayPageNumber ?? null : null,
      keysPageFields ? environment.pageNumberFormat ?? null : null,
      keysPageFields ? environment.currentDateMs ?? null : null,
      // The paragraph's own reference fields make it another object
      // (withReferenceResults); a nested story reads them from the services.
      nestsEnvironment ? referenceKey(cache, layoutServices) : null,
      // One ordinal per session's exact note numbers and per-note formats.
      !keysNotes ? null : cache.noteNumberingKey(
        environment.noteNumbers ?? EMPTY_NOTE_NUMBERS, environment.noteNumbering?.formats,
      ),
      keysNotes ? environment.noteReferenceNumber ?? null : null,
      !keysNotes ? null : environment.noteNumbering
        ? [
          environment.noteNumbering.footnote.format,
          environment.noteNumbering.footnote.start,
          environment.noteNumbering.endnote.format,
          environment.noteNumbering.endnote.start,
        ]
        : null,
      lineOnly ? null : environment.pageWritingMode,
      environment.inlineObjectRunLeadingAdmitted === true,
      // Equal numeric widths from frame/table/unknown callers do not grant
      // the fixed-body source topology used by native level units.
      environment.nativeUnitMinimumBandPt ?? null,
      environment.nativeUnitMinimumBandPt === undefined ? null
        : layoutServices?.text.acquireProjectableNativeUnits !== undefined,
      environment.verticalCJK ?? null,
      // Frame direction affects measured mark lines and exact-line allocation too.
      environment.verticalPageFrame ?? null,
      environment.nonHorizontalContainerFlow ?? null,
      environment.verticalFrameLines ?? null,
      environment.verticalCellLines ?? null,
      // The profile owns acquired kerning, justified-compression, manual-break
      // expansion (decimal order model) and numbering-indent decisions.
      cache.compatProfileKey(compatOf(environment)),
      environment.documentHasEastAsianText,
      environment.characterSpacingControl ?? null,
      environment.resolvedLocalFonts
        ? cache.objectIdentity(environment.resolvedLocalFonts)
        : null,
      cache.fingerprintOrdinal(layoutServices?.text.fingerprint ?? null),
      cache.fingerprintOrdinal(layoutServices?.images.fingerprint ?? null),
      cache.fingerprintOrdinal(layoutServices?.math.fingerprint ?? null),
      cache.fingerprintOrdinal(layoutServices?.verticalGlyphFingerprint ?? null),
      cache.fingerprintOrdinal(verticalGlyphMeasurement?.fingerprint ?? null),
      environment.showTrackedChanges === true,
      // The markup resolver lazily registers story-only authors in lookup
      // order (track-changes.ts). Both exact and line hits skip those lookups:
      // a fresh pass must acquire again even when this paragraph reads no
      // page fields, or a later author's colour can inherit the skipped slot.
      environment.showTrackedChanges === true && environment.revisionAuthorColor
        ? cache.objectIdentity(environment.revisionAuthorColor) : null,
      ...(lineOnly ? [
        environment.positionExtendsLineBox !== false,
      ] : []),
    ],
    lineOnly ? null : JSON.stringify(options.exclusions),
    // By a number that stands for the entries' exact content
    // (drawingMLCollisionEntriesVersion): a page's registry grows by the
    // drawings of each paragraph, and spelling it out for every anchoring
    // paragraph made the keys of a page quadratic in its drawings.
    lineOnly || !hasAnchoredPayload ? null
      : drawingMLCollisionEntriesVersion(cache, options.anchorCollisions ?? NO_ANCHOR_COLLISIONS),
    // By the version of the page's table boxes, which stands for their
    // content: a later pass that places the same tables reuses the
    // acquisition.
    ...(lineOnly || !hasAnchoredPayload || !options.uprightTables ? [null, null] : [
      options.uprightTables.index?.tableBoxesVersion ?? 0,
      options.uprightTables.planned ? JSON.stringify(options.uprightTables.planned) : null,
    ]),
    lineOnly || !hasAnchoredPayload ? null : options.paragraphAnchorReferenceDeltaPt ?? null,
    lineOnly || !hasAnchoredPayload || !options.deferredAnchorOccurrenceIds?.size
      ? null : [...options.deferredAnchorOccurrenceIds].sort(),
    lineOnly || !hasAnchoredPayload || !options.hostAnchorLiftsPt?.size
      ? null : JSON.stringify([...options.hostAnchorLiftsPt].sort(([left], [right]) => left.localeCompare(right))),
    // By the frames of this paragraph's own anchors only: the frames kept
    // for the other drawings of its page do not reach its acquisition.
    lineOnly || !hasAnchoredPayload ? null : ownAnchorFramesKey(paragraph, options.frozenAnchorFrames),
    lineOnly || !hasAnchoredPayload ? null : ownAnchorFramesKey(paragraph, options.pinnedAnchorFrames),
    continuation ? JSON.stringify(continuation) : null,
    lineOnly ? null : options.paragraphBorderEdges
      ? [options.paragraphBorderEdges.top, options.paragraphBorderEdges.bottom,
          options.paragraphBorderEdges.gapBeforePt ?? 0, options.paragraphBorderEdges.gapAfterPt ?? 0]
      : null,
    lineOnly ? null : options.frameGroupMember ?? null,
    lineOnly ? null : options.trailingExtentPt ?? null,
    lineOnly ? null : options.containerShading ?? null,
    options.continuesFromPrevious ?? null,
    lineOnly ? null : options.sourceRangeStart ?? null,
    lineOnly ? null : options.storyAnchorMarginBottomPt ?? null,
    lineOnly ? null : options.storyAnchorFrames ?? null,
    lineOnly ? null : options.pageOpeningMargins
      ? [options.pageOpeningMargins.marginLeft, options.pageOpeningMargins.marginRight] : null,
    lineOnly ? null : anchorFrames ? [
      anchorFrames.page
        ? [
            anchorFrames.page.xPt,
            anchorFrames.page.yPt,
            anchorFrames.page.widthPt,
            anchorFrames.page.heightPt,
          ]
        : null,
      anchorFrames.margin
        ? [
            anchorFrames.margin.xPt,
            anchorFrames.margin.yPt,
            anchorFrames.margin.widthPt,
            anchorFrames.margin.heightPt,
          ]
        : null,
      anchorFrames.column
        ? [
            anchorFrames.column.xPt,
            anchorFrames.column.yPt,
            anchorFrames.column.widthPt,
            anchorFrames.column.heightPt,
          ]
        : null,
      anchorFrames.pageParity,
      anchorFrames.pageBandDistances
        ? [anchorFrames.pageBandDistances.headerPt, anchorFrames.pageBandDistances.footerPt]
        : null,
    ] : null,
    lineOnly || !hasAnchoredPayload ? null : JSON.stringify(options.anchorCellBounds ?? null),
    lineOnly || options.anchorCellBounds === undefined ? null
      : options.anchorCellContentHeightPt === null ? 'none' : options.anchorCellContentHeightPt ?? 0,
    lineOnly || options.anchorCellBounds === undefined ? null : options.anchorCellSplitRow === true,
    lineOnly || !hasCompleteTextBox || !options.acquireCompleteStory
      ? null : cache.objectIdentity(options.acquireCompleteStory),
    lineOnly || !hasAnchoredPayload ? null : options.headerWrapBand ?? null,
    lineOnly || !hasAnchoredPayload || !options.hostFlowPageTranslationPt
      ? null
      : [options.hostFlowPageTranslationPt.xPt, options.hostFlowPageTranslationPt.yPt,
        options.hostFlowPageTranslationPt.cellContentTopPt ?? null],
    lineOnly || !hasCompleteTextBox || options.hostPageFrames === undefined
      ? null
      : JSON.stringify(options.hostPageFrames),
  ])}`;
}

export function paragraphAcquisitionCacheKey(
  cache: ParagraphAcquisitionRuntimeCache,
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  continuation?: Parameters<typeof measureParagraph>[5],
): string {
  return paragraphAcquisitionKey(cache, paragraph, options, continuation);
}

/**
 * Position-sensitive line breaking is limited to float/wrap exclusions and
 * self-owned anchor exclusions, which feed absolute line windows and pageH to
 * layoutLines. Line grids remain on the exact-position path conservatively,
 * since section/page-relative snapping must not inherit a partition measured
 * at another origin.
 * With none of these, measureParagraph uses startYPt and suppressed space-before
 * only to place its already-broken lines. maximumYPt/page-bottom fitting is
 * consumed by pagination after acquisition; it cannot alter this line partition.
 * The line key above retains the remaining measurement inputs; the exact
 * acquisition key retains the placement-only inputs as well.
 */
export function lineBreakingDependsOnPosition(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  ownsAnchor = paragraph.runs.some(anchoredPayloadRun),
): boolean {
  return options.placement.wrap !== undefined
    || options.exclusions.length > 0
    || options.context.lineGrid.active
    || ownsAnchor;
}

/** Steps per point of an acquired start position (settledStart). */
const START_STEPS_PER_PT = 2 ** 30;

/**
 * The start position without the rounding of the sums that led to it.
 *
 * A keep-with-next look-ahead and the placement after it add the same line
 * heights in another order. Heights that are not dyadic fractions (measured
 * lines of served faces) then give starts that differ in their last bits, and
 * the exact key would lay the paragraph out again for each of them.
 *
 * The step cannot join two positions that differ in a text layout. Those
 * are sums of twips, eighths of a point (borders) and line advances: font
 * design units at half-point sizes, times a multiple in 240ths. For faces of
 * 1000 and 2048 units these are all multiples of 1/122,880,000 pt, more
 * than eight steps, while the rounding of a sum over a page is under a
 * hundredth of one. The settled start is both the key and the
 * position laid out, so a hit is what a fresh acquisition gives, whichever came
 * first. Only a paragraph whose lines do not depend on the position is
 * settled: contact with a float or a line grid is decided on the exact one.
 * A drawing that the final view omits decides nothing: the paragraph is placed
 * as it is without the drawing.
 */
export function settledStart(
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
): ParagraphAcquisitionOptions {
  const { startYPt } = options.placement;
  const settled = Math.round(startYPt * START_STEPS_PER_PT) / START_STEPS_PER_PT;
  return settled === startYPt || lineBreakingDependsOnPosition(paragraph, options, paragraph.runs.some((run) => (
    anchoredPayloadRun(run) && !revisionIsOmitted('revision' in run ? run.revision?.kind : undefined, options.environment.showTrackedChanges))))
    ? options : { ...options, placement: { ...options.placement, startYPt: settled } };
}

/** Reapply the same cursor arithmetic as measureParagraph to immutable lines. */
export function placeCachedLineBreaking(
  template: MeasuredParagraph,
  placement: MeasurementPlacement,
): MeasuredParagraph {
  let cursorPt = placement.startYPt
    + (placement.suppressSpaceBefore ? 0 : template.requestedSpaceBeforePt);
  const lines = template.lines.map((line) => {
    const placed = Object.freeze({ ...line, topYPt: cursorPt });
    cursorPt += line.advancePt;
    return placed;
  });
  return Object.freeze({
    ...template,
    lines: Object.freeze(lines),
    contentStartYPt: lines[0]!.topYPt,
    contentEndYPt: cursorPt,
    placement: Object.freeze({ ...placement }),
  });
}

type MeasuredLayoutSegment = LayoutLine['segments'][number];

function immutableMeasuredLayoutSegment(
  segment: MeasuredLayoutSegment,
): MeasuredLayoutSegment {
  const source = segment.src ? Object.freeze({ ...segment.src }) : undefined;
  if ('text' in segment) {
    return Object.freeze({
      ...segment,
      ...(source ? { src: source } : {}),
      ...(segment.shapedClusters ? {
        shapedClusters: Object.freeze(segment.shapedClusters.map((cluster) => Object.freeze({
          ...cluster,
          range: Object.freeze({ ...cluster.range }),
        }))),
      } : {}),
      ...(segment.selectedFaceInkBounds ? {
        selectedFaceInkBounds: Object.freeze({ ...segment.selectedFaceInkBounds }),
      } : {}),
      ...(segment.selectedFaceFontBox ? {
        selectedFaceFontBox: Object.freeze({ ...segment.selectedFaceFontBox }),
      } : {}),
      ...(segment.ruby ? { ruby: Object.freeze({ ...segment.ruby }) } : {}),
      ...(segment.border ? { border: Object.freeze({ ...segment.border }) } : {}),
      ...(segment.revision ? { revision: Object.freeze({ ...segment.revision }) } : {}),
      ...(segment.hyperlink ? { hyperlink: Object.freeze({ ...segment.hyperlink }) } : {}),
      ...(segment.seaBreaks ? {
        seaBreaks: Object.freeze([...segment.seaBreaks]),
      } : {}),
    });
  }
  if ('imagePath' in segment) {
    return Object.freeze({
      ...segment,
      ...(source ? { src: source } : {}),
      ...(segment.srcRect ? { srcRect: Object.freeze({ ...segment.srcRect }) } : {}),
      ...(segment.duotone ? { duotone: Object.freeze({ ...segment.duotone }) } : {}),
    });
  }
  if ('isTab' in segment) {
    return Object.freeze({
      ...segment,
      ...(source ? { src: source } : {}),
      ...(segment.ptab ? { ptab: Object.freeze({ ...segment.ptab }) } : {}),
    });
  }
  return Object.freeze({
    ...segment,
    ...(source ? { src: source } : {}),
  });
}

export function immutableMeasuredLine(
  line: MeasuredParagraph['lines'][number],
): MeasuredParagraph['lines'][number] {
  return Object.freeze({
    ...line,
    layout: Object.freeze({
      ...line.layout,
      // LayoutLine predates retained acquisition and exposes a mutable array
      // type. The cached snapshot is intentionally runtime-immutable.
      segments: Object.freeze(
        line.layout.segments.map(immutableMeasuredLayoutSegment),
      ) as unknown as LayoutLine['segments'],
      ...(line.layout.consumedEnd ? {
        consumedEnd: Object.freeze({ ...line.layout.consumedEnd }),
      } : {}),
    }),
  });
}
