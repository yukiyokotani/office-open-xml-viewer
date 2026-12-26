import { layoutLimitScaleOf } from './runtime-state.js';
import { dividesLikeIdeograph } from '../line-breaker/text-runs.js';
import { closingPairScopeApplies } from '../line-breaker/closing-pair-advance.js';
import { rubyCellOf } from '../line-breaker/ruby-cell.js';
import { topLineAllowance } from '../line-breaker/top-line-punctuation.js';
import { sameNativeLevelUnit } from '../line-breaker/native-unit-contract.js';
import { textBreakWindow, textBreakOffsets } from '../line-breaker/text-break-window.js';
import { uprightResourceOrientation } from './coordinate-space.js';
import { LineMeasurementAdapter, kernedSpaceSeamIdentity } from '../line-breaker/measurement-adapter.js';
import { condensedSpacingMayFloor, slicedTextMetadata } from '../line-breaker/advance.js';
import { optionalHyphenBreakAllowed } from '../line-breaker/optional-hyphens.js';
import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import type { DocTableCell } from '../types.js';
import { establishedParagraphContext, type ParagraphLayoutContext } from '../layout-context.js';
import {
  buildFont,
  buildSegments,
  layoutLines,
  segAdvanceWidth,
  snapToCharsAllocatedWidthPx,
  snapToCharsClass,
  slicedPunctuationCompressions,
  splitTextForLayout,
  type LayoutLine,
  type LayoutSeg,
  type LayoutTextSeg,
  type DocGridCtx,
} from '../line-layout.js';
import type {
  ParagraphMeasurementEnvironment,
  TextMeasurer,
} from '../paragraph-measure.js';
import { paragraphCharacterGrid } from '../paragraph-measure.js';
import { calcEffectiveFontPx, canvasLanguageTag, languageRangeIndex, languageSlotGroup, nextTabStop, sliceTextShapeRequest, type CanvasLanguagePin, type TextShapeRequest } from './text.js';
import { WORD_TOP_LINE_COMPRESSED_PUNCTUATION, wordCharacterSpacingKeepsPunctuationCells, wordPunctuationOnDemand, wordSnapToCharsEastAsianCellCount } from './line-compatibility.js';
import { compatOf } from './compat-profile.js';
import { withReferenceResults } from './reference-fields.js';
import type { ParagraphLayoutSource, ParagraphShapeRun, TextFontSlots } from './text.js';
import { projectEffectiveCellPreferredWidth, type TableLayoutSource } from './table-source-acquisition.js';
import type { DeepReadonly, TablePreferredWidthConstraint } from './types.js';
import {
  numberingMarkerLogicalInterval,
  type NumberingMarkerGeometry,
} from './numbering-marker.js';
import { wordAutofitEmptyParagraphHasNoIntrinsicContent, wordAutofitWrappingPictureWidthPt } from './table-compatibility.js';

export interface ParagraphIntrinsicWidths {
  readonly minWidthPt: number;
  readonly maxWidthPt: number;
}

export interface TableCellIntrinsicWidths {
  readonly minWidthPt: number;
  readonly maxWidthPt: number;
  /** Intrinsic text width without first-line positioning, for w:noWrap. */
  readonly noWrapWidthPt?: number;
  /** A cell's own result: the side insets its widths include. */
  readonly horizontalInsetPt?: number;
}

export interface TableCellIntrinsicWidthDependencies {
  paragraph(paragraph: ParagraphLayoutSource): TableCellIntrinsicWidths;
  nestedTable(table: TableLayoutSource): TableCellIntrinsicWidths;
}

export interface ParagraphIntrinsicWidthOptions {
  /** Include retained whitespace-only runs in the intrinsic content interval.
   * Ordinary line layout may still trim paragraph-final spaces. */
  readonly preserveWhitespaceOnlyContent?: boolean;
}

/** Fold public cell content into one intrinsic interval using the effective
 * tcW acquired before measurement. Public-model-only callers use the same
 * width interpreter; lexical/style precedence remains in source projection. */
export function measureTableCellIntrinsicWidths(
  cell: DeepReadonly<DocTableCell>,
  margins: Readonly<{ left: number; right: number }>,
  dependencies: TableCellIntrinsicWidthDependencies,
  tableLayout: 'autofit' | 'fixed' = 'autofit',
  preferredWidth: TablePreferredWidthConstraint | null = projectEffectiveCellPreferredWidth(cell),
): TableCellIntrinsicWidths {
  let minContentWidthPt = 0;
  let maxContentWidthPt = 0;
  let noWrapContentWidthPt = 0;
  for (const element of cell.content) {
    // ECMA-376 §17.18.87 defines AutoFit minima from cell contents. The
    // registered Word observation refines the otherwise-unspecified empty-mark
    // boundary: indentation positions no content when the cell paragraph has
    // neither runs nor numbering. Cell margins remain applied below.
    const emptyParagraph = element.type === 'paragraph'
      // `word-autofit-empty-paragraph-content-width`
      && wordAutofitEmptyParagraphHasNoIntrinsicContent(element);
    const intrinsic = element.type === 'paragraph'
      ? emptyParagraph ? { minWidthPt: 0, maxWidthPt: 0 } : dependencies.paragraph(element)
      : dependencies.nestedTable(element);
    const pictureWidthPt = element.type === 'paragraph' && tableLayout === 'autofit'
      ? wordAutofitWrappingPictureWidthPt(element) : 0;
    minContentWidthPt = Math.max(minContentWidthPt, intrinsic.minWidthPt, pictureWidthPt);
    maxContentWidthPt = Math.max(maxContentWidthPt, intrinsic.maxWidthPt, pictureWidthPt);
    noWrapContentWidthPt = Math.max(
      noWrapContentWidthPt,
      pictureWidthPt,
      intrinsic.noWrapWidthPt ?? intrinsic.maxWidthPt,
    );
  }
  const horizontalMarginsPt = Math.max(0, margins.left) + Math.max(0, margins.right);
  // ECMA-376 §17.4.29: for AutoFit auto/pct tcW, measure cell contents as
  // one unbroken string. This changes column constraints, not line breaking.
  // The noWrap content width excludes first-line paragraph positioning:
  // controlled Word documents with 0/432-twip first-line indent give the same
  // noWrap column width, even though the indented text still wraps in the cell.
  // Hanging indents and numbering markers have not been measured here.
  const unbrokenMinimum = tableLayout === 'autofit'
    && cell.noWrap === true
    && preferredWidth?.kind !== 'dxa';
  return {
    minWidthPt: (unbrokenMinimum ? noWrapContentWidthPt : minContentWidthPt) + horizontalMarginsPt,
    maxWidthPt: Math.max(minContentWidthPt, maxContentWidthPt) + horizontalMarginsPt,
    horizontalInsetPt: horizontalMarginsPt,
  };
}

/**
 * The shaping inputs of a text segment other than its text service.
 *
 * Every component is a primitive or an array of them, so `JSON.stringify` is
 * already an injective canonical encoding; no key sorting is needed. The text
 * service is compared separately by its fingerprint (mergeCompatibleTextSegments): that
 * identity embeds the service's whole font and metric snapshot, and
 * canonicalizing and percent-encoding it again for every neighbouring segment
 * pair dominated table intrinsic-width measurement.
 */
function compatibleTextKey(segment: LayoutTextSeg, applied?: AppliedLanguageState): string {
  const request = segment.textShapeRequest;
  const slots = (value: TextFontSlots | undefined) => value
    ? [
        value.ascii ?? null,
        value.highAnsi ?? null,
        value.eastAsia ?? null,
        value.complexScript ?? null,
      ]
    : null;
  // The request part of an untagged key is exactly the request part it had
  // before languages; a request naming a language appends its language
  // component (languageKeyPart), tested by direct field reads.
  const requestKey: unknown[] | null = request ? [
      slots(request.fonts),
      slots(request.themeFonts),
      request.themeFontPresence ? [
        request.themeFontPresence.ascii ?? false,
        request.themeFontPresence.highAnsi ?? false,
        request.themeFontPresence.eastAsia ?? false,
        request.themeFontPresence.complexScript ?? false,
      ] : null,
      request.fontHint ?? null,
      request.fontSizePt,
      request.weight ?? null,
      request.style ?? null,
      request.complexScript ?? false,
      request.eastAsiaLanguage ?? null,
      request.eastAsiaFontCharset ?? null,
      request.genericFamily ?? null,
      request.letterSpacingPt ?? null,
      request.kerning ?? null,
    ] : null;
  if (applied) {
    // One applied state: the applied language (with the one slot group and
    // route that carry it), never the raw fields, so a withheld piece keys as
    // untagged text; the raw w:bidi stays, as an input of the punctuation
    // layout rules (the regional w:eastAsia is keyed above).
    if (applied.lang !== undefined) requestKey!.push(['applied', applied.lang, applied.group, applied.route]);
    if (segment.overflowPunctuationBidiLanguage !== undefined) requestKey!.push(['bidi', segment.overflowPunctuationBidiLanguage]);
  } else if (request && (request.language !== undefined || request.complexScriptLanguage !== undefined
    || request.scriptClassLanguage !== undefined || request.canvasEastAsiaLanguage !== undefined)) {
    const language = languageKeyPart(request);
    if (language !== undefined) requestKey!.push(language);
  }
  const key: unknown[] = [
    requestKey,
    segment.bold,
    segment.italic,
    calcEffectiveFontPx(segment, 1),
    segment.fontFamily,
    // The route identity includes its language (CanvasFontRoute.lang): pieces
    // painted in different language states never merge, and a merged probe
    // shapes through the route both were acquired with. The key of a route
    // without a language is unchanged.
    segment.fontRoute ? segment.fontRoute.lang === undefined
      ? [segment.fontRoute.familyList, segment.fontRoute.scope]
      : [segment.fontRoute.familyList, segment.fontRoute.scope, segment.fontRoute.lang] : null,
    segment.charScale ?? 1,
    segment.charSpacing ?? 0,
    segment.fitTextPerGapPx ?? null,
    segment.fitTextTrailingPadPx ?? null,
    segment.fitTextRegionIndex ?? null,
    segment.snapToCharacterGrid !== false,
    segment.widthBalanceGridDeltaFactor ?? null,
    segment.widthBalanceSpaceSequence ?? false,
    segment.widthBalanceSpaceAdjustmentPt ?? null,
    // The snap-to-character-grid allocator consumes contiguous script blocks.
    // A shaping-compatible Latin→East-Asian seam is therefore still a semantic
    // grid boundary and must survive this intrinsic-only merge. The slot is
    // optional: metric-only anchor-host segments never pass through the
    // shaping service, so their script stays unset.
    segment.script ?? null,
    segment.tateChuYoko ?? false,
    // A tate-chu-yoko run is one authored one-em cell (§17.3.2.10). Two
    // adjacent runs with identical fonts remain two cells, so their source-run
    // boundary is semantic rather than a shaping-only seam.
    segment.tateChuYoko ? (segment.sourceRunIndex ?? null) : null,
    segment.verticalRun ?? false,
  ];
  // Per-range width-balance corrections (text crossing language ranges);
  // absent, and keyed as before, without languages.
  if (segment.widthBalanceSpaceAdjustmentParts) {
    key.push(segment.widthBalanceSpaceAdjustmentParts.map((part) => [part.end, part.adjustmentPt]));
  }
  return JSON.stringify(key);
}

/**
 * The one applied Canvas language state of a piece naming §17.3.2.20
 * languages, as the text service shapes it: every span in `lang` (undefined:
 * withheld alike, by a scoped substitute route or by the named-family
 * oracle), through one slot group and route where a language is admitted.
 * Its regional w:eastAsia and raw w:bidi (the inputs of the face selection
 * and punctuation layout rules) are uniform over the piece. Undefined for a
 * piece without one such state, and for text naming no language beyond the
 * regional w:eastAsia (all text of a document without languages), which
 * keeps its raw key and takes no shaping call here.
 *
 * Pieces of one applied state merge whatever raw languages they name: the
 * merged probe shapes in that state (appliedStateRequest), as paint draws
 * each piece, so a language seam that changes nothing Canvas shapes changes
 * no intrinsic width.
 */
type AppliedLanguageState = Readonly<{ lang: string | undefined; group: string | null; route: string | null }>;

function appliedLanguageState(segment: LayoutTextSeg): AppliedLanguageState | undefined {
  const request = segment.textShapeRequest;
  const service = segment.textLayoutService;
  if (!request || !service) return undefined;
  // (Field reads first: text without languages calls nothing here.)
  if (request.languageRanges === undefined && request.canvasLanguagePin?.parts === undefined
    && ((request.language === undefined && request.complexScriptLanguage === undefined
      && request.scriptClassLanguage === undefined && request.canvasEastAsiaLanguage === undefined)
      || languageKeyPart(request) === undefined)) return undefined;
  const offset = request.substituteContext?.offset ?? 0;
  const end = offset + segment.text.length;
  if (request.languageRanges) {
    for (let index = languageRangeIndex(request.languageRanges, offset); index < request.languageRanges.length; index += 1) {
      const range = request.languageRanges[index]!;
      if (range.eastAsiaLanguage !== request.eastAsiaLanguage) return undefined;
      if (range.end >= end) break;
    }
  }
  if (segment.languageRanges) {
    for (let index = languageRangeIndex(segment.languageRanges, offset); index < segment.languageRanges.length; index += 1) {
      const range = segment.languageRanges[index]!;
      if (range.langEastAsia !== segment.eastAsiaLanguage
        || range.langBidi !== segment.overflowPunctuationBidiLanguage) return undefined;
      if (range.end >= end) break;
    }
  }
  const spans = service.shape({ ...request, measure: false, clusterGeometry: false }).spans;
  const lang = spans[0]?.fontRoute.lang;
  let group: string | null = null;
  let route: string | null = null;
  for (const span of spans) {
    if (span.fontRoute.lang !== lang) return undefined;
    if (lang === undefined) continue;
    const spanGroup = languageSlotGroup(span.script);
    if ((group !== null && group !== spanGroup) || (route !== null && route !== span.font.route.fingerprint)) return undefined;
    group = spanGroup;
    route = span.font.route.fingerprint;
  }
  return { lang, group, route };
}

/** `request` (of a merged probe of pieces in the one applied `state`) shaped
 * in that state alone: no raw Canvas language, language range or retained
 * decision, the regional w:eastAsia kept as a face-selection input; an
 * admitted language is retained as the decision of its slot group and route. */
function appliedStateRequest(request: TextShapeRequest, state: AppliedLanguageState): TextShapeRequest {
  return {
    ...request,
    language: undefined, complexScriptLanguage: undefined, scriptClassLanguage: undefined,
    canvasEastAsiaLanguage: request.eastAsiaLanguage !== undefined ? null : undefined,
    languageRanges: undefined, faceText: undefined,
    canvasLanguagePin: state.lang !== undefined
      ? { group: state.group as CanvasLanguagePin['group'], route: state.route!, lang: state.lang } : undefined,
  };
}

/** Kerned pieces of one run text keep that run's context when joined, so a
 * later seam (WORD_KERNED_SPACE_PAIRS) still proves adjacency against it. */
function contiguousContext(previous: LayoutTextSeg, segment: LayoutTextSeg): boolean {
  const left = previous.textShapeRequest?.substituteContext;
  const right = segment.textShapeRequest?.substituteContext;
  return left !== undefined && right !== undefined && left.text === right.text
    && left.offset + previous.text.length === right.offset;
}

/** Run boundaries with identical effective metrics are not shaping boundaries.
 * Merge only for the intrinsic probe; retained source/run ownership stays intact.
 * Internal module test seam (linear-work test); not re-exported by the package root. */
export function mergeCompatibleTextSegments(
  segments: readonly LayoutSeg[],
  characterGrid: ReturnType<typeof paragraphCharacterGrid>,
): LayoutSeg[] {
  const merged: LayoutSeg[] = [];
  let activeBreakOffsets: number[] | undefined;
  let activeOptionalBreaks: NonNullable<LayoutTextSeg['optionalHyphenBreaks']>[number][] | undefined;
  let activeCompressions: Readonly<{ end: number; adjustmentPt: number }>[] | undefined;
  // The key and applied language state of the last merged entry: those of
  // its first piece, which every piece merged into it shares (a merged
  // probe is never keyed again).
  let previousKey: string | undefined;
  let previousState: AppliedLanguageState | undefined;
  for (const segment of segments) {
    const previous = merged.at(-1);
    const state = 'text' in segment ? appliedLanguageState(segment) : undefined;
    const key = 'text' in segment ? compatibleTextKey(segment, state) : undefined;
    if (
      previous
      && 'text' in previous
      && 'text' in segment
      && sameNativeLevelUnit(previous, segment)
      // WORD_RUBY_ALIGN_PLACEMENT: a ruby cell's pieces are its own; joining
      // one with its neighbour would move text into or out of the cell.
      && !rubyCellOf(previous) && !rubyCellOf(segment)
      && !previous.optionalHyphen && !segment.optionalHyphen
      // Keep a conditional endpoint's following protected seam addressable
      // for the same eligibility predicate consumed by actual line breaking.
      && !(segment.hardJoinPrev && previous.optionalHyphenBreaks?.at(-1)?.offset === previous.text.length)
      // A compound grapheme owns one shape/paint unit; extending it here
      // would lose that proof when the shaper rejects a multi-grapheme probe.
      && !previous.semanticSlotSpans && !segment.semanticSlotSpans
      // A piece crossing §17.3.2.20 language ranges keeps its own request:
      // the ranges and retained decisions are offsets in its run context
      // (TextShapeRequest.languageRanges), which a merged probe replaces.
      // So does a piece retaining several language decisions (one per
      // applied-language stretch, CanvasLanguagePin.parts, offsets in its run
      // context): a merged probe keeps the first request, whose decisions
      // would stand for the other piece's text. A piece in one applied
      // language state (appliedLanguageState) has no such offsets to keep:
      // its merged probe shapes in that state.
      && (previousState !== undefined
        || (!previous.textShapeRequest?.languageRanges && !previous.textShapeRequest?.canvasLanguagePin?.parts))
      && (state !== undefined
        || (!segment.textShapeRequest?.languageRanges && !segment.textShapeRequest?.canvasLanguagePin?.parts))
      // A WORD_EAST_ASIAN_AUTO_SPACE seam owns its gap.
      && segment.autoSpaceBeforePt === undefined
      // The merged piece keeps one WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH
      // spacing, which its advance floor reads (condensedSpacingMayFloor).
      && previous.balancedRunSpacingPt === segment.balancedRunSpacingPt
      && previous.topLinePunct === segment.topLinePunct
      && previous.wholeWord === segment.wholeWord
      // A kerned seam beside U+0020 keeps the WORD_KERNED_SPACE_PAIRS ownership
      // of bounded lines, where the line breaker acquires it between pieces:
      // slot-by-slot shaping of a merged string would drop a font-slot seam
      // pair, and a merged string's contextual clusters would give the pair
      // to the second character, which WORD_CONDENSED_SPACING_ADVANCE_FLOOR
      // floors differently from the seam's first character.
      // A seam that bounded lines leave unkerned (ruby, right-to-left and the
      // other exclusions of kernedSpaceSeamIdentity, or a snapped grid cell)
      // stays split too, so the merged native shaping cannot kern it.
      && !(segment.textShapeRequest?.kerning === true
        && previous.text.endsWith(' ') !== segment.text.startsWith(' ')
        && (previous.script !== segment.script
          || !kernedSpaceSeamIdentity(previous, segment, 1)
          || snapToCharsClass(previous, characterGrid) !== null
          || snapToCharsClass(segment, characterGrid) !== null
          || condensedSpacingMayFloor(previous, characterGrid, 1)
          || condensedSpacingMayFloor(segment, characterGrid, 1)))
      // Kerned pieces of different source sequences (a paint-only formatting
      // change) stay split as on bounded lines: a merge would keep only the
      // head's source identity and context, so a later WORD_KERNED_SPACE_PAIRS
      // seam of the tail's run could no longer prove itself, and the merged
      // string would kern the letters across the change, which bounded lines
      // shape apart.
      && !(segment.textShapeRequest?.kerning === true
        && (previous.sourceRunIndex !== segment.sourceRunIndex
          || previous.sourceTextSequence !== segment.sourceTextSequence))
      && (previous.textLayoutService?.fingerprint ?? null) === (segment.textLayoutService?.fingerprint ?? null)
      && previousKey === key
      // Included and excluded spans depend on the full run. Losing a Latin
      // base can turn its attached Arabic mark into standalone proof; losing
      // Arabic proof can exclude following digits. Keep contiguous ranges in
      // one context, and do not invent a new context across scoped run seams.
      // General text retains the ordinary same-metric run merge.
      && ((previous.substituteScope === undefined && segment.substituteScope === undefined)
        || (previous.textShapeRequest?.substituteContext?.text === segment.textShapeRequest?.substituteContext?.text
          && previous.textShapeRequest?.substituteContext !== undefined
          && segment.textShapeRequest?.substituteContext?.offset
            === previous.textShapeRequest.substituteContext.offset + previous.text.length))
    ) {
      const previousTextLength = previous.text.length;
      const text = previous.text + segment.text;
      // One task-local accumulator per compatible sequence. Re-copying all
      // previous offsets at every word seam makes hyphen-rich text quadratic.
      if (segment.explicitBreakBefore || segment.explicitBreaks) {
        activeBreakOffsets ??= [];
        if (segment.explicitBreakBefore) activeBreakOffsets.push(previousTextLength);
        for (const offset of textBreakOffsets(segment.explicitBreaks))
          activeBreakOffsets.push(previousTextLength + offset);
      }
      if (segment.optionalHyphenBreaks) {
        activeOptionalBreaks ??= [];
        for (const marker of segment.optionalHyphenBreaks)
          activeOptionalBreaks.push({ ...marker, offset: previousTextLength + marker.offset });
      }
      // Likewise one accumulator of rebased adjustments per sequence: a run
      // may carry one per cluster (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH).
      if (segment.punctuationCompressions) {
        activeCompressions ??= [...(previous.punctuationCompressions ?? [])];
        for (const compression of segment.punctuationCompressions) {
          activeCompressions.push({ end: previousTextLength + compression.end, adjustmentPt: compression.adjustmentPt });
        }
      }
      merged[merged.length - 1] = {
        ...previous,
        text,
        // Acquisition owns legal boundaries. Preserve them through this
        // measurement-only join so AutoFit minima use the same text atoms as
        // actual wrapping, without splitting the maximum-width shaping probe.
        explicitBreaks: activeBreakOffsets ? textBreakWindow(activeBreakOffsets) : undefined,
        // As with ordinary offsets, append each authored opportunity once
        // instead of copying all previous markers at every compatible seam.
        optionalHyphenBreaks: activeOptionalBreaks,
        punctuationCompressions: activeCompressions ?? previous.punctuationCompressions,
        textShapeRequest: previous.textShapeRequest
          ? { ...(previousState || state
              ? appliedStateRequest(previous.textShapeRequest, (previousState ?? state)!) : previous.textShapeRequest), text,
              substituteContext: previous.substituteScope !== undefined || segment.substituteScope !== undefined
                || (previous.textShapeRequest.kerning === true && contiguousContext(previous, segment))
                ? previous.textShapeRequest.substituteContext : { text, offset: 0 } }
          : undefined,
        // Uniform over both pieces (appliedLanguageState): the punctuation
        // inputs are the merged piece's own fields.
        ...(previousState || state ? { languageRanges: undefined } : {}),
      };
      continue;
    }
    previousKey = key;
    previousState = state;
    if (activeBreakOffsets) Object.freeze(activeBreakOffsets);
    if (activeOptionalBreaks) Object.freeze(activeOptionalBreaks);
    if (activeCompressions) Object.freeze(activeCompressions);
    activeCompressions = undefined;
    activeOptionalBreaks = 'text' in segment && segment.optionalHyphenBreaks
      ? [...segment.optionalHyphenBreaks] : undefined;
    merged.push({ ...segment, ...('text' in segment && activeOptionalBreaks
      ? { optionalHyphenBreaks: activeOptionalBreaks } : {}) });
    activeBreakOffsets = 'text' in segment && segment.explicitBreaks
      ? [...textBreakOffsets(segment.explicitBreaks)] : undefined;
  }
  if (activeBreakOffsets) Object.freeze(activeBreakOffsets);
  if (activeOptionalBreaks) Object.freeze(activeOptionalBreaks);
  if (activeCompressions) Object.freeze(activeCompressions);
  return merged;
}

function measureTextRange(
  pieces: readonly Readonly<{ segment: LayoutTextSeg; start: number; end: number }>[],
  joinedText: string,
  start: number,
  end: number,
  measurer: TextMeasurer,
  characterGrid: DocGridCtx | undefined,
  endingGlyph?: Readonly<LayoutTextSeg>,
): number {
  let widthPt = 0;
  // Keep physical word units intact; the same bounded boundary oracle used by
  // justified line layout preserves registered compound/Latin context here.
  let boundaryAdapter: LineMeasurementAdapter | undefined;
  let condensedAdapter: LineMeasurementAdapter | undefined;
  let previousCandidate: LayoutTextSeg | undefined;
  let pendingSnapBlock: Readonly<{
    kind: 'latin' | 'complexScript';
    naturalWidthPt: number;
  }> | null = null;
  const pitchPt = characterGrid?.type === 'snapToChars'
    && characterGrid.characterPitchPt != null
    && characterGrid.characterPitchPt > 0
      ? characterGrid.characterPitchPt
      : null;
  const flushSnapBlock = (): void => {
    if (!pendingSnapBlock || pitchPt == null) return;
    widthPt += snapToCharsAllocatedWidthPx(
      pendingSnapBlock.naturalWidthPt,
      pendingSnapBlock.kind,
      pitchPt,
    );
    pendingSnapBlock = null;
  };
  // Pieces are acquired in source order. Dense hyphens across real format
  // seams must not rescan the complete joined unit for every small atom.
  // Locate the first overlap, then visit only this range's contributing pieces;
  // snap-block folding remains local to the same complete atom as before.
  let first = 0, stop = pieces.length;
  while (first < stop) {
    const middle = Math.floor((first + stop) / 2);
    if (pieces[middle]!.end <= start) first = middle + 1;
    else stop = middle;
  }
  function* contributors() {
    for (let index = first; index < pieces.length && pieces[index]!.start < end; index++) yield pieces[index]!;
    if (endingGlyph) yield { segment: endingGlyph, start: end, end: end + endingGlyph.text.length };
  }
  for (const piece of contributors()) {
    const conditional = piece.segment === endingGlyph;
    const overlapStart = Math.max(start, piece.start);
    const overlapEnd = conditional ? piece.end : Math.min(end, piece.end);
    if (overlapStart >= overlapEnd) continue;
    const text = conditional ? endingGlyph!.text : joinedText.slice(overlapStart, overlapEnd);
    const localStart = overlapStart - piece.start;
    const localEnd = overlapEnd - piece.start;
    const candidate = {
      ...piece.segment,
      text,
      ...slicedTextMetadata(piece.segment, localStart, localEnd),
      punctuationCompressions: slicedPunctuationCompressions(
        piece.segment,
        localStart,
        localEnd,
      ),
    };
    if (previousCandidate && (previousCandidate.semanticSlotSpans || candidate.semanticSlotSpans)) {
      boundaryAdapter ??= new LineMeasurementAdapter(measurer.context, 1, s => buildFont(
        s.bold, s.italic, calcEffectiveFontPx(s, 1), s.fontFamily,
        measurer.fontFamilyClasses as Record<string, string>, s.fontRoute,
      ));
      widthPt += boundaryAdapter.wordBoundaryAdvance(previousCandidate, candidate);
    }
    // The automatic gap inside a word of WORD_KOREAN_WORD_BREAKS.
    if (previousCandidate && (previousCandidate.wholeWord || candidate.wholeWord)) widthPt += candidate.autoSpaceBeforePt ?? 0;
    previousCandidate = candidate;
    const measureCandidate = (measured: LayoutTextSeg): number => {
      // WORD_CONDENSED_SPACING_ADVANCE_FLOOR needs each cluster's advance.
      condensedAdapter ??= new LineMeasurementAdapter(measurer.context, 1, s => buildFont(
        s.bold, s.italic, calcEffectiveFontPx(s, 1), s.fontFamily,
        measurer.fontFamilyClasses as Record<string, string>, s.fontRoute,
      ));
      const units = condensedAdapter.condensedAdvanceUnits(
        measured, measured.text, 0, characterGrid, () => {},
      );
      if (measured.textLayoutService && measured.textShapeRequest) {
        const shaped = measured.textLayoutService.shape({
          ...measured.textShapeRequest,
          fontSizePt: calcEffectiveFontPx(measured, 1),
          measure: true,
          clusterGeometry: false,
        });
        return segAdvanceWidth(measured, shaped.advancePt, characterGrid, 1, units);
      }
      measurer.context.font = buildFont(
        measured.bold,
        measured.italic,
        calcEffectiveFontPx(measured, 1),
        measured.fontFamily,
        measurer.fontFamilyClasses as Record<string, string>,
        measured.fontRoute,
      );
      return segAdvanceWidth(
        measured,
        measurer.context.measureText(measured.text).width,
        characterGrid,
        1,
        units,
      );
    };
    const kind = snapToCharsClass(candidate, characterGrid);
    if (kind === 'eastAsia' && pitchPt != null) {
      flushSnapBlock();
      const shapedClusters = candidate.textLayoutService && candidate.textShapeRequest
        ? candidate.textLayoutService.shape({
            ...candidate.textShapeRequest,
            fontSizePt: calcEffectiveFontPx(candidate, 1),
            measure: true,
            clusterGeometry: true,
          }).clusters
        : undefined;
      const boundaries = shapedClusters?.length
        ? null
        : [...new Set([
            0,
            ...graphemeClusterOffsets(text),
            text.length,
          ])].sort((a, b) => a - b);
      const ranges = shapedClusters?.map((cluster) => {
        const piece = {
          ...candidate,
          text: text.slice(cluster.range.start, cluster.range.end),
          punctuationCompressions: slicedPunctuationCompressions(
            candidate,
            cluster.range.start,
            cluster.range.end,
          ),
        };
        // Per-range width-balance corrections (text crossing language
        // ranges) are read at the cluster's own run-context offset.
        if (candidate.widthBalanceSpaceAdjustmentParts && candidate.textShapeRequest) {
          piece.textShapeRequest = sliceTextShapeRequest(
            candidate.textShapeRequest, cluster.range.start, cluster.range.end);
        }
        return {
          start: cluster.range.start,
          end: cluster.range.end,
          naturalWidthPt: segAdvanceWidth(piece, cluster.advancePt, characterGrid, 1),
        };
      }) ?? boundaries!.slice(0, -1).map((clusterStart, index) => {
        const clusterEnd = boundaries![index + 1]!;
        const cluster = {
          ...candidate,
          text: text.slice(clusterStart, clusterEnd),
          ...(candidate.textShapeRequest
            ? { textShapeRequest: sliceTextShapeRequest(candidate.textShapeRequest, clusterStart, clusterEnd) } : {}),
          punctuationCompressions: slicedPunctuationCompressions(
            candidate,
            clusterStart,
            clusterEnd,
          ),
        };
        return {
          start: clusterStart,
          end: clusterEnd,
          naturalWidthPt: measureCandidate(cluster),
        };
      });
      let cells = 0;
      for (const range of ranges) {
        if (range.end <= range.start) continue;
        cells += wordSnapToCharsEastAsianCellCount(
          range.naturalWidthPt,
          pitchPt,
        );
      }
      widthPt += snapToCharsAllocatedWidthPx(
        ranges.reduce((sum, range) => sum + range.naturalWidthPt, 0),
        kind,
        pitchPt,
        Math.max(1, cells),
      );
    } else {
      const naturalWidthPt = measureCandidate(candidate);
      if ((kind === 'latin' || kind === 'complexScript') && pitchPt != null) {
        const previousBlock = pendingSnapBlock as Readonly<{
          kind: 'latin' | 'complexScript';
          naturalWidthPt: number;
        }> | null;
        if (previousBlock?.kind === kind) {
          pendingSnapBlock = {
            kind,
            naturalWidthPt: previousBlock.naturalWidthPt + naturalWidthPt,
          };
        } else {
          flushSnapBlock();
          pendingSnapBlock = { kind, naturalWidthPt };
        }
      } else {
        flushSnapBlock();
        widthPt += naturalWidthPt;
      }
    }
  }
  flushSnapBlock();
  return widthPt;
}

/** What takes a line of its own width in the unbounded layout: tabs, inline
 * pictures and formulas, and ruby cells. */
function measuredItemWidthsPt(lines: readonly LayoutLine[]): number[] {
  const widths: number[] = [];
  for (const line of lines) {
    let rubyCell: ReturnType<typeof rubyCellOf>;
    for (const segment of line.segments) {
      const cell = 'text' in segment ? rubyCellOf(segment) : undefined;
      // WORD_RUBY_ALIGN_PLACEMENT: a ruby cell is indivisible, so its whole
      // advance as laid out (every piece, its widening and its grid cells) is
      // one item. The unbounded layout places every cell whole.
      if (cell && cell === rubyCell) widths[widths.length - 1]! += segment.measuredWidth;
      else if (cell || isMeasuredItem(segment)) widths.push(segment.measuredWidth);
      rubyCell = cell;
    }
  }
  return widths;
}

function isMeasuredItem(segment: LayoutSeg): boolean {
  return ('imagePath' in segment && !segment.anchor) || 'math' in segment || 'isTab' in segment;
}

/** Where the units of a paragraph start, and the widths of its measured items
 * as laid out from there. */
interface LeastUnitFrame {
  readonly itemWidthsPt: readonly number[];
  readonly firstPt: number;
  readonly continuationPt: number;
}

/** WORD_AUTOFIT_LEAST_WIDTH_UNITS: the furthest edge of the units of a
 * paragraph, each on a line of its own. */
function leastUnitRightPt(
  segments: readonly LayoutSeg[],
  { itemWidthsPt, firstPt, continuationPt }: LeastUnitFrame,
  context: ParagraphLayoutContext,
  measurer: TextMeasurer,
): number {
  let rightPt = 0;
  let startPt = firstPt;
  let gapPt: number | undefined;
  // WORD_TOP_LINE_PUNCTUATION_COMPRESSION: a unit led by such a mark starts
  // `halfCellPt` earlier, unless a tab stands before it on its line.
  const place = (widthPt: number, halfCellPt = 0): void => {
    rightPt = Math.max(rightPt, startPt + (gapPt ?? -halfCellPt) + widthPt);
    startPt = continuationPt;
    gapPt = undefined;
  };
  let item = 0;
  for (let index = 0; index < segments.length;) {
    const segment = segments[index]!;
    const cell = 'text' in segment ? rubyCellOf(segment) : undefined;
    if ('isTab' in segment) {
      // The line may end before a tab, not between it and what follows.
      if (gapPt !== undefined) place(0);
      gapPt = itemWidthsPt[item++] ?? 0;
      index += 1;
    } else if (cell) {
      place(itemWidthsPt[item++] ?? 0);
      while (index < segments.length && 'text' in segments[index]! && rubyCellOf(segments[index] as LayoutTextSeg) === cell) index += 1;
    } else if ('text' in segment) {
      let end = index + 1;
      while (end < segments.length && 'text' in segments[end]! && !rubyCellOf(segments[end] as LayoutTextSeg)) end += 1;
      if (gapPt !== undefined && /^\s/u.test(segment.text)) place(0);
      visitTextAtomWidths(segments.slice(index, end), context, measurer, place);
      index = end;
    } else {
      if (isMeasuredItem(segment)) place(itemWidthsPt[item++] ?? 0);
      else if ('lineBreak' in segment) {
        if (gapPt !== undefined) place(0);
        startPt = continuationPt;
      }
      index += 1;
    }
  }
  if (gapPt !== undefined) place(0);
  return rightPt;
}

/** Visit every unbreakable text atom's width in source order, and the half
 * cell it gains where it leads a line (WORD_TOP_LINE_PUNCTUATION_COMPRESSION). */
function visitTextAtomWidths(
  segments: readonly LayoutSeg[],
  context: ParagraphLayoutContext,
  measurer: TextMeasurer,
  visit: (widthPt: number, halfCellPt?: number) => void,
): void {
  const characterGrid = paragraphCharacterGrid(context);
  for (let segmentIndex = 0; segmentIndex < segments.length; segmentIndex += 1) {
    const segment = segments[segmentIndex];
    if (!('text' in segment) || segment.text.length === 0) continue;
    // A ruby cell is one atom, measured where it is laid out
    // (measureParagraphIntrinsicWidths).
    if (rubyCellOf(segment)) continue;
    const pieces: Array<{ segment: LayoutTextSeg; start: number; end: number }> = [];
    let joinedText = '';
    const append = (piece: LayoutTextSeg): void => {
      const start = joinedText.length;
      joinedText += piece.text;
      pieces.push({ segment: piece, start, end: joinedText.length });
    };
    append(segment);
    while (segmentIndex + 1 < segments.length) {
      const following = segments[segmentIndex + 1];
      if (!('text' in following) || rubyCellOf(following) || (following.joinPrev !== true
        && !context.kinsoku.lineEndForbidden.has(joinedText.charCodeAt(joinedText.length - 1)))) break;
      append(following);
      segmentIndex += 1;
    }

    const topLinePunct = pieces.some((piece) => piece.segment.topLinePunct === true);
    const leadingHalfCellPt = (start: number): number => {
      if (!topLinePunct || !WORD_TOP_LINE_COMPRESSED_PUNCTUATION.has(joinedText.charAt(start))) return 0;
      const index = pieces.findIndex((piece) => piece.end > start);
      const piece = pieces[index];
      return piece === undefined ? 0 : topLineAllowance(
        piece.segment,
        pieces.slice(index + 1).map((following) => following.segment),
        {
          strAdvance: (_segment, mark) => measureTextRange(
            pieces, joinedText, start, start + mark.length, measurer, characterGrid),
          characterGrid,
          scale: 1,
        },
        start - piece.start,
      );
    };
    const explicitBreaks = pieces.flatMap(piece => [...textBreakOffsets(piece.segment.explicitBreaks)]
      .map(offset => piece.start + offset));
    const wordBreaks = new Set(explicitBreaks);
    const ideographs = new Set<number>();
    for (const { segment: piece, start } of pieces) {
      for (let offset = 0; offset < piece.text.length; offset += 1) {
        if (dividesLikeIdeograph(piece, offset)) ideographs.add(start + offset);
      }
    }
    const ideographOffsets = [...ideographs];
    let ideographIndex = 0;
    const firstVisible = joinedText.search(/\S/u);
    const optionalBreaks = new Map(pieces.flatMap((piece, index) => {
      const markers = piece.segment.optionalHyphen
        ? [{ offset: 0, glyph: piece.segment.optionalHyphen }]
        : piece.segment.optionalHyphenBreaks ?? [];
      return markers.filter(marker => optionalHyphenBreakAllowed(piece.segment, marker.offset,
        pieces[index + 1]?.segment, firstVisible >= 0 && piece.start + marker.offset > firstVisible,
        context.kinsoku)).map(marker => [piece.start + marker.offset, marker.glyph] as const);
    }));
    // Source-order offsets are sorted once, then each is visited at most
    // once across token intervals. Re-enumerating the complete marker map
    // per token makes ordinary many-word text quadratic.
    const optionalOffsets = [...optionalBreaks.keys()].sort((left, right) => left - right);
    let optionalIndex = 0;
    let breakIndex = 0;
    let tokenStart = 0;
    for (const token of splitTextForLayout(joinedText)) {
      const trimmed = token.replace(/\s+$/u, '');
      const trimmedStart = tokenStart;
      const trimmedEnd = tokenStart + trimmed.length;
      tokenStart += token.length;
      if (!trimmed) continue;
      while (ideographIndex < ideographOffsets.length && ideographOffsets[ideographIndex]! < trimmedStart) ideographIndex += 1;
      if (!((ideographOffsets[ideographIndex] ?? Infinity) < trimmedEnd)) {
        const ends: number[] = [];
        while (breakIndex < explicitBreaks.length && explicitBreaks[breakIndex] <= trimmedStart)
          breakIndex += 1;
        while (breakIndex < explicitBreaks.length && explicitBreaks[breakIndex] < trimmedEnd)
          ends.push(explicitBreaks[breakIndex++]);
        while (optionalIndex < optionalOffsets.length && optionalOffsets[optionalIndex]! <= trimmedStart)
          optionalIndex += 1;
        while (optionalIndex < optionalOffsets.length && optionalOffsets[optionalIndex]! < trimmedEnd)
          ends.push(optionalOffsets[optionalIndex++]!);
        ends.push(trimmedEnd);
        ends.sort((left, right) => left - right);
        let atomStart = trimmedStart;
        for (const atomEnd of new Set(ends)) {
          visit(measureTextRange(
            pieces, joinedText, atomStart, atomEnd, measurer, characterGrid, optionalBreaks.get(atomEnd)),
          leadingHalfCellPt(atomStart));
          atomStart = atomEnd;
        }
        continue;
      }

      const boundaries = [0, ...graphemeClusterOffsets(trimmed), trimmed.length];
      const clusters: Array<{ text: string; start: number; end: number }> = [];
      for (let index = 1; index < boundaries.length; index += 1) {
        clusters.push({
          text: trimmed.slice(boundaries[index - 1], boundaries[index]),
          start: trimmedStart + boundaries[index - 1],
          end: trimmedStart + boundaries[index],
        });
      }
      const atoms: Array<{ text: string; start: number; end: number }> = [];
      let atom = clusters[0];
      for (let index = 1; index < clusters.length; index += 1) {
        const previous = [...clusters[index - 1].text].at(-1)?.codePointAt(0);
        const next = clusters[index].text.codePointAt(0);
        // WORD_AUTOFIT_LATIN_WORD_WITH_MARK: a word that marks are bound to
        // divides only where it does without them.
        const breakAllowed = previous !== undefined
          && next !== undefined
          && (ideographs.has(clusters[index - 1].start) || ideographs.has(clusters[index].start)
            || wordBreaks.has(atom.end) || optionalBreaks.has(atom.end))
          && !context.kinsoku.lineEndForbidden.has(previous)
          && !context.kinsoku.lineStartForbidden.has(next);
        if (breakAllowed) {
          atoms.push(atom);
          atom = clusters[index];
        } else {
          atom = {
            text: atom.text + clusters[index].text,
            start: atom.start,
            end: clusters[index].end,
          };
        }
      }
      if (atom) atoms.push(atom);
      for (const unbreakable of atoms) {
        visit(measureTextRange(
          pieces,
          joinedText,
          unbreakable.start,
          unbreakable.end,
          measurer,
          characterGrid,
          optionalBreaks.get(unbreakable.end),
        ), leadingHalfCellPt(unbreakable.start));
      }
    }
  }
}

function logicalLineInterval(
  line: LayoutLine,
  lineIndex: number,
  context: ParagraphLayoutContext,
): Readonly<{ startPt: number; endPt: number }> {
  const leadingIndentPt = context.baseRtl
    ? context.physicalIndentRightPt
    : context.physicalIndentLeftPt;
  const startPt = leadingIndentPt
    + (lineIndex === 0 ? context.firstIndentPt : 0)
    + line.xOffset;
  // WORD_TOP_LINE_PUNCTUATION_COMPRESSION: the half cell before the line start
  // is no width the column needs.
  const widthPt = line.segments.reduce((sum, segment) => sum + segment.measuredWidth, 0)
    - (line.lineStartCompressionPx ?? 0);
  return { startPt, endPt: startPt + widthPt };
}

export function measureParagraphIntrinsicWidths(
  paragraph: ParagraphLayoutSource,
  tablesContext: ParagraphLayoutContext,
  maximumWidthPt: number,
  measurer: TextMeasurer,
  environment: ParagraphMeasurementEnvironment,
  numbering?: NumberingMarkerGeometry,
  options: ParagraphIntrinsicWidthOptions = {},
): ParagraphIntrinsicWidths {
  // WORD_KINSOKU_TABLES library policy: the minima keep the established
  // rules, segment seams included. The per-language tables glue members of
  // their start table the established table lacks, which could only widen a
  // minimum, and no control measures their AutoFit effect.
  const context = establishedParagraphContext(tablesContext);
  paragraph = withReferenceResults(paragraph, environment.layoutServices);
  if (!Number.isFinite(maximumWidthPt) || maximumWidthPt < 0) {
    throw new RangeError('maximumWidthPt must be finite and non-negative');
  }
  if (maximumWidthPt === 0) return { minWidthPt: 0, maxWidthPt: 0 };

  const builtSegments = buildSegments(paragraph.runs, {
    ...environment,
    closingPairAdvanceAdmitted: closingPairScopeApplies(paragraph, context),
    koreanWords: compatOf(environment).keepsKoreanWords && context.wordWrap !== false,
    ...(context.wordWrap === false ? { wordWrapOff: true } : {}),
    characterSpacingKeepsPunctuationCells:
      wordCharacterSpacingKeepsPunctuationCells(compatOf(environment), paragraph.alignment),
    punctuationCompressionOnDemand: wordPunctuationOnDemand(
      { ...environment, compat: compatOf(environment) },
      paragraph.alignment,
      context.characterGrid.active && context.characterGrid.kind === 'snapToChars',
    ),
    uprightResourceOrientation: uprightResourceOrientation(environment.verticalPageFrame, environment.pageWritingMode),
    lineSpacing: context.lineSpacing,
    lineGridActive: context.lineGrid.active,
    characterGridActive: context.characterGrid.active,
    ...(context.topLinePunct === true ? { topLinePunct: true } : {}),
    ...(context.characterGrid.active && context.characterGrid.kind === 'linesAndChars'
      && context.characterGrid.deltaPt !== null
      ? { linesAndCharsDeltaPt: context.characterGrid.deltaPt } : {}),
    paragraphRtl: context.baseRtl,
    autoSpaceDE: paragraph.autoSpaceDE,
    autoSpaceDN: paragraph.autoSpaceDN,
    kinsoku: context.kinsoku,
  });
  // A VML horizontal rule whose length is a share of the page width
  // (WORD_VML_HORIZONTAL_RULE_PERCENT) asks the cell for no width and may
  // overflow it (WORD_VML_HORIZONTAL_RULE_LINE); a rule of its own width
  // keeps that width.
  for (const segment of builtSegments) {
    if (!('imagePath' in segment) || segment.inlineShape !== true || segment.sourceRunIndex === undefined) continue;
    const rule = (paragraph.runs[segment.sourceRunIndex] as Partial<ParagraphShapeRun> | undefined)?.horizontalRule;
    if (rule && rule.widthFraction !== null) segment.widthPt = 0;
  }
  const segments = mergeCompatibleTextSegments(builtSegments, paragraphCharacterGrid(context));
  const paragraphWidthPt = Math.max(
    1,
    maximumWidthPt - context.physicalIndentLeftPt - context.physicalIndentRightPt,
  );
  const leadingIndentPt = context.baseRtl ? context.physicalIndentRightPt : context.physicalIndentLeftPt;
  const layoutUnbounded = (leadingPt: number, firstIndentPt: number, tabStops: ParagraphLayoutContext['tabStops']) =>
    segments.length === 0 ? [] : layoutLines(
    measurer.context,
    segments,
    paragraphWidthPt,
    firstIndentPt,
    1,
    [...tabStops],
    undefined,
    measurer.fontFamilyClasses as Record<string, string>,
    context.baseRtl ? context.physicalIndentLeftPt : leadingPt,
    context.kinsoku,
    paragraphCharacterGrid(context),
    context.defaultTabPt,
    paragraphWidthPt + (context.baseRtl ? leadingPt : context.physicalIndentRightPt),
    context.baseRtl,
    context.isJustified,
    context.stretchLastLine,
    undefined,
    'intrinsic',
    environment.verticalGlyphMeasurement,
    context.overflowPunct ?? true,
    false,
    undefined,
    context.cjkClosingMarkHang,
    undefined,
    undefined,
    layoutLimitScaleOf(environment.layoutServices),
    undefined,
    context.wordWrap !== false,
  );
  const lines = layoutUnbounded(leadingIndentPt, context.firstIndentPt, context.tabStops);
  // WORD_AUTOFIT_LEAST_WIDTH_UNITS: where each unit stands on its line.
  const leastUnitFrame = (): LeastUnitFrame => {
    if (compatOf(environment).tableMode15Geometry) {
      return {
        itemWidthsPt: measuredItemWidthsPt(lines),
        firstPt: leadingIndentPt + context.firstIndentPt,
        continuationPt: leadingIndentPt,
      };
    }
    const label = numbering !== undefined && paragraph.numbering !== null && paragraph.numbering !== undefined;
    const startPt = Math.min(leadingIndentPt, leadingIndentPt + (label ? paragraph.indentFirst : context.firstIndentPt));
    const tabStops: ParagraphLayoutContext['tabStops'] = leadingIndentPt > 0
      ? [...context.tabStops, { pos: leadingIndentPt, alignment: 'left' as const, leader: 'none' as const }].sort((one, other) => one.pos - other.pos)
      : context.tabStops;
    const labelPt = !label ? 0
      : (paragraph.numbering!.suff || 'tab') === 'tab'
        ? nextTabStop(numbering.markerWidthPt, [...tabStops], context.defaultTabPt)?.pos ?? numbering.markerWidthPt
        : context.firstIndentPt - paragraph.indentFirst;
    const moved = (leadingIndentPt !== 0 || context.firstIndentPt !== labelPt) && segments.some((segment) => 'isTab' in segment);
    return {
      itemWidthsPt: measuredItemWidthsPt(moved ? layoutUnbounded(0, labelPt, tabStops) : lines),
      firstPt: startPt + labelPt,
      continuationPt: startPt,
    };
  };
  const oppositeIndentPt = context.baseRtl
    ? context.physicalIndentLeftPt
    : context.physicalIndentRightPt;
  let minimumLeftPt = 0;
  let maximumRightPt = 0;
  lines.forEach((line, index) => {
    const interval = logicalLineInterval(line, index, context);
    minimumLeftPt = Math.min(minimumLeftPt, interval.startPt);
    maximumRightPt = Math.max(maximumRightPt, interval.endPt);
  });
  const markerInterval = numbering ? numberingMarkerLogicalInterval({
    leadingIndentPt,
    authoredFirstIndentPt: paragraph.indentFirst,
    markerShiftPt: numbering.markerShiftPt,
    markerWidthPt: numbering.markerWidthPt,
  }) : undefined;
  if (markerInterval) {
    minimumLeftPt = Math.min(minimumLeftPt, markerInterval.startPt);
    maximumRightPt = Math.max(maximumRightPt, markerInterval.endPt);
  }
  const whitespaceSegments = options.preserveWhitespaceOnlyContent
    && segments.length > 0
    && segments.every((segment) => 'text' in segment && /^[\s\u00a0]+$/u.test(segment.text))
      ? segments as readonly LayoutTextSeg[]
      : null;
  const whitespaceOnlyWidthPt = whitespaceSegments
    ? (() => {
        let joinedText = '';
        const pieces = whitespaceSegments.map((segment) => {
          const start = joinedText.length;
          joinedText += segment.text;
          return { segment, start, end: joinedText.length };
        });
        return measureTextRange(
          pieces,
          joinedText,
          0,
          joinedText.length,
          measurer,
          paragraphCharacterGrid(context),
        );
      })()
    : 0;
  if (whitespaceOnlyWidthPt > 0) {
    const whitespaceStartPt = leadingIndentPt + context.firstIndentPt;
    minimumLeftPt = Math.min(minimumLeftPt, whitespaceStartPt);
    maximumRightPt = Math.max(maximumRightPt, whitespaceStartPt + whitespaceOnlyWidthPt);
  }
  const maxWidthPt = Math.min(
    maximumWidthPt,
    Math.max(0, maximumRightPt - minimumLeftPt + oppositeIndentPt),
  );
  const firstStartPt = leadingIndentPt + context.firstIndentPt;
  // A paragraph that starts to the left of the cell does not widen the column
  // by what stands out there (WORD_AUTOFIT_LEAST_WIDTH_UNITS).
  let minRightPt = Math.max(
    leastUnitRightPt(segments, leastUnitFrame(), context, measurer),
    whitespaceOnlyWidthPt > 0 ? Math.max(leadingIndentPt, firstStartPt) + whitespaceOnlyWidthPt : 0,
  );
  if (markerInterval) minRightPt = Math.max(minRightPt, markerInterval.endPt);
  const minWidthPt = Math.min(
    maximumWidthPt,
    // In mode 15 a negative end indent gives nothing back.
    Math.max(0, minRightPt + (compatOf(environment).tableMode15Geometry ? Math.max(0, oppositeIndentPt) : oppositeIndentPt)),
  );
  return { minWidthPt, maxWidthPt };
}

/** The language component of {@link compatibleTextKey} for a piece without
 * one applied language state (appliedLanguageState), undefined when the
 * request names no effective Canvas language.
 *
 * A language seam inside a piece of text is no segment boundary
 * (segment-builder.ts pushSegmentPiece): such a piece is one segment, which
 * keeps its own request and merges here only in one applied state. For
 * other neighbouring pieces the
 * applied language enters through the route (CanvasFontRoute.lang) and the
 * raw w:eastAsia tag
 * beside this component, which holds the effective Canvas language of each
 * axis (as scriptSlotLanguage selects it): w:val by its effective tag and not
 * at all on a forced complex-script request, w:bidi by its effective tag, and
 * the East Asian Canvas axis only where it differs from the w:eastAsia tag. */
function languageKeyPart(request: TextShapeRequest): unknown[] | undefined {
  const western = request.complexScript ? undefined : canvasLanguageTag(request.language);
  const bidi = canvasLanguageTag(request.complexScriptLanguage);
  const scriptClass = request.scriptClassLanguage;
  // A forced complex-script request keeps the East Asian slot only through
  // w:hint="eastAsia" (§17.3.2.26).
  const eastAsiaCanvas = (!request.complexScript || request.fontHint === 'eastAsia') && scriptClass === undefined
    && request.canvasEastAsiaLanguage !== undefined
    && canvasLanguageTag(request.canvasEastAsiaLanguage ?? undefined) !== canvasLanguageTag(request.eastAsiaLanguage)
    ? canvasLanguageTag(request.canvasEastAsiaLanguage ?? undefined) ?? null : undefined;
  if (western === undefined && bidi === undefined && scriptClass === undefined
    && eastAsiaCanvas === undefined) return undefined;
  return ['lang', western ?? null, bidi ?? null,
    ...(scriptClass !== undefined ? [canvasLanguageTag(scriptClass) ?? ''] : []),
    ...(eastAsiaCanvas !== undefined ? [['ea', eastAsiaCanvas]] : [])];
}
