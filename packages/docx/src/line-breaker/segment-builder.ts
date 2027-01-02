import { deferPunctuationCompressions } from './punctuation-on-demand.js';
import { seamLeadForbidden, textBreakForbidden } from './kinsoku.js';
import { compatOf } from '../layout/compat-profile.js';
import { complexSlotSlices, paragraphBidiText, type BidiPart, type ComplexSlots } from './complex-slots.js';
import { joinsCursively, rubyCellOf } from './ruby-cell.js';
import { retainClosingPairAdvances } from './closing-pair-advance.js';
import { ownSourceCursor } from './source-cursor.js';
import { acquireNativeSourceUnits, eligibleNativeSourceText } from './native-source-units.js';
import { revisionIsOmitted } from '../layout/revision-visibility.js';
import { trackChangeMarkup } from '../layout/track-changes.js';
import { type TextBreakWindow } from './text-break-window.js';
import type { BreakRunLayoutFacts, DocxTextRun, FieldRun } from '../types';
import { acquireTextSequences, type SequenceLanguageRange, type SequenceLanguages } from './text-sequence.js';
import type { HyperlinkTarget, ResolvedFontMetric } from '@silurus/ooxml-core';
import {
  canvasFontRouteFaces,
  isCjkBreakChar,
  isUax14NoBreakPair,
  resolveWordKinsokuRules,
  DEFAULT_KINSOKU_RULES,
  isUax14QuotationOrInseparableNoBreakPair,
  lineBreakClass,
  containsSeaScript,
  graphemeClusterOffsets,
  hasStrongRtl,
  isSymbolFontFamily,
  symbolTextToUnicodeSegments,
  type convertedSymbolLineBox,
  type SymbolTextSegment,
} from '@silurus/ooxml-core';
import type { SymbolTextRequest } from '../layout/text.js';
import { groupFitTextRegions, type FitTextRun } from '../fit-text.js';
import { paginationFieldDependency } from '../layout/pagination-fields.js';
import { mathFallbackText } from '../layout/math-fallback-text.js';
import type { FontResolution } from '../layout/font-service.js';
import type {
  ParagraphLayoutSource,
  ParagraphLayoutRun,
  ParagraphTextBearingRun,
  TextShapeRequest,
  TextShapeSpan,
} from '../layout/text.js';
import { calcEffectiveFontPx, EAST_ASIAN_RE, assertTextShapeRunContext, independentTextShapeRequest, sliceTextShapeRequest, registeredLatinMarkGraphemeCandidate, registeredLatinSlotRunCandidate, registeredLatinSingleSeamCandidate, textShapeRequestAtStart, scriptSlotLanguage, languageSlotGroup, canvasLanguageTag, canvasLanguageAxes, languageRangeIndex, textShapeRequestNamesLanguage, type TextShapeLanguageFields, type TextShapeLanguageRange } from '../layout/text.js';
import {
  wordKerningApplies,
  wordDocumentCharacterCompressionApplies,
  wordJapanesePunctuationRetainedExtentPt,
  wordCompressedSpaceLineFitApplies,
  wordSourceRunSpaceContinuesSequence,
  wordBalancedLinesAndCharsGridDeltaFactor,
  wordBalancedSpaceCellApplies,
  wordLatinSpaceFloorRatio,
  isWordLineBreakDash,
  wordDashBreaksBefore,
  wordDashBreaksWords,
  wordDashJoinsAfter,
  wordInlineDrawingTurnsFootprint,
  wordInlinePictureClipsToLine,
  wordInlinePictureLineFitWidthPt,
  WORD_RUBY_RIGHT_VERTICAL_BASE_NARROWING_EM,
  wordRubyGuideLanguageRun,
  WORD_TATE_CHU_YOKO_LINE_CELL,
} from '../layout/line-compatibility.js';
import { type LayoutImageSeg, type LayoutSeg, type LayoutTextSeg, type LineLayoutEnvironment, type RubyGroup, type TateChuYokoLineCell } from './model.js';
import { charScaleFactor, retainHorizontalPunctuationInkClearance } from './advance.js';
import { assignEastAsianAutoSpace } from './east-asian-autospace.js';
import {
  balancedRunSpacingDoubles,
  balancedRunSpacingFlows,
  retainBalancedRunSpacing,
  type BalancedRunSpacingDoubles,
} from './balanced-run-spacing.js';
import {
  COMPRESSIBLE_TRAILING_FULL_WIDTH_PUNCTUATION,
  characterSpacingControlCompresses,
  nearbyTextRunLookup,
  formatNoteNumber,
  dividesLikeIdeograph,
  breaksBetweenCharacters,
  hasCJKBreakOpportunity,
  holdsHangul,
  isKorean,
  koreanWordParts,
  lastStrongLetter,
  rtlNumbers,
  type RtlNumbers,
  resolveFieldText,
  splitByEastAsia,
  digitSlices,
  type DigitSlice,
  splitSmallCapsCase,
  splitTextForLayout,
  isWordGlueCodeUnit,
} from './text-runs.js';
import {
  indexedFontMetrics,
  selectResourceAverageWidthMetric,
  selectResourceMetric,
  selectedFontLineMetric,
  fontLineBoxProjection,
  projectedResourceMetric,
  type MetricTupleIndex,
} from './font-metrics.js';

/** §17.3.3.1 `w:clear` of a break run, a parser-private fact beside the
 *  public run (BreakRunLayoutFacts), as a line-break segment field. */
function clearOf(run: object): { clear?: NonNullable<BreakRunLayoutFacts['clear']> } {
  const clear = (run as BreakRunLayoutFacts).clear;
  return clear ? { clear } : {};
}

/** Resolve §17.3.2.14 region geometry after raw Canvas advances are available.
 *  Region membership was fixed over tab-delimited source fragments in
 *  {@link buildSegments}; width and code-point count are deliberately derived
 *  here from the emitted segments so script/case transformations cannot create
 *  a second source of truth. */
export function resolveFitTextSegments(
  segments: LayoutTextSeg[],
  scale: number,
  measureNaturalWidthPx: (segment: LayoutTextSeg) => number,
): void {
  const regionSegments = new Map<number, LayoutTextSeg[]>();
  for (const segment of segments) {
    if (segment.fitTextRegionIndex === undefined) continue;
    const members = regionSegments.get(segment.fitTextRegionIndex) ?? [];
    members.push(segment);
    regionSegments.set(segment.fitTextRegionIndex, members);
  }

  for (const members of regionSegments.values()) {
    const first = members.find((segment) => segment.fitTextVal !== undefined);
    if (!first || first.fitTextVal === undefined) continue;

    let naturalWidthPx = 0;
    let charCount = 0;
    for (const segment of members) {
      // Resolution may run again on the same segments (another pass or scale):
      // start from the authored w:w, never from a previous compression scale.
      if (!('fitTextAuthoredCharScale' in segment)) segment.fitTextAuthoredCharScale = segment.charScale;
      segment.charScale = segment.fitTextAuthoredCharScale;
      naturalWidthPx += measureNaturalWidthPx(segment) * charScaleFactor(segment);
      charCount += [...segment.text].length;
    }

    const resolved = groupFitTextRegions(
      [
        {
          fitTextValTwips: first.fitTextVal,
          charCount,
          naturalWidthPx,
        },
      ],
      scale,
    )[0];
    if (!resolved) continue;
    members.forEach((segment, index) => {
      // `word-fit-text-inter-character-expansion`: compression travels through the
      // w:w glyph-scale path, so measurement, hit geometry and paint agree.
      if (resolved.glyphScale !== 1) segment.charScale = charScaleFactor(segment) * resolved.glyphScale;
      segment.fitTextPerGapPx = resolved.perGapPx;
      segment.fitTextTrailingPadPx =
        index === members.length - 1 ? resolved.trailingPadPx : undefined;
      segment.fitTextRegionStart = index === 0 ? true : undefined;
      segment.fitTextRegionEnd = index === members.length - 1 ? true : undefined;
    });
  }
}

export interface SegmentBuildContext {
  readonly runs: readonly ParagraphLayoutRun[];
  readonly environment: LineLayoutEnvironment;
  readonly segs: LayoutSeg[];
  readonly fitTextFragmentEntryByKey: Map<string, number>;
  readonly fitTextRegionByEntry: Map<number, number>;
  readonly selectedMetric: (
    selected: FontResolution | undefined,
    probeText: string,
  ) => ResolvedFontMetric | undefined;
  readonly selectedAverageWidth: (
    selected: FontResolution | undefined,
    probeText: string,
  ) => number | undefined;
  /** The last strong letter before the text being appended in its stretch of
   * w:rtl text (WORD_RUN_DIRECTION_ISOLATE); undefined at the stretch's start. */
  lastLetter?: 'L' | 'R' | 'AL';
  /** LIBREOFFICE_PARAGRAPH_BIDI: the text that takes the complex-script slot. */
  complexSlots?: ComplexSlots;
}

/** The §17.3.2.26 slots a run's text is shaped with (as pushSegmentPiece
 * requests them), for judging its symbol-encoded text. */
function runSymbolRequest(
  run: ParagraphTextBearingRun & Readonly<{ fontFamily?: string | null }>,
  cs: boolean,
): Omit<SymbolTextRequest, 'text'> {
  const ascii = run.fontFamily ?? null;
  return {
    fonts: run.fontSlots?.direct ?? {
      ascii,
      highAnsi: run.fontFamilyHighAnsi ?? ascii,
      eastAsia: run.fontFamilyEastAsia ?? ascii,
      complexScript: run.fontFamilyCs ?? ascii,
    },
    themeFonts: run.fontSlots?.theme,
    themeFontPresence: run.fontSlots?.themePresent,
    weight: (cs ? run.boldCs ?? false : run.bold) ? 700 : 400,
    style: (cs ? run.italicCs ?? false : run.italic) ? 'italic' : 'normal',
    complexScript: cs,
    fontHint: run.fontHint,
    eastAsiaLanguage: run.langEastAsia,
  };
}

/** Whether any slot of the run names a symbol-encoded font. */
function runHasSymbolSlot(request: Omit<SymbolTextRequest, 'text'>): boolean {
  return [request.fonts, request.themeFonts].some((slots) => slots
    && [slots.ascii, slots.highAnsi, slots.eastAsia, slots.complexScript].some(isSymbolFontFamily));
}

/** Symbol-encoded text (core symbol-font.ts) as the faces this layout's text
 * service selects for each scalar's slot draw it, judged in its measuring
 * context: codes a selected symbol face owns stay, the rest convert to
 * Unicode. Without layout services no face can be judged: `family` converts
 * through the 0.89 subset. */
function symbolSegments(
  environment: LineLayoutEnvironment,
  text: string,
  family: string | null | undefined,
  request: Omit<SymbolTextRequest, 'text'>,
): readonly SymbolTextSegment[] {
  return environment.layoutServices?.text.symbolText?.({ ...request, text })
    ?? symbolTextToUnicodeSegments(text, family);
}

/** The line metrics of a segment converted from a symbol font, as a measured
 * face of those sides would give them; exact spacing takes no face's box. */
function symbolLineBoxMetrics(
  box: NonNullable<ReturnType<typeof convertedSymbolLineBox>>,
  environment: LineLayoutEnvironment,
): Partial<LayoutTextSeg> {
  return environment.lineSpacing?.rule === 'exact' ? {} : {
    resolvedLineHeightRatio: box.lineHeightRatio,
    resolvedLatinGridCellAllocation: true,
    resolvedFarEastLineClass: undefined,
    resolvedResourceVerticalMetric: true,
    resolvedDesignAscentRatio: box.designAscentRatio,
    resolvedDesignDescentRatio: box.designDescentRatio,
    resolvedEastAsianLineHeightRatio: undefined,
  };
}

/** Whether every run of the ruby base starting at `index` (the run that
 * carries the guide and the w:rubyBase runs that continue it) lies inside the
 * rightVertical column's evidence: left-to-right text of no complex script
 * and no cursively joining or right-to-left control character. The cell is one
 * geometry, so one outside run keeps the whole cell on the previous
 * placement. */
function rubyBaseAdmitsColumn(runs: readonly ParagraphLayoutRun[], index: number): boolean {
  for (let i = index; i < runs.length; i++) {
    const run = runs[i]!;
    if (i > index && !('rubyBaseContinuation' in run && run.rubyBaseContinuation)) break;
    if (run.type !== 'text') continue;
    if (run.rtl === true || run.cs === true || hasStrongRtl(run.text ?? '') || joinsCursively(run.text ?? '')) return false;
  }
  return true;
}

/** ECMA-376 §17.3.2.5/§17.3.2.33 change displayed case, not run ownership.
 * §17.3.3.30 symbol normalization may also expand a scalar to a surrogate
 * pair. Scope and offsets use the complete display string after both changes;
 * small-caps size pieces and tabs cannot create independent Arabic proof.
 * Hidden runs are omitted by the parser (§17.3.2.41), not merged into this run.
 */
function transformedRunText(
  text: string,
  run: Extract<ParagraphLayoutSource['runs'][number], { type: 'text' | 'field' }>,
  environment: LineLayoutEnvironment,
): string {
  const r: ParagraphTextBearingRun = run;
  const display = run.allCaps || run.smallCaps ? text.toUpperCase() : text;
  const cs = r.rtl === true || r.cs === true;
  const request = runSymbolRequest(r, cs);
  const symbolic = environment.layoutServices?.text.symbolText ? runHasSymbolSlot(request) : undefined;
  const map = (text: string, family: string | null | undefined) => (symbolic ?? isSymbolFontFamily(family))
    ? symbolSegments(environment, text, family, request).map((part) => part.text).join('') : text;
  if (cs) return map(display, r.fontFamilyCs ?? run.fontFamily);
  if (environment.layoutServices?.text) return map(display, run.fontFamily);
  return splitByEastAsia(display).map((part) => map(part.text,
    part.ea ? r.fontFamilyEastAsia ?? run.fontFamily : run.fontFamily)).join('');
}

/** The run context of a piece that is its own complete display run: a metric
 * probe, an optional-hyphen glyph, a note label or a field result. The piece
 * is emitted through the run's case and §17.3.3.30 symbol transforms, so its
 * context must be that same transformed text, never the authored string: a
 * symbol face that lacks a code (Symbol 'x', '-') converts it (#2192). */
function ownRunContext(
  text: string,
  run: Extract<ParagraphLayoutSource['runs'][number], { type: 'text' | 'field' }>,
  environment: LineLayoutEnvironment,
): Readonly<{ text: string; offset: number }> {
  return { text: transformedRunText(text, run, environment), offset: 0 };
}

export function appendTextPiece(
  state: SegmentBuildContext,
  text: string,
  base: Extract<ParagraphLayoutSource['runs'][number], { type: 'text' | 'field' }>,
  vertAlign: 'super' | 'sub' | null,
  sourceRunIndex: number,
  fullRunContext: Readonly<{ text: string; offset: number }>,
  sourceFragmentIndex?: number,
  joinPreviousRun = false,
): void {
  const {
    environment,
    segs,
    fitTextFragmentEntryByKey,
    fitTextRegionByEntry,
    selectedMetric,
    selectedAverageWidth,
  } = state;
  const r: ParagraphTextBearingRun = base;
  const overflowPunctuationEastAsianRun = EAST_ASIAN_RE.test(text) ? true : undefined;
  const acquiredTypography = (
    r as ParagraphTextBearingRun &
      Readonly<{
        typographyInput?: import('../layout/typography-input.js').RunTypographyAcquisitionInput;
      }>
  ).typographyInput;
  // ECMA-376 §17.16.18 stores a complex field's instruction/result across
  // several physical runs. The parser rebuilds recomputed PAGE/NUMPAGES as a
  // single FieldRun, while its complete effective §17.3.2 run properties live
  // on the immutable typography acquisition sidecar. Consume those effective
  // facts exactly like an ordinary text run so the field result does not lose
  // baseline position or the core character-metric axes used by measure/paint.
  const acquiredValue = <T>(
    value: import('../layout/typography-input.js').TypographyValueInput<T> | undefined,
    fallback: T | undefined,
  ): T | undefined => (value?.status === 'valid' && value.value !== null ? value.value : fallback);
  const effectiveVertAlign =
    acquiredValue(acquiredTypography?.verticalAlign, vertAlign ?? undefined) ?? null;
  const effectivePosition = acquiredValue(acquiredTypography?.positionPt, r.position);
  const effectiveCharacterSpacing = acquiredTypography?.characterSpacingPt ?? r.charSpacing;
  // ECMA-376 §17.3.2.35 gives an authored run an explicit character pitch.
  // Word observation: a positive `w:spacing` owns that expanded pitch and suppresses
  // document-level §17.15.1.18 punctuation whitespace compression for the
  // run. Combining both adjustments collapses consecutive Japanese closing
  // punctuation even though Word preserves the authored spacing.
  const documentCharacterCompressionApplies =
    wordDocumentCharacterCompressionApplies(effectiveCharacterSpacing);
  const effectiveCharacterScale = acquiredTypography?.characterScale ?? r.charScale;
  // WORD_KERN_THRESHOLD_AUTHORITY: keep the resolved value, including zero,
  // so every measurement/paint consumer uses the same threshold decision.
  const effectiveKerningThreshold = acquiredTypography?.kerningThresholdPt ?? r.kerning;
  const effectiveSnapToGrid = acquiredTypography?.snapToGrid ?? r.snapToGrid;
  // §17.3.2.33 small caps are sized per character: lowercase LETTERS render two
  // points smaller, uppercase letters and non-alphabetic characters at the full
  // run size. `reduced` (set per case-piece in the loop below) carries that onto
  // each emitted segment; calcEffectiveFontPx shrinks only the reduced ones.
  // allCaps (§17.3.2.5) and non-caps runs are a single, non-reduced piece.

  // Ruby annotation rides with the WHOLE base text (typically 1-2 chars).
  // Splitting on word boundaries would lose the association, so attach
  // the annotation only to the first emitted segment.
  const baseRuby = r.ruby;
  const runFontSizePt = baseRuby ? acquiredTypography?.ruby?.runFontSizePt : undefined;
  const rubyAlign = baseRuby ? acquiredValue(acquiredTypography?.ruby?.align, undefined) : undefined;
  // §17.3.3.24: each w:rt run keeps its own properties; the guide is shaped
  // run by run when the runs spell the guide text.
  const authoredGuideRuns = baseRuby ? acquiredTypography?.ruby?.guideRuns : undefined;
  const guideRuns = baseRuby && authoredGuideRuns && authoredGuideRuns.length > 0
    && authoredGuideRuns.map((guideRun) => guideRun.text).join('') === baseRuby.text
    ? authoredGuideRuns.map((guideRun) => ({
        text: guideRun.text,
        fonts: guideRun.fonts ?? {},
        bold: guideRun.bold,
        italic: guideRun.italic,
        boldCs: guideRun.boldCs === true,
        italicCs: guideRun.italicCs === true,
        rtl: guideRun.rtl === true,
        // §17.3.2.30 / §17.3.2.7: either makes the run complex script, as
        // for a base run.
        complexScript: guideRun.rtl === true || guideRun.cs === true,
        ...(guideRun.fontHint === 'eastAsia' || guideRun.fontHint === 'cs' || guideRun.fontHint === 'default'
          ? { fontHint: guideRun.fontHint as 'eastAsia' | 'cs' | 'default' } : {}),
      }))
    : undefined;
  const languageRun = authoredGuideRuns && wordRubyGuideLanguageRun(authoredGuideRuns);
  const guideLanguages = languageRun && (languageRun.lang !== undefined
    || languageRun.langEastAsia !== undefined || languageRun.langBidi !== undefined)
    ? {
        ...(languageRun.lang !== undefined ? { language: languageRun.lang } : {}),
        ...(languageRun.langEastAsia !== undefined ? { canvasEastAsiaLanguage: languageRun.langEastAsia } : {}),
        ...canvasLanguageAxes(languageRun),
      }
    : undefined;
  const ruby = baseRuby
    ? {
        text: baseRuby.text,
        fontSizePt: baseRuby.fontSizePt,
        ...(baseRuby.hpsRaisePt != null ? { hpsRaisePt: baseRuby.hpsRaisePt } : {}),
        ...(rubyAlign ? { align: rubyAlign } : {}),
        ...(runFontSizePt === undefined ? {} : { runFontSizePt }),
        ...(guideRuns ? { guideRuns } : {}),
        ...(guideLanguages ? { guideLanguages } : {}),
      }
    : undefined;
  // WORD_RUBY_ALIGN_PLACEMENT: every piece emitted from a ruby base shares
  // one cell, created with the base's first run. §17.3.3.25: a later
  // w:rubyBase run (rubyBaseContinuation) joins the cell the run before it
  // belongs to.
  const continuation = !ruby && 'rubyBaseContinuation' in r && r.rubyBaseContinuation;
  const previousSegment = continuation ? segs.at(-1) : undefined;
  const rubyGroup: RubyGroup | undefined = ruby
    ? {
      ruby,
      pieces: [],
      ...(environment.paragraphRtl === true ? { baseRtl: true } : {}),
      // Outside the controls' evidence a base keeps the previous placement:
      // a character-allocation grid (the column bypasses its cell
      // allocation) and right-to-left or complex-script text (bidi cluster
      // geometry would absorb the column's width, and joining scripts take
      // no tracking).
      // A guide of no size has no column to stand: the vertical glyph plan
      // divides by the guide size.
      ...(ruby.align === 'rightVertical' && ruby.fontSizePt > 0 && environment.horizontalLineFlow === true
        && environment.characterGridActive !== true && environment.paragraphRtl !== true
        && rubyBaseAdmitsColumn(state.runs, sourceRunIndex)
        ? { rightVerticalColumn: true as const } : {}),
      guideFaceLine: (font, guideText) => guideFaceLine(environment, selectedMetric, font, guideText),
    }
    : previousSegment && 'text' in previousSegment
      ? rubyCellOf(previousSegment) : undefined;
  const revision = r.revision;
  const rtl = r.rtl === true ? true : undefined;
  const fitTextFragmentEntryIndex =
    sourceFragmentIndex === undefined
      ? undefined
      : fitTextFragmentEntryByKey.get(`${sourceRunIndex}:${sourceFragmentIndex}`);
  const fitTextRegionIndex =
    fitTextFragmentEntryIndex === undefined
      ? undefined
      : fitTextRegionByEntry.get(fitTextFragmentEntryIndex);

  // WORD_TOP_LINE_PUNCTUATION_COMPRESSION is measured for horizontal runs
  // without ruby or fitText. Any fitText (a field result's too, which has no
  // region index) declines. The language and the direction are those of the
  // mark itself (top-line-punctuation.ts): a segment can cross language
  // ranges, and a wrapped tail starts inside it.
  const topLinePunctRun = environment.topLinePunct === true && environment.verticalCJK !== true
    && rubyGroup === undefined
    && fitTextRegionIndex === undefined && r.fitTextVal === undefined
    && acquiredTypography?.fitText === undefined ? true as const : undefined;
  // WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH was measured in horizontal lines and in turned cells,
  // outside fitText (a field result's too, which has no region index); a
  // complex-script or mapped-symbol piece declines at emission.
  const balancedRunSpacingPt = compatOf(environment).balanceSingleByteDoubleByteWidth
    && balancedRunSpacingFlows(environment)
    && fitTextRegionIndex === undefined && r.fitTextVal === undefined
    && acquiredTypography?.fitText === undefined ? effectiveCharacterSpacing ?? 0 : undefined;

  // IX1 — resolve the run's hyperlink target ONCE (§17.16.22 external URL /
  // §17.16.23 internal anchor). An external URL (`r.hyperlink`) wins over the
  // internal `w:anchor` when both are present, matching the parser's rule.
  // The same target lookup applies to text and field results.
  const hyperlink: HyperlinkTarget | undefined = r.hyperlink
    ? { kind: 'external', url: r.hyperlink }
    : r.hyperlinkAnchor
      ? { kind: 'internal', ref: r.hyperlinkAnchor }
      : undefined;

  // ECMA-376 §17.3.2.26 content classification. w:rtl/w:cs selects the cs
  // axis except for a character assigned eastAsia while rFonts@hint=eastAsia;
  // that protected span keeps the non-cs East Asian formatting axis.
  // NOTE rFonts@cs (fontFamilyCs) alone is just a font SLOT and must NOT
  // force cs: a Latin run can carry cstheme and szCs while still using w:sz.
  const forceCs = r.rtl === true || r.cs === true;

  // Complex-script (cs) formatting sources. SIZE (§17.3.2.39 szCs) and TYPEFACE
  // (§17.3.2.26 rFonts@cs) fall back to their Latin counterpart when absent.
  // A parsed w:rtl or w:cs run always names its szCs size, never the size of
  // `w:sz`; the size fallback serves hand-built models. But BOLD (§17.3.2.3
  // bCs) and ITALIC (§17.3.2.17 iCs) are independent toggles: absent
  // `bCs`/`iCs` defaults off and must not inherit Latin-axis `w:b`/`w:i`,
  // which govern only non-complex content.
  const csFontSize = r.fontSizeCs ?? base.fontSize;
  const csFontFamily = r.fontFamilyCs ?? base.fontFamily;
  const highAnsiFontFamily = r.fontFamilyHighAnsi ?? base.fontFamily;
  const csBold = r.boldCs ?? false;
  const csItalic = r.italicCs ?? false;

  // ECMA-376 §17.3.2.26 eastAsia axis. Within a non-complex-script slice, CJK
  // code points take the eastAsia face while Latin/digits keep the ascii face
  // (`base.fontFamily`). Only `DocxTextRun` carries the axis; absent (field
  // runs / single-axis parser output) ⇒ fall back to ascii. Text-box runs feed
  // this same builder (via `shapeRunToDocRun`), so a text box's per-script face
  // is picked here too. Bold/italic/size are NOT axis-specific here — eastAsia
  // shares the Latin (non-cs) toggles, so only the family differs.
  const eaFontFamily = r.fontFamilyEastAsia ?? base.fontFamily;

  const emissionState: SegmentEmissionState = {
    base,
    joinPreviousRun,
    environment,
    segs,
    selectedMetric,
    selectedAverageWidth,
    r,
    sequenceRun: r,
    languageRanges: (r as ParagraphTextBearingRun & SequenceLanguages).languageRanges,
    languageRangeRuns: undefined,
    shapeLanguageRanges: undefined,
    crossesLanguageRanges: false,
    lastLetter: state.lastLetter,
    number: false,
    arabicNumber: false,
    effectiveVertAlign,
    effectivePosition,
    effectiveCharacterSpacing,
    documentCharacterCompressionApplies,
    effectiveCharacterScale,
    effectiveKerningThreshold,
    effectiveSnapToGrid,
    ruby,
    rubyGroup,
    revision,
    fitTextFragmentEntryIndex,
    fitTextRegionIndex,
    csFontSize,
    csFontFamily,
    highAnsiFontFamily,
    csBold,
    csItalic,
    eaFontFamily,
    sourceRunIndex,
    sourceFragmentIndex,
    hyperlink,
    rtl,
    overflowPunctuationEastAsianRun,
    topLinePunctRun,
    balancedRunSpacingPt,
    reduced: false,
    firstSeg: true,
    gluePending: false,
    scopeContext: {
      text: fullRunContext.text,
      cursor: fullRunContext.offset,
    },
  };
  // True while the next emitted segment should be GLUED to the previous one
  // (a small-caps case-piece that continues the same word). Consumed by the
  // first pushSeg of the piece so only that segment carries joinPrev.

  // Script slot for an emitted segment (§17.3.2.26): 'cs' = complex-script
  // (Arabic/Hebrew/...), 'ea' = East-Asian (CJK → eastAsia face), 'latin' =
  // Latin/digits/neutral (ascii face). Each segment stays SINGLE-FONT — one
  // family for its whole `.text` — so the measure==draw / docGrid char-grid
  // invariant holds and the draw loop needs no per-segment font switching.
  const pushSeg = (
    text: string,
    cs: boolean,
    fontFamily: string | null,
    authoritativeSpan?: TextShapeSpan,
    compressCharacterWhitespace = false,
    mappedSymbolUnicode = false,
  ): void =>
    pushSegmentPiece(
      emissionState,
      text,
      cs,
      fontFamily,
      authoritativeSpan,
      compressCharacterWhitespace,
      mappedSymbolUnicode,
    );
  // With a text service every slot is judged as the shaper selects it;
  // without one, only the emitted family (the 0.89 rule).
  const symbolicRun = (cs: boolean): boolean | undefined => environment.layoutServices?.text.symbolText
    ? runHasSymbolSlot(runSymbolRequest(r, cs)) : undefined;
  const emit = (word: string, slot: 'cs' | 'ea' | 'latin') => {
    const cs = slot === 'cs';
    const fontFamily =
      slot === 'cs' ? csFontFamily : slot === 'ea' ? eaFontFamily : base.fontFamily;
    // ECMA-376 §17.3.2.26 + §17.3.3.30: a run whose rFonts axis is a symbol
    // font (Symbol, Wingdings, Wingdings 2/3, Webdings) stores the FONT's own
    // codes, bare or F0-shifted into the PUA. The text service judges the
    // face that slot selects in this layout's measuring context (core
    // symbol-face.ts): codes that face draws stay in it; the others become
    // Unicode and are drawn in a generic fallback (fontFamily=null): keeping
    // the symbol family would let its symbol cmap re-read the Unicode code
    // point as the WRONG glyph. Done once at build time so measure==draw (the
    // seg.text is never transformed later).
    if (symbolicRun(cs) ?? isSymbolFontFamily(fontFamily)) {
      const request = runSymbolRequest(r, cs);
      const parts = symbolSegments(environment, word, fontFamily, request);
      const box = parts.some((part) => part.mapped)
        ? environment.layoutServices?.text.symbolLineBox?.({ ...request, text: word }) : undefined;
      for (const part of parts) {
        const first = segs.length;
        pushSeg(part.text, cs, part.mapped ? null : fontFamily, undefined, false, part.mapped);
        // The run may name the symbol font for another slot than this text's.
        for (const seg of segs.slice(first)) {
          if (!('text' in seg)) continue;
          if (part.mapped || isSymbolFontFamily(seg.authoredFontFamily)) seg.symbolFontText = true;
          if (part.mapped && box) Object.assign(seg, symbolLineBoxMetrics(box, environment));
        }
      }
      return;
    }
    pushSeg(word, cs, fontFamily);
  };

  // A non-complex-script slice still mixes scripts at the CJK boundary: emit
  // its maximal CJK runs on the 'ea' (eastAsia) slot and the rest on 'latin'
  // (ascii). Keeps each emitted segment single-font (so a serif ascii digit
  // sits next to a gothic eastAsia title) without changing the cs path.
  const emitNonCs = (slice: string) => {
    if (environment.layoutServices?.text) {
      // `w:sym` is parsed as a one-run private-encoding character carrying
      // its own Symbol/Wingdings family (§17.3.3.30). Keep normalization in
      // front of the service-backed script splitter as well as the legacy
      // path; otherwise a PUA code point such as Symbol F0B0 reaches Canvas
      // unchanged and renders as tofu.
      if (symbolicRun(false) ?? isSymbolFontFamily(base.fontFamily)) {
        emit(slice, 'latin');
        return;
      }
      pushSeg(slice, false, base.fontFamily);
      return;
    }
    for (const part of splitByEastAsia(slice)) emit(part.text, part.ea ? 'ea' : 'latin');
  };

  // WORD_KOREAN_WORD_BREAKS: only a run in Korean or with Hangul has words to
  // keep.
  const korean = isKorean(r.langEastAsia);
  const koreanWords = environment.koreanWords === true
    && (korean || holdsHangul(text) || emissionState.languageRanges?.some((range) => isKorean(range.langEastAsia)) === true);
  const emitWord = (word: string): void => {
    // Mixed Arabic+Latin word (no w:rtl / w:cs): split at script boundaries
    // so each side gets its own (cs vs Latin) size and typeface; the non-cs
    // side then sub-splits at CJK boundaries for the eastAsia face.
    // ECMA-376 §17.3.2.26 selects the cs axis only when w:cs/w:rtl
    // forces the run. Arabic/Hebrew code points in an ordinary run stay
    // on ascii/hAnsi; the text service performs the remaining grapheme-
    // safe East Asian slot split.
    if (!koreanWords) {
      emitNonCs(word);
      return;
    }
    const ranges = emissionState.languageRanges;
    const offset = emissionState.scopeContext.cursor;
    for (const part of koreanWordParts(word, ranges
      ? (at) => isKorean(ranges[languageRangeIndex(ranges, offset + at)]!.langEastAsia) : () => korean)) {
      const first = segs.length;
      emitNonCs(part.text);
      if (part.whole) for (const seg of segs.slice(first)) {
        if ('text' in seg && hasCJKBreakOpportunity(seg.text)) seg.wholeWord = true;
      }
    }
  };
  // Small caps split the run into full-size (uppercase-origin / non-cased) and
  // reduced (lowercase-origin) case-pieces; everything else is one piece. Each
  // piece is still UPPERCASED for display (allCaps or smallCaps), and `reduced`
  // drives its segments' size — see splitSmallCapsCase / calcEffectiveFontPx.
  const casePieces = base.smallCaps ? splitSmallCapsCase(text) : [{ text, reduced: false }];
  let prevPieceText = '';
  for (const piece of casePieces) {
    emissionState.reduced = piece.reduced;
    // Glue this piece's FIRST segment to the previous piece when they continue
    // the same word (the previous piece did not end at a space) — so a
    // small-caps word's full-cap initial and reduced remainder stay on one line.
    emissionState.gluePending = prevPieceText.length > 0 && !/\s$/.test(prevPieceText);
    prevPieceText = piece.text;
    const displayText = base.allCaps || base.smallCaps ? piece.text.toUpperCase() : piece.text;
    for (const word of splitTextForLayout(displayText)) {
      if (state.complexSlots) {
        for (const slice of complexSlotSlices(state.complexSlots, emissionState.scopeContext.cursor, word)) {
          const first = segs.length;
          // A symbol keeps its font: its code means nothing in another one.
          if (forceCs || (slice.complex && !(symbolicRun(false) ?? isSymbolFontFamily(base.fontFamily)))) emit(slice.text, 'cs');
          else emitWord(slice.text);
          const { levels, edges } = state.complexSlots.bidi;
          let { start } = slice;
          for (const seg of segs.slice(first) as LayoutTextSeg[]) {
            seg.bidiSpan = { levels, edges, start };
            start += seg.text.length;
          }
        }
      } else if (forceCs) {
        // The numbers of a w:rtl run are segments of their own (digitSlices).
        if (r.rtl !== true) {
          emit(word, 'cs');
          continue;
        }
        for (const slice of bidiDigitSlices(emissionState, word)) {
          emissionState.number = slice.number;
          emissionState.arabicNumber = slice.arabic;
          emit(slice.text, 'cs');
        }
      } else {
        emitWord(word);
      }
    }
  }
}

/** Whether the seam between two adjacent text pieces is a UAX #14 no-break
 * pair. `beforeCp` classifies the left side: its last scalar, or (LB9) the
 * base of its last cluster where the caller knows that cluster. One-way:
 * false means unsupported/deferred, never "break allowed". The caller checks
 * whitespace on both sides of the seam first (source runs may start with
 * whitespace even though ASCII spaces normally remain attached to the
 * preceding splitTextForLayout token). */
export function uax14SeamJoins(previous: string, current: string, beforeCp: number | undefined): boolean {
  // Callers have already rejected whitespace on either side of the seam (an
  // actual wrap boundary), so it is checked once, before scalar extraction.
  const afterCp = current.codePointAt(0);
  if (beforeCp === undefined || afterCp === undefined) return false;
  // U+200B is the explicit zero-width-space opportunity from LB8 and is not
  // included in JavaScript's \s character class.
  if (beforeCp === 0x200b || afterCp === 0x200b) return false;
  // SEA uses the application's dictionary tailoring, so the LB1 SA→AL default
  // must not suppress a real word boundary. CJK keeps its established
  // per-character split / kinsoku path and sparse-line safeguards.
  if (containsSeaScript(previous) || containsSeaScript(current)) return false;
  if (hasCJKBreakOpportunity(previous) || hasCJKBreakOpportunity(current)) return false;
  if (isUax14NoBreakPair(beforeCp, afterCp)) return true;
  // LB19a and LB22: a curly quote or an ellipsis takes the hAnsi slot
  // (ECMA-376 §17.3.2.26), so it sits in its own segment beside ASCII letters.
  // Word for Windows 16.0.20625 keeps `a”[b]`, `a”(b)`, `a”b`, `a’b`, `“’a`
  // and `a……` whole and moves them to the next line.
  // Judged on the scalar at the seam, not on a cluster base: the pair defers
  // after a combining mark or ZWJ.
  const seamCp = [...previous].at(-1)?.codePointAt(0);
  return seamCp !== undefined && isUax14QuotationOrInseparableNoBreakPair(seamCp, afterCp);
}

/** WORD_KOREAN_WORD_BREAKS: a formatting or font seam beside a Korean word is
 * no break opportunity unless the text on the other side breaks between its
 * characters. The caller checks whitespace, U+3000 included, and the breaks
 * after dashes first. */
function koreanWordGoesOn(previous: LayoutTextSeg, current: LayoutTextSeg): boolean {
  return (previous.wholeWord === true || current.wholeWord === true)
    && !breaksBetweenCharacters(previous) && !breaksBetweenCharacters(current)
    && !previous.text.endsWith('\u200b') && !current.text.startsWith('\u200b')
    && !containsSeaScript(previous.text) && !containsSeaScript(current.text);
}

/** A request of text crossing language ranges in the language state of its
 * first U+0020 (that of its first unit when it has none): the state a
 * generated space or cell probe standing in for the text's spaces shapes in. */
function spaceLanguageStateRequest(request: Readonly<TextShapeRequest>, text: string): Readonly<TextShapeRequest> {
  const space = text.indexOf(' ');
  return space < 0 ? request : textShapeRequestAtStart(sliceTextShapeRequest(request, space, space + 1));
}

/** Whether `request` names a language state the width-balance metric key
 * must separate (field reads first: text naming no language takes no tag
 * work). */
function widthBalanceRequestNamesLanguage(request: Readonly<TextShapeRequest>): boolean {
  return request.canvasLanguagePin !== undefined || request.eastAsiaLanguage !== undefined
    || request.scriptClassLanguage !== undefined || request.canvasEastAsiaLanguage !== undefined
    || (request.language !== undefined && canvasLanguageTag(request.language) !== undefined);
}

/** The metric-key suffix of a request naming a language. Both probes shape in
 * the request's language state: each through the acquired route decision of
 * its slot group when the request retains one, else by that slot's
 * section 17.3.2.20 axis. w:val enters as its effective tag (x-none and
 * ill-formed tags shape as untagged); w:eastAsia stays raw, as regional font
 * resolution reads it. The ideographic-cell probe shapes in the effective
 * Canvas East Asian axis: an automatic w:eastAsia (canvasEastAsiaLanguage
 * null) keeps the regional tag for fonts but shapes untagged, so it is keyed
 * apart from an explicit tag of the same value. */
function widthBalanceLanguageKeySuffix(request: Readonly<TextShapeRequest>): string {
  return '|' + JSON.stringify([canvasLanguageTag(request.language) ?? null, request.eastAsiaLanguage ?? null,
    request.canvasLanguagePin?.group ?? null, request.canvasLanguagePin?.route ?? null,
    request.canvasLanguagePin?.lang ?? null,
    ...(request.scriptClassLanguage !== undefined ? [request.scriptClassLanguage] : []),
    ...(request.canvasEastAsiaLanguage !== undefined
      ? ['ea', canvasLanguageTag(request.canvasEastAsiaLanguage ?? undefined) ?? null] : [])]);
}

/** Natural space of `segment` in the language state of `request`, cached by
 * the same key as the owner's metric. Text crossing language ranges only. */
function widthBalanceRangeNaturalSpace(
  segment: LayoutTextSeg,
  request: Readonly<TextShapeRequest>,
  cache: Map<string, number>,
): number {
  const fontSizePt = calcEffectiveFontPx(segment, 1);
  let key = [
    segment.textLayoutService!.fingerprint,
    segment.fontRoute?.fingerprint ?? 'implicit-latin',
    segment.eaFloorRoute?.fingerprint ?? 'implicit-east-asia',
    fontSizePt,
    segment.bold ? 700 : 400,
    segment.italic ? 'italic' : 'normal',
    segment.kerning ?? 'none',
  ].join('|');
  if (widthBalanceRequestNamesLanguage(request)) key += widthBalanceLanguageKeySuffix(request);
  let natural = cache.get(key);
  if (natural === undefined) {
    cache.set(key, natural = segment.textLayoutService!.shape({
      ...independentTextShapeRequest(request, ' '),
      fontSizePt,
      measure: true,
      clusterGeometry: false,
    }).advancePt);
  }
  return natural;
}

/** Text crossing language ranges: the adjustment of each run of spaces of one
 * range, which replaces that range's own natural space with the owner's half
 * cell (a seam between the spaces may change the natural advance, as a colour
 * seam there would leave each space's own). Undefined where every space takes
 * the owner's adjustment. */
function widthBalanceSpaceAdjustmentPartsOf(
  segment: LayoutTextSeg,
  ownerAdjustmentPt: number,
  cache: Map<string, number>,
): LayoutTextSeg['widthBalanceSpaceAdjustmentParts'] {
  const request = segment.textShapeRequest!;
  const ranges = request.languageRanges!;
  const offset = request.substituteContext?.offset ?? 0;
  const first = segment.text.indexOf(' ');
  if (first < 0) return undefined;
  const target = ownerAdjustmentPt
    + widthBalanceRangeNaturalSpace(segment, spaceLanguageStateRequest(request, segment.text), cache);
  const parts: Array<Readonly<{ end: number; adjustmentPt: number }>> = [];
  let differs = false;
  for (let index = first; index < segment.text.length; index += 1) {
    if (segment.text[index] !== ' ') continue;
    const range = languageRangeIndex(ranges, offset + index);
    let end = index + 1;
    // The spaces of one range share its natural advance.
    while (end < segment.text.length && (segment.text[end] !== ' '
      || languageRangeIndex(ranges, offset + end) === range)) end += 1;
    const natural = widthBalanceRangeNaturalSpace(
      segment, textShapeRequestAtStart(sliceTextShapeRequest(request, index, index + 1)), cache);
    if (!Number.isFinite(natural) || natural < 0) return undefined;
    const adjustmentPt = target - natural;
    if (adjustmentPt !== ownerAdjustmentPt) differs = true;
    parts.push(Object.freeze({ end: offset + end, adjustmentPt }));
    index = end - 1;
  }
  return differs ? Object.freeze(parts) : undefined;
}

/** A group that holds a WORD_DASH_LINE_BREAKS dash. */
const DASH_RE = /[-\u2013\u2014]/u;

/** Whether `segment` holds no ideograph but text that divides like one. */
function dividesWithoutIdeograph(segment: LayoutTextSeg): boolean {
  let divides = false;
  for (let at = 0; at < segment.text.length; at += 1) {
    if (segment.text.charCodeAt(at) <= 0x7f) continue;
    const codePoint = segment.text.codePointAt(at)!;
    if (isCjkBreakChar(codePoint)) return false;
    divides ||= dividesLikeIdeograph(segment, at);
    if (codePoint > 0xffff) at += 1;
  }
  return divides;
}

/** Resolve source-level no-break ownership and adjacent UAX14/fitText seams
 * after every display segment has been emitted. */
/** Linear projection onto immutable offset windows. A real source/font seam
 * is breakable only when the complete text proved that boundary legal. */
function projectTextBreakOffsets(group: readonly LayoutTextSeg[], offsets: readonly number[]): void {
  let cursor = 0, index = 0;
  for (const segment of group) {
    const end = cursor + segment.text.length;
    if (offsets[index] === cursor) {
      segment.joinPrev = undefined;
      segment.explicitBreakBefore = true;
      index++;
    }
    const start = index;
    while (index < offsets.length && offsets[index]! < end) index++;
    if (index > start) {
      const window: TextBreakWindow = { offsets, start, end: index, origin: cursor };
      segment.explicitBreaks = window;
    }
    cursor = end;
  }
}

export function finalizeBuiltSegments(
  runs: readonly ParagraphLayoutRun[],
  environment: LineLayoutEnvironment,
  segs: LayoutSeg[],
  balancedDoubles: BalancedRunSpacingDoubles | undefined,
): void {
  // Project acquisition-owned no-break ranges through the display case
  // transform and onto the single-font layout segments produced above.
  projectNoBreakRanges(runs, segs);
  protectGlueCharacters(segs);

  // WORD_DASH_LINE_BREAKS: the opportunities after U+002D (ECMA-376
  // §17.3.3.18), U+2013 and U+2014 that the document has (dashLineBreaks),
  // and the seams beside them that are none.
  // LB9 combining bases and grapheme boundaries use the complete displayed
  // text, irrespective of font/run seams. This acquires opportunities, without
  // splitting or merging shaped segments. Atomic cells have
  // their own owners. The kinsoku rules of the pass veto an
  // opportunity, except the one of a U+002D between letters or digits.
  // WORD_AUTOFIT_LATIN_WORD_WITH_MARK: text without an ideograph that divides
  // like one gets an opportunity beside each such character.
  const tables = environment.kinsoku?.enabled ? environment.kinsoku : DEFAULT_KINSOKU_RULES;
  const { dashLineBreaks } = compatOf(environment);
  const breaksWords = environment.wordWrapOff === true;
  let rubyOwnedRuns: Set<number | undefined> | undefined;
  for (const segment of segs) {
    if ('text' in segment && rubyCellOf(segment)) (rubyOwnedRuns ??= new Set()).add(segment.sourceRunIndex);
  }
  for (let start = 0; start < segs.length;) {
    const ordinary = (s: LayoutSeg): s is LayoutTextSeg => 'text' in s
      && s.fitTextRegionIndex === undefined
      && !rubyCellOf(s) && !s.tateChuYoko && !rubyOwnedRuns?.has(s.sourceRunIndex);
    if (!ordinary(segs[start]!)) { start++; continue; }
    let end = start;
    const group: LayoutTextSeg[] = [];
    let hasDash = false;
    let length = 0;
    let ideographLike: Set<number> | undefined;
    while (end < segs.length && ordinary(segs[end]!)) {
      const segment = segs[end++] as LayoutTextSeg;
      group.push(segment);
      hasDash ||= DASH_RE.test(segment.text);
      // WORD_WRAP_OFF_CHARACTER_BREAKS
      const everyCharacter = breaksWords && !segment.rtl && !hasStrongRtl(segment.text) && segment.seaBreaks === undefined && !hasCJKBreakOpportunity(segment.text);
      if (everyCharacter || dividesWithoutIdeograph(segment)) for (const at of [0, ...graphemeClusterOffsets(segment.text)]) {
        if (everyCharacter || dividesLikeIdeograph(segment, at)) (ideographLike ??= new Set()).add(length + at);
      }
      length += segment.text.length;
    }
    if (hasDash || ideographLike) {
      const text = group.map(segment => segment.text).join('');
      const boundaries = [...graphemeClusterOffsets(text), text.length];
      let boundaryIndex = 0, clusterStart = 0;
      // Authored noBreakHyphen owns its whole extended grapheme. Its XML
      // range can end at HY before a following mark, so test that original
      // edge as well as the displayed cluster end below.
      const protectedOffsets = new Set<number>();
      let origin = 0;
      for (const segment of group) {
        for (const range of segment.noBreakRanges ?? []) {
          protectedOffsets.add(origin + range.start);
          protectedOffsets.add(origin + range.end);
        }
        if (segment.hardJoinPrev) protectedOffsets.add(origin);
        origin += segment.text.length;
      }
      const offsets: number[] = [];
      const gluedSeams = new Set<number>();
      let cursor = 0;
      let base: number | undefined;
      // The segment that holds `clusterEnd`.
      let owner = 0, ownerEnd = group[0]!.text.length;
      const inWord = (cp: number | undefined) => cp !== undefined && /^(?:AL|HL|NU)$/u.test(lineBreakClass(cp));
      for (const scalar of text) {
        const codePoint = scalar.codePointAt(0)!;
        const cls = lineBreakClass(codePoint);
        const offset = cursor + scalar.length;
        while (boundaries[boundaryIndex]! <= cursor) boundaryIndex++;
        const clusterEnd = boundaries[boundaryIndex]!;
        const dash = isWordLineBreakDash(codePoint) && !(codePoint === 0x2014 && dashLineBreaks === 'uax14');
        if (dash && !breaksWords && base !== undefined && wordDashJoinsAfter(base)) gluedSeams.add(cursor);
        if (dash && !breaksWords && clusterEnd < text.length) {
          const after = text.codePointAt(clusterEnd)!;
          while (ownerEnd <= clusterEnd) ownerEnd += group[++owner]!.text.length;
          const vetoed = seamLeadForbidden(after, tables) || tables.lineEndForbidden.has(codePoint);
          if (wordDashBreaksBefore(base, codePoint, after, dashLineBreaks, group[owner]!.wholeWord)
            && (!vetoed || codePoint === 0x2d && inWord(base) && inWord(after))
            && text.codePointAt(clusterEnd - 1) !== 0x200d
            && !protectedOffsets.has(offset) && !protectedOffsets.has(clusterEnd)) {
            offsets.push(clusterEnd);
          } else if (codePoint === 0x2d || !wordDashBreaksWords(codePoint, dashLineBreaks)) gluedSeams.add(clusterEnd);
        } else if (ideographLike && offset === clusterEnd && clusterEnd < text.length
          && (ideographLike.has(clusterStart) || ideographLike.has(clusterEnd)) && !protectedOffsets.has(clusterEnd)
          && !/\s/u.test(scalar + text[clusterEnd]!)
          && !textBreakForbidden(text.slice(clusterStart, clusterEnd), text.codePointAt(clusterEnd), tables, undefined)) {
          offsets.push(clusterEnd);
        }
        if (offset === clusterEnd) clusterStart = clusterEnd;
        // LB9: CM/ZWJ inherit a preceding base; the grapheme check above still
        // places any dash opportunity after its complete extended grapheme.
        if (cls !== 'CM' && cls !== 'ZWJ') base = codePoint;
        cursor = offset;
      }
      projectTextBreakOffsets(group, Object.freeze(offsets));
      // A rendering seam at a rejected boundary is not an alternate route
      // around the complete-text classifier (including Hebrew and signs).
      let seam = 0;
      for (const segment of group) {
        if (gluedSeams.has(seam)) segment.joinPrev = true;
        seam += segment.text.length;
      }
    }
    start = end;
  }

  if (compatOf(environment).balanceSingleByteDoubleByteWidth) {
    // WORD_BALANCED_SPACE_CELL: every U+0020 takes half an East Asian cell,
    // except a single one between two characters set in the Latin font.
    const metricCache = new Map<string, number>();
    const adjustmentFor = (segment: LayoutTextSeg): number | undefined => {
      const service = segment.textLayoutService;
      const segmentRequest = segment.textShapeRequest;
      if (!service || !segmentRequest) return undefined;
      // The spaces' cell is probed in their own language state: for text
      // crossing language ranges, the range holding the segment's first
      // space (its spaces share one target cell; owner rule), not the
      // segment's first character. Without ranges, the segment's request.
      // Each space of a later range still replaces its own natural advance
      // (widthBalanceSpaceAdjustmentPartsOf).
      const request = segmentRequest.languageRanges === undefined
        ? segmentRequest : spaceLanguageStateRequest(segmentRequest, segment.text);
      const effectiveFontSizePt = calcEffectiveFontPx(segment, 1);
      let key = [
        service.fingerprint,
        segment.fontRoute?.fingerprint ?? 'implicit-latin',
        segment.eaFloorRoute?.fingerprint ?? 'implicit-east-asia',
        effectiveFontSizePt,
        segment.bold ? 700 : 400,
        segment.italic ? 'italic' : 'normal',
        segment.kerning ?? 'none',
      ].join('|');
      // Keys of requests without a language are unchanged.
      if (request.canvasLanguagePin !== undefined || request.eastAsiaLanguage !== undefined
        || request.scriptClassLanguage !== undefined || request.canvasEastAsiaLanguage !== undefined
        || (request.language !== undefined && canvasLanguageTag(request.language) !== undefined)) {
        key += widthBalanceLanguageKeySuffix(request);
      }
      const cached = metricCache.get(key);
      if (cached !== undefined) return cached;
      const naturalSpace = service.shape({
        ...independentTextShapeRequest(request, ' '),
        fontSizePt: effectiveFontSizePt,
        measure: true,
        clusterGeometry: false,
      }).advancePt;
      const ideographicCell = service.shape({
        ...independentTextShapeRequest(request, '\u4e00'),
        fontSizePt: effectiveFontSizePt,
        fontHint: 'eastAsia',
        measure: true,
        clusterGeometry: false,
      }).advancePt;
      if (
        !Number.isFinite(naturalSpace) ||
        !Number.isFinite(ideographicCell) ||
        naturalSpace < 0 ||
        ideographicCell <= 0
      )
        return undefined;
      const adjustmentPt = ideographicCell / 2 - naturalSpace;
      metricCache.set(key, adjustmentPt);
      return adjustmentPt;
    };
    // Natural spaces of text crossing language ranges, by metric key;
    // allocated on the first such segment.
    let naturalSpaceCache: Map<string, number> | undefined;
    let sequence: LayoutTextSeg[] = [];
    let sequenceCount = 0;
    // Whether a character set in the Latin font stands before the sequence.
    let latinBefore = false;
    const closeSequence = (latinAfter: boolean) => {
      if (wordBalancedSpaceCellApplies(sequenceCount, latinBefore, latinAfter)) {
        for (const segment of sequence) {
          segment.widthBalanceSpaceSequence = true;
          let adjustmentPt = adjustmentFor(segment);
          if (adjustmentPt === undefined) continue;
          // The run spacing is added a second time; like the first one it is
          // not scaled by w:w, which scales the adjustment.
          if (segment.balancedRunSpacingPt) adjustmentPt += segment.balancedRunSpacingPt / charScaleFactor(segment);
          segment.widthBalanceSpaceAdjustmentPt = adjustmentPt;
          if (segment.textShapeRequest?.languageRanges !== undefined) {
            const parts = widthBalanceSpaceAdjustmentPartsOf(
              segment, adjustmentPt, naturalSpaceCache ??= new Map());
            if (parts) segment.widthBalanceSpaceAdjustmentParts = parts;
          }
        }
      }
      sequence = [];
      sequenceCount = 0;
      latinBefore = latinAfter;
    };
    for (const candidate of segs) {
      // The anchor character of a floating picture separates nothing.
      if ('imagePath' in candidate && candidate.anchor) continue;
      if (!('text' in candidate) || candidate.script === 'complexScript') {
        closeSequence(false);
        continue;
      }
      const visible = candidate.text.replace(/ +$/u, '');
      if (visible !== '') {
        const latin = !candidate.noteMark && (candidate.script === 'ascii' || candidate.script === 'highAnsi');
        closeSequence(latin && !visible.startsWith('\u00a0'));
        latinBefore = latin;
      }
      if (visible.length < candidate.text.length) {
        sequence.push(candidate);
        sequenceCount += candidate.text.length - visible.length;
      }
    }
    closeSequence(false);
  }

  // A run's explicit U+0020 advance (set by producers other than DOCX)
  // replaces the natural space advance through the same per-space
  // adjustment. The adjustment is scaled with the glyphs, so it is divided
  // by the horizontal scale to keep the advance unscaled; character spacing
  // still applies.
  for (const segment of segs) {
    if (!('text' in segment) || segment.spaceAdvancePt === undefined) continue;
    const service = segment.textLayoutService;
    const request = segment.textShapeRequest;
    if (!service || !request) continue;
    const naturalSpace = service.shape({
      // (A run with an explicit space advance is never in a text sequence,
      // text-sequence.ts visibleTextRun, so its request crosses no ranges.)
      ...independentTextShapeRequest(request, ' '),
      fontSizePt: calcEffectiveFontPx(segment, 1),
      measure: true,
      clusterGeometry: false,
    }).advancePt;
    if (!Number.isFinite(naturalSpace)) continue;
    segment.widthBalanceSpaceSequence = true;
    segment.widthBalanceSpaceAdjustmentPt = segment.spaceAdvancePt / charScaleFactor(segment) - naturalSpace;
  }

  // ── UAX#14 LB13 / ECMA-376 §17.15.1.59 (行頭禁則 — line-start-forbidden) ──────
  // A character that may not BEGIN a line and OPENS a segment glued to the
  // previous text segment — no intervening whitespace, e.g. a comma or a small
  // kana authored in its own run at a formatting seam — is marked `joinPrev`,
  // so the group machinery in layoutLines keeps it with the text before it
  // ("system," wraps together instead of orphaning "," at the next line's
  // head), exactly as the same character inside one run.
  //
  // Two sources decide it:
  // - UAX #14 LB13: the ASCII closing and mid marks !),.:;?]} carry no break
  //   opportunity before them. That is a Latin rule, independent of the
  //   §17.3.1.16 `w:kinsoku` toggle and of any custom §17.15.1.59 set (which
  //   replaces the East Asian table and must not re-orphan a Latin comma).
  // - The paragraph's per-character kinsoku start table (WORD_KINSOKU_TABLES,
  //   the same set the retraction and emergency paths read inside one run):
  //   small kana and ー are not members in Japanese (seamLeadForbidden). A
  //   glued member that cannot fit is placed by
  //   break-opportunities.ts, which never lets the table run it past the band.
  //   With kinsoku off no retraction can make room for a glued group, so the
  //   seams glue by the established table (DEFAULT_KINSOKU_RULES), as they
  //   also do under the established rules (rules without spaced sets, which
  //   a paragraph falls back to: paragraph-measure.ts).
  const wordRules = environment.kinsoku ?? resolveWordKinsokuRules({});
  const seamRules = wordRules.enabled && wordRules.spacedLineStartForbidden !== undefined
    ? wordRules : DEFAULT_KINSOKU_RULES;
  for (let i = 1; i < segs.length; i++) {
    const cur = segs[i];
    if (!('text' in cur) || cur.joinPrev) continue;
    const firstCp = cur.text.codePointAt(0);
    const prev = segs[i - 1];
    // Only glue across a boundary that is NOT already a break opportunity: the
    // preceding unit must be text that does not end in whitespace (a trailing
    // space is a legal break, so the mark may legitimately start the line).
    if (firstCp === undefined || !('text' in prev) || /\s$/.test(prev.text)
      || !seamLeadForbidden(firstCp, seamRules)) continue;
    cur.joinPrev = true;
  }

  // Preserve the established Word/JLReq line-end allowance for U+3000 across
  // internal script/font/width-balance shaping seams. U+3000 is BA in UAX #14,
  // so the break opportunity is after the space; splitting the space into its
  // own internal segment must not invent an opportunity before it. A real
  // U+0020 source-run boundary is delegated to
  // wordSourceRunSpaceContinuesSequence below.
  for (let i = 1; i < segs.length; i++) {
    const cur = segs[i];
    if (!('text' in cur) || cur.joinPrev || (cur.text[0] !== ' ' && cur.text[0] !== '\u3000'))
      continue;
    const prev = segs[i - 1];
    if (!('text' in prev)) continue;
    const trailingSpaceFromSameRun = cur.sourceRunIndex === prev.sourceRunIndex;
    const compatibleSourceBoundary = wordSourceRunSpaceContinuesSequence(prev.text, cur.text);
    if (!trailingSpaceFromSameRun && !compatibleSourceBoundary) continue;
    cur.joinPrev = true;
  }

  // ── UAX #14 no-break pairs (LB14/LB23/LB23a/LB24/LB25/LB28/LB30) ──
  // buildSegments intentionally splits at run / font-script boundaries, but
  // those formatting seams are not line-break opportunities. Mark the following
  // segment so layoutLines' existing atomic-group pre-flush selects the previous
  // real opportunity instead. The shared predicate is deliberately one-way:
  // false means unsupported/deferred, never "break allowed".
  for (let i = 1; i < segs.length; i++) {
    const cur = segs[i];
    if (!('text' in cur) || cur.joinPrev || cur.explicitBreakBefore || cur.text.length === 0)
      continue;
    const prev = segs[i - 1];
    if (!('text' in prev) || prev.text.length === 0) continue;
    // Whitespace on either side of the seam is a wrap boundary; decide it
    // before expanding the previous segment into code points.
    if (/\s$/u.test(prev.text) || /^\s/u.test(cur.text)) continue;
    // LB13 and LB25 for the slash that digitSlices parts from its numbers.
    const partedSlash = (cur: LayoutTextSeg): boolean => cur.digitsAsAN === true && cur.text === '/';
    if (partedSlash(cur) || partedSlash(prev) || koreanWordGoesOn(prev, cur) || uax14SeamJoins(prev.text, cur.text, [...prev.text].at(-1)?.codePointAt(0))) cur.joinPrev = true;
  }

  // §17.3.2.14 fitText is a fixed-width, non-wrapping unit. Glue every segment
  // after the first in the RUN-grouped region, including script/small-caps
  // pieces emitted from the same source run.
  const seenFitTextRegions = new Set<number>();
  for (const seg of segs) {
    if (!('text' in seg) || seg.fitTextRegionIndex === undefined) continue;
    if (seenFitTextRegions.has(seg.fitTextRegionIndex)) seg.joinPrev = true;
    else {
      seg.fitTextRegionStart = true;
      seenFitTextRegions.add(seg.fitTextRegionIndex);
    }
  }

  // A formatting seam on either side of an authored optional marker is not
  // an ordinary break. Keep the word joined; the discretionary consumer
  // decides both the opportunity and the conditional glyph's measured cost.
  for (let index = 0; index < segs.length; index += 1) {
    const marker = segs[index];
    if (!('text' in marker)) continue;
    const inlineEndpoint = marker.optionalHyphenBreaks?.at(-1)?.offset === marker.text.length;
    if (!marker.optionalHyphen && !inlineEndpoint) continue;
    const previous = segs[index - 1];
    const next = segs[index + 1];
    if (marker.optionalHyphen && previous && 'text' in previous && !/\s$/u.test(previous.text)) marker.joinPrev = true;
    if (next && 'text' in next && !/^\s/u.test(next.text)) next.joinPrev = true;
  }
  // Mark each complete joined word once, avoiding a lookahead scan for every
  // ordinary word or formatting seam in the paragraph.
  for (let start = 0; start < segs.length;) {
    const first = segs[start];
    if (!('text' in first)) { start++; continue; }
    let end = start + 1;
    let optional = first.optionalHyphen !== undefined || Boolean(first.optionalHyphenBreaks?.length);
    while (end < segs.length) {
      const next = segs[end];
      if (!('text' in next) || !next.joinPrev) break;
      optional ||= next.optionalHyphen !== undefined || Boolean(next.optionalHyphenBreaks?.length);
      end++;
    }
    if (optional) for (let index = start; index < end; index++) {
      (segs[index] as LayoutTextSeg).optionalHyphenWord = true;
    }
    start = end;
  }

  retainHorizontalPunctuationInkClearance(segs);
  // WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND, WORD_LINE_END_PUNCTUATION_OVERHANG:
  // the marks keep their cells; the settled compressions become the capacities the line breaker draws on.
  if (environment.punctuationCompressionOnDemand !== undefined) {
    deferPunctuationCompressions(segs, (grapheme) => characterSpacingControlCompresses(
      grapheme, environment.characterSpacingControl, environment.characterSpacingKeepsPunctuationCells === true),
      environment.punctuationCompressionOnDemand === 'overhang');
  }
  retainClosingPairAdvances(environment, segs, balancedDoubles);
}

/** Paragraphs LIBREOFFICE_FONT_LINE_BOX leaves on Word's projection, as
 * before the rule: text in a vertical text box (only horizontal lines were
 * measured). */
export function keepsWordLineBoxes(runs: readonly ParagraphLayoutRun[]): boolean {
  return runs.some((run) => (run as { textBoxVertical?: boolean }).textBoxVertical === true);
}

type ImageSegmentSource = Readonly<{
  imagePath: string;
  mimeType: string;
  widthPt: number;
  heightPt: number;
  anchor?: boolean;
  inlineEffectExtent?: readonly number[];
  inlinePositionPt?: number;
  inlineObjectOrigin?: 'drawingml' | 'vmlStaticTextbox';
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  anchorXPt?: number;
  anchorYPt?: number;
  anchorXFromMargin?: boolean;
  anchorYFromPara?: boolean;
  colorReplaceFrom?: string | null;
  duotone?: unknown;
  alpha?: number;
  srcRect?: unknown;
}>;

/** The line segment of a picture, available or not (§20.4.2.8 inline,
 * §20.4.2.3 anchor). */
function imageSegment(img: ImageSegmentSource, environment: LineLayoutEnvironment): LayoutImageSeg {
  const box = img.anchor ? { widthPt: img.widthPt, heightPt: img.heightPt } : inlineEffectExtentBox(
    img.inlineEffectExtent, img.widthPt, img.heightPt, environment.uprightResourceOrientation,
    wordInlineDrawingTurnsFootprint(drawingMlInlinePictureTurn(img)),
  );
  return {
    imagePath: img.imagePath,
    mimeType: img.mimeType,
    ...(img.anchor ? {} : { inlinePicture: true as const }),
    ...(!img.anchor && img.inlinePositionPt ? { positionPt: img.inlinePositionPt } : {}),
    ...box,
    ...(!img.anchor && environment.layoutServices?.text.libreOfficeLineBoxes !== true
      ? { lineFitWidthPt: wordInlinePictureLineFitWidthPt(box.widthPt) } : {}),
    ...(!img.anchor && wordInlinePictureClipsToLine(drawingMlInlinePictureTurn(img))
      ? { clipToLine: true as const } : {}),
    rotation: img.rotation,
    flipH: img.flipH,
    flipV: img.flipV,
    anchor: img.anchor ?? false,
    anchorXPt: img.anchorXPt ?? 0,
    anchorYPt: img.anchorYPt ?? 0,
    anchorXFromMargin: img.anchorXFromMargin ?? false,
    anchorYFromPara: img.anchorYFromPara ?? false,
    colorReplaceFrom: img.colorReplaceFrom ?? undefined,
    duotone: img.duotone,
    alpha: img.alpha,
    srcRect: img.srcRect ?? undefined,
    measuredWidth: 0,
  } as LayoutImageSeg;
}

/** The line segment of a chart, available or not. ECMA-376 §21.2: flowed as a
 * picture box of the `<wp:extent>` natural size, the same LayoutImageSeg shape
 * (empty `imagePath`/`mimeType` sentinels so `'imagePath' in seg` routes it
 * through the image measurement/split path) with only a chart resource marker;
 * the model payload remains owned by the paint resource registry. A
 * `<wp:anchor>` chart (§20.4.2.3) carries `anchor: true` and its parsed
 * page-offset fields, exactly like an anchor ImageRun. */
function chartSegment(
  chartRun: Readonly<{
    widthPt: number; heightPt: number; anchor?: boolean; anchorXPt?: number; anchorYPt?: number;
    anchorXFromMargin?: boolean; anchorYFromPara?: boolean; resourceKey?: string;
    inlinePositionPt?: number;
  }>,
  environment: LineLayoutEnvironment,
): LayoutImageSeg {
  return {
    imagePath: '',
    mimeType: '',
    // Preserve the established wp:extent chart allocation. Office-produced
    // Pareto controls do not reserve this padding; other chart classes
    // remain unmeasured, so chart effect-extent reservation is unsupported
    // rather than inferred from the picture/shape rule.
    // An inline chart is counter-turned like a picture in a vertical
    // page frame, so its logical box swaps its extent (inlineEffectExtentBox).
    ...(!chartRun.anchor && environment.uprightResourceOrientation !== undefined
      ? { widthPt: chartRun.heightPt, heightPt: chartRun.widthPt }
      : { widthPt: chartRun.widthPt, heightPt: chartRun.heightPt }),
    anchor: chartRun.anchor ?? false,
    anchorXPt: chartRun.anchorXPt ?? 0,
    anchorYPt: chartRun.anchorYPt ?? 0,
    anchorXFromMargin: chartRun.anchorXFromMargin ?? false,
    anchorYFromPara: chartRun.anchorYFromPara ?? false,
    chart: true,
    ...(chartRun.anchor ? {} : { inlinePicture: true as const }),
    ...(chartRun.resourceKey === undefined ? {} : { chartResourceKey: chartRun.resourceKey }),
    ...(!chartRun.anchor && chartRun.inlinePositionPt ? { chartPositionPt: chartRun.inlinePositionPt } : {}),
    measuredWidth: 0,
  };
}

export function buildSegments(
  runs: readonly ParagraphLayoutRun[],
  environment: LineLayoutEnvironment,
): LayoutSeg[] {
  if (environment.layoutServices?.text.libreOfficeLineBoxes === true && environment.wordLineBoxes === undefined
    && keepsWordLineBoxes(runs)) {
    environment = { ...environment, wordLineBoxes: true };
  }
  const segs: LayoutSeg[] = [];
  const selectedFontMetrics =
    environment.layoutServices?.text.fontMetrics ??
    environment.layoutServices?.text.localMetrics ??
    {};
  let selectedFontMetricIndex: MetricTupleIndex | undefined;
  const metricIndex = (): MetricTupleIndex =>
    (selectedFontMetricIndex ??= indexedFontMetrics(selectedFontMetrics));
  const selectedMetric = (
    selected: FontResolution | undefined,
    probeText: string,
  ): ResolvedFontMetric | undefined => {
    if (!selected) return undefined;
    return selectResourceMetric(metricIndex(), selected, probeText);
  };
  // The xAvg of the face that paints: a selected resource's parsed OS/2
  // value, else the face's measured average width (core
  // weightedAverageCharWidth), for every face alike. The measured one is the
  // definition of OS/2 versions 0 to 2 (lower-case letters by frequency);
  // from version 3 the field is the mean of all glyphs, which a canvas cannot
  // tell, so a face like Calibri measures narrower than its field.
  const selectedAverageWidth = (
    selected: FontResolution | undefined,
    probeText: string,
  ): number | undefined => {
    if (!selected) return undefined;
    const selectedRatio = selectResourceAverageWidthMetric(metricIndex(), selected, probeText)?.averageCharWidthRatio;
    if (selectedRatio !== undefined) return selectedRatio;
    return environment.layoutServices?.text.averageCharWidthRatio?.(selected);
  };
  // Group §17.3.2.14 adjacency over SOURCE RUNS before script/font, word, or
  // small-caps segmentation, but model each tab-delimited fragment as its own
  // source unit. A tab is a position-dependent advance rather than a glyph, so a
  // non-fit kernel entry at every tab boundary prevents same-id fragments from
  // linking across it. Width/count placeholders are resolved from emitted text
  // at layout scale below.
  const fitTextFragmentEntryByKey = new Map<string, number>();
  const fitTextRuns: FitTextRun[] = [];
  for (const [runIndex, run] of runs.entries()) {
    if (run.type !== 'text') {
      fitTextRuns.push({ charCount: 0, naturalWidthPx: 0 });
      continue;
    }
    const fragments = run.text.split('\t');
    for (let fragmentIndex = 0; fragmentIndex < fragments.length; fragmentIndex += 1) {
      fitTextFragmentEntryByKey.set(`${runIndex}:${fragmentIndex}`, fitTextRuns.length);
      fitTextRuns.push({
        fitTextValTwips: run.fitTextVal,
        fitTextId: run.fitTextId,
        charCount: [...fragments[fragmentIndex]].length,
        naturalWidthPx: 0,
        charScale: run.charScale,
      });
      if (fragmentIndex < fragments.length - 1) {
        fitTextRuns.push({ charCount: 0, naturalWidthPx: 0 });
      }
    }
  }
  const fitTextRegionByEntry = new Map<number, number>();
  groupFitTextRegions(fitTextRuns, 1).forEach((region, regionIndex) => {
    for (let entryIndex = region.start; entryIndex < region.end; entryIndex += 1) {
      fitTextRegionByEntry.set(entryIndex, regionIndex);
    }
  });
  const segmentBuildContext: SegmentBuildContext = {
    runs,
    environment,
    segs,
    fitTextFragmentEntryByKey,
    fitTextRegionByEntry,
    selectedMetric,
    selectedAverageWidth,
  };

  appendRunsToSegments(runs, environment, segs, segmentBuildContext, selectedMetric);

  // One WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH judgement for the closed mark
  // pairs, the spacing pass and the automatic gap.
  const balancedDoubles = compatOf(environment).balanceSingleByteDoubleByteWidth
    && balancedRunSpacingFlows(environment) ? balancedRunSpacingDoubles() : undefined;
  finalizeBuiltSegments(runs, environment, segs, balancedDoubles);
  // WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH, after every compression pass of
  // finalizeBuiltSegments (deferPunctuationCompressions last).
  if (balancedDoubles) retainBalancedRunSpacing(segs, balancedDoubles, environment.linesAndCharsDeltaPt);
  assignEastAsianAutoSpace(segs, environment, balancedDoubles, (segment) => {
    // Only the field itself decides (WORD_EAST_ASIAN_AUTO_SPACE), and only a
    // face known to be outside the Far East class takes it.
    const metric = segment.fontResolution
      && selectResourceAverageWidthMetric(metricIndex(), segment.fontResolution, segment.text);
    return metric?.farEastCodePage === false ? metric.averageCharWidthRatio : undefined;
  });
  if (environment.punctuationCompressionOnDemand !== 'overhang') withdrawMixedSpaceEligibilityOutsideScope(segs);

  const nativeSourceText = environment.nativeUnitMinimumBandPt === undefined
    ? undefined : eligibleNativeSourceText(runs);
  return ownSourceCursor(acquireNativeSourceUnits(segs, nativeSourceText, environment), nativeSourceText);
}

// UAX #29 GB9 extenders and ZWJ can hide a base character's adjacency.
const GRAPHEME_EXTEND = /[\p{Grapheme_Extend}\u200D]/u;

/**
 * Scope of WORD_COMPRESSED_SPACE_LINE_FIT (see its registered description):
 * a paragraph whose marks are compressed unconditionally
 * (WORD_JAPANESE_PUNCTUATION_COMPRESSION_CELL) keeps the unchanged line breaker
 * when a compressible closing mark is directly followed by U+0020, where the
 * registered rule records a full retained cell. Read on the paragraph's joined text, with extender-transparent
 * base adjacency as well as scalar adjacency. This only withdraws unsupported
 * paragraphs; it cannot re-admit an excluded one. `texts` lists the segments
 * in order; `undefined` marks a non-text segment, which ends the adjacency.
 * This is not a full grapheme segmenter.
 */
export function mixedSpaceFitTextOutsideScope(texts: Iterable<string | undefined>): boolean {
  const pair = (left: string, right: string): boolean =>
    COMPRESSIBLE_TRAILING_FULL_WIDTH_PUNCTUATION.has(left) && right === ' ';
  let previous: string | undefined;
  let previousBase: string | undefined;
  for (const text of texts) {
    if (text === undefined) {
      previous = undefined;
      previousBase = undefined;
      continue;
    }
    for (const character of text) {
      if (previous !== undefined && pair(previous, character)) return true;
      if (!GRAPHEME_EXTEND.test(character)) {
        if (previousBase !== undefined && previousBase !== previous
          && pair(previousBase, character)) return true;
        previousBase = character;
      }
      previous = character;
    }
  }
  return false;
}

function withdrawMixedSpaceEligibilityOutsideScope(segs: LayoutSeg[]): void {
  if (!segs.some((segment) => 'text' in segment
    && (segment.mixedSpaceAverageWidthRatio !== undefined || segment.autoSpaceCompressible))) {
    return;
  }
  if (!mixedSpaceFitTextOutsideScope(
    segs.map((segment) => ('text' in segment ? segment.text : undefined)),
  )) return;
  for (const segment of segs) {
    if (!('text' in segment)) continue;
    segment.mixedSpaceAverageWidthRatio = undefined;
    segment.autoSpaceCompressible = undefined;
  }
}

interface SegmentEmissionState {
  readonly base: Extract<ParagraphLayoutSource['runs'][number], { type: 'text' | 'field' }>;
  readonly joinPreviousRun: boolean;
  readonly environment: LineLayoutEnvironment;
  readonly segs: LayoutSeg[];
  readonly selectedMetric: SegmentBuildContext['selectedMetric'];
  readonly selectedAverageWidth: SegmentBuildContext['selectedAverageWidth'];
  /** The run whose facts the piece being emitted takes: {@link sequenceRun},
   * or its copy in the languages of the piece's language range. */
  r: ParagraphTextBearingRun;
  /** The emitted run as acquired (a text sequence's run, or a source run). */
  readonly sequenceRun: ParagraphTextBearingRun;
  /** The §17.3.2.20 language ranges of a sequence whose runs name different
   * languages (text-sequence.ts SequenceLanguages), over its display text. */
  readonly languageRanges: readonly SequenceLanguageRange[] | undefined;
  /** {@link sequenceRun} in each range's languages, made on first use.
   * Allocated on the first language range emitted (none for untagged text). */
  languageRangeRuns: (ParagraphTextBearingRun | undefined)[] | undefined;
  /** {@link languageRanges} as shape-request language fields
   * (TextShapeRequest.languageRanges), for an ordinary and for a forced
   * complex-script piece; made on first use. */
  shapeLanguageRanges: [(readonly TextShapeLanguageRange[]) | undefined, (readonly TextShapeLanguageRange[]) | undefined] | undefined;
  /** The piece being emitted crosses language ranges: its shape request
   * carries them, and the text service shapes it range by range. */
  crossesLanguageRanges: boolean;
  /** The last strong letter of the w:rtl text emitted so far (digitSlices). */
  lastLetter: 'L' | 'R' | 'AL' | undefined;
  /** The piece being emitted: a number, and an Arabic one (digitSlices). */
  number: boolean;
  arabicNumber: boolean;
  readonly effectiveVertAlign: 'super' | 'sub' | null;
  readonly effectivePosition: number | undefined;
  readonly effectiveCharacterSpacing: number | undefined;
  readonly documentCharacterCompressionApplies: boolean;
  readonly effectiveCharacterScale: number | undefined;
  readonly effectiveKerningThreshold: number | undefined;
  readonly effectiveSnapToGrid: boolean | undefined;
  readonly ruby: { hpsRaisePt?: number | undefined; text: string; fontSizePt: number; align?: string;
    guideRuns?: readonly import('./model.js').RubyGuideRunFace[];
    guideLanguages?: import('../layout/text.js').RubyGuideLanguages } | undefined;
  readonly rubyGroup: RubyGroup | undefined;
  readonly revision:
    | {
        readonly kind: 'insertion' | 'deletion' | 'moveFrom' | 'moveTo' | string;
        readonly id?: string | undefined;
        readonly author?: string | undefined;
        readonly date?: string | undefined;
      }
    | undefined;
  readonly fitTextFragmentEntryIndex: number | undefined;
  readonly fitTextRegionIndex: number | undefined;
  readonly csFontSize: number;
  /** Of the piece being emitted ({@link pushDigitSegmentPiece}). */
  csFontFamily: string | null;
  readonly highAnsiFontFamily: string | null;
  readonly csBold: boolean;
  readonly csItalic: boolean;
  readonly eaFontFamily: string | null;
  readonly sourceRunIndex: number;
  readonly sourceFragmentIndex: number | undefined;
  readonly hyperlink: HyperlinkTarget | undefined;
  readonly rtl: true | undefined;
  readonly overflowPunctuationEastAsianRun: true | undefined;
  /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION may apply to the run's marks. */
  readonly topLinePunctRun: true | undefined;
  /** WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH applies to the run's pieces
   * (LayoutTextSeg.balancedRunSpacingPt). */
  readonly balancedRunSpacingPt: number | undefined;
  reduced: boolean;
  firstSeg: boolean;
  gluePending: boolean;
  /** The next emitted segment is a language unit shaped again as its own
   * piece whose first span continued the preceding text (a grapheme
   * extension, TextShapeSpan.breakBefore false): it keeps that protection,
   * as the span itself would. Consumed by that emission. */
  unitContinuesPrevious?: boolean;
  /** The run's display text around the emitted pieces, with a cursor. The
   * text service decides a script-scoped substitute's scope over this whole
   * contiguous context, not over one word (core fontSubstituteScriptScope). */
  readonly scopeContext: { readonly text: string; cursor: number };
}

/** `word`, the next text a w:rtl run emits, as the slices to emit apart
 * ({@link digitSlices}). In a sequence with language ranges the w:bidi of its
 * range decides for each digit. */
function bidiDigitSlices(emissionState: SegmentEmissionState, word: string): readonly DigitSlice[] {
  const ranges = emissionState.languageRanges;
  const start = emissionState.scopeContext.cursor;
  // The word is located by the run's cursor; text that is not the display
  // text at the cursor keeps the sequence run's class.
  const located = ranges && emissionState.scopeContext.text.startsWith(word, start);
  let numbers: RtlNumbers | undefined;
  return digitSlices(word, emissionState, located
    ? (offset) => rtlNumbers(ranges[languageRangeIndex(ranges, start + offset)]?.langBidi)
    : () => numbers ??= rtlNumbers(emissionState.sequenceRun.langBidi));
}

/**
 * Place one piece of the run's display text in its language range, then emit
 * it ({@link pushSegmentPiece}).
 *
 * In a sequence whose runs name different §17.3.2.20 languages
 * (text-sequence.ts SequenceLanguages) a piece inside one language range is
 * emitted through that range's run facts. A piece crossing ranges is still
 * one piece: a language seam is never a segment boundary. It is emitted in
 * the first range's run facts with the ranges on its shape request
 * (TextShapeRequest.languageRanges), so the text service shapes each stretch
 * in its own languages and returns separate spans only where the faces or
 * the applied Canvas language differ; spans that differ in the applied
 * language alone stay one segment (emitResolvedTextSegment). The line
 * breaker therefore sees the segments, break opportunities and emergency
 * splits of the same text without the seam, and widths differ only by what
 * the applied languages shape differently.
 */
function pushRangedSegmentPiece(
  emissionState: SegmentEmissionState,
  text: string,
  cs: boolean,
  fontFamily: string | null,
  authoritativeSpan: TextShapeSpan | undefined,
  compressCharacterWhitespace: boolean,
  mappedSymbolUnicode: boolean,
  substituteContext: TextShapeRequest['substituteContext'],
): void {
  const ranges = emissionState.languageRanges!;
  // Consume this piece's exact range of the display run (pushSegmentPiece).
  const scopeContext = emissionState.scopeContext;
  const context = substituteContext
    ?? Object.freeze({ text: scopeContext.text, offset: scopeContext.cursor });
  assertTextShapeRunContext({ text, substituteContext: context }, scopeContext.text);
  if (!substituteContext) scopeContext.cursor += text.length;
  const index = languageRangeIndex(ranges, context.offset);
  const pieceEnd = context.offset + text.length;
  const range = ranges[index]!;
  const outerRun = emissionState.r;
  const outerCrossing = emissionState.crossesLanguageRanges;
  emissionState.r = languageRangeRun(emissionState, index);
  emissionState.crossesLanguageRanges = range.end < pieceEnd;
  pushSegmentPiece(emissionState, text, cs, fontFamily, authoritativeSpan,
    compressCharacterWhitespace, mappedSymbolUnicode, context, true);
  emissionState.r = outerRun;
  emissionState.crossesLanguageRanges = outerCrossing;
}

/** The numbers of a w:rtl run take the ascii slot's font in the
 * complex-script size, bold and italic (WORD_RTL_DIGITS). */
function pushDigitSegmentPiece(
  emissionState: SegmentEmissionState,
  text: string,
  authoritativeSpan: TextShapeSpan | undefined,
  compressCharacterWhitespace: boolean,
  mappedSymbolUnicode: boolean,
  substituteContext: TextShapeRequest['substituteContext'],
): void {
  const { r, csFontFamily } = emissionState;
  const { family, run } = digitRun(r, emissionState.base.fontFamily);
  emissionState.r = run;
  emissionState.csFontFamily = family;
  pushSegmentPiece(emissionState, text, true, family, authoritativeSpan,
    compressCharacterWhitespace, mappedSymbolUnicode, substituteContext, true);
  emissionState.r = r;
  emissionState.csFontFamily = csFontFamily;
}

const digitRuns = new WeakMap<ParagraphTextBearingRun, { family: string | null; run: ParagraphTextBearingRun }>();

/** `r` with the ascii slot in place of the complex-script slot. */
function digitRun(r: ParagraphTextBearingRun, family: string | null): { family: string | null; run: ParagraphTextBearingRun } {
  let digits = digitRuns.get(r);
  if (!digits) {
    const slots = r.fontSlots;
    const run = Object.freeze({
      ...r,
      fontFamilyCs: family,
      ...(slots ? { fontSlots: {
        direct: { ...slots.direct, complexScript: slots.direct.ascii },
        theme: { ...slots.theme, complexScript: slots.theme.ascii },
        themePresent: { ...slots.themePresent, complexScript: slots.themePresent.ascii },
      } } : {}),
    }) as ParagraphTextBearingRun;
    digits = { family, run };
    digitRuns.set(r, digits);
    digitRuns.set(run, digits);
  }
  return digits;
}

/** The language run facts of range `index` of the run: the sequence run with
 * that range's whole language tuple. */
function languageRangeRun(emissionState: SegmentEmissionState, index: number): ParagraphTextBearingRun {
  const range = emissionState.languageRanges![index]!;
  return (emissionState.languageRangeRuns ??= [])[index] ??= Object.freeze({
    ...emissionState.sequenceRun,
    lang: range.lang, langEastAsia: range.langEastAsia, langBidi: range.langBidi,
    langScriptClass: range.langScriptClass,
    langEastAsiaAutomatic: range.langEastAsiaAutomatic, langBidiAutomatic: range.langBidiAutomatic,
  }) as ParagraphTextBearingRun;
}

/** The shape-request language fields of run facts `r` for a piece on the
 * complex-script slot (`cs`) or not: present only when authored, so runs
 * without a language keep their requests and cache keys. */
function runLanguageFields(
  r: Pick<ParagraphTextBearingRun, 'lang' | 'langEastAsia' | 'langBidi' | 'langScriptClass'
    | 'langEastAsiaAutomatic' | 'langBidiAutomatic' | 'fontHint'>,
  cs: boolean,
): TextShapeLanguageFields {
  return {
    eastAsiaLanguage: r.langEastAsia,
    ...(r.lang ? { language: r.lang } : {}),
    // Untagged pieces (no w:bidi and no automatic w:eastAsia, §17.3.2.20)
    // construct no Canvas-axes object.
    ...(r.langBidi || r.langEastAsiaAutomatic
      // A request forced onto the complex-script slot takes no East Asian
      // axis, unless w:hint="eastAsia" keeps that slot reachable (§17.3.2.26).
      ? canvasLanguageAxes(cs && r.fontHint !== 'eastAsia' ? { ...r, langEastAsiaAutomatic: false } : r) : {}),
    ...(r.langScriptClass !== undefined ? { scriptClassLanguage: r.langScriptClass } : {}),
  };
}

/** The run's language ranges as shape-request ranges
 * (TextShapeRequest.languageRanges) for a piece on the complex-script slot
 * (`cs`) or not: one array per run and slot kind, shared by every request. */
function shapeLanguageRanges(emissionState: SegmentEmissionState, cs: boolean): readonly TextShapeLanguageRange[] {
  const cache = emissionState.shapeLanguageRanges ??= [undefined, undefined];
  return cache[cs ? 1 : 0] ??= Object.freeze(emissionState.languageRanges!.map((range) => Object.freeze({
    end: range.end,
    ...runLanguageFields({ ...range, fontHint: emissionState.sequenceRun.fontHint }, cs),
  })));
}

/** The spans of a shaped piece that crosses language ranges, grouped into
 * the units it is emitted as: spans the same text without languages shapes
 * as one span are one unit. Those are consecutive spans which differ in the
 * applied Canvas language alone (one font slot, one scope decision, the same
 * faces). (A registered-slot join is always one span, text.ts.) Each entry
 * is the index past the unit's last span. (Pieces of text without languages
 * are emitted span by span and never come here.) */
function languageSpanUnits(spans: readonly TextShapeSpan[]): readonly number[] {
  const ends: number[] = [];
  for (let index = 0; index < spans.length; index += 1) {
    const previous = spans[index - 1];
    const span = spans[index]!;
    if (previous && previous.script === span.script
      && previous.substituteScope === span.substituteScope && span.breakBefore !== false
      && !previous.semanticSlotSpans && !span.semanticSlotSpans
      && canvasFontRouteFaces(previous.fontRoute).fingerprint === canvasFontRouteFaces(span.fontRoute).fingerprint) {
      ends[ends.length - 1] = index + 1;
    } else {
      ends.push(index + 1);
    }
  }
  return ends;
}

/** Emits a piece in the run facts `emissionState.r`. In a sequence with
 * language ranges, a piece not yet placed in its range (`rangeResolved`
 * false) is first placed by {@link pushRangedSegmentPiece}, which sets the
 * facts of the range holding it (the first range's, for a piece crossing
 * ranges) and comes back here; text without ranges is emitted directly. */
function pushSegmentPiece(
  emissionState: SegmentEmissionState,
  text: string,
  cs: boolean,
  fontFamily: string | null,
  authoritativeSpan?: TextShapeSpan,
  compressCharacterWhitespace = false,
  mappedSymbolUnicode = false,
  substituteContext?: TextShapeRequest['substituteContext'],
  rangeResolved = false,
): void {
  if (!rangeResolved && emissionState.languageRanges) {
    pushRangedSegmentPiece(emissionState, text, cs, fontFamily, authoritativeSpan,
      compressCharacterWhitespace, mappedSymbolUnicode, substituteContext);
    return;
  }
  if (cs && emissionState.number
    && digitRuns.get(emissionState.r)?.run !== emissionState.r) {
    pushDigitSegmentPiece(emissionState, text, authoritativeSpan,
      compressCharacterWhitespace, mappedSymbolUnicode, substituteContext);
    return;
  }
  const {
    base,
    environment,
    r,
    documentCharacterCompressionApplies,
    effectiveCharacterScale,
    effectiveKerningThreshold,
    fitTextRegionIndex,
    csFontSize,
    csFontFamily,
    highAnsiFontFamily,
    csBold,
    csItalic,
    eaFontFamily,
  } = emissionState;

  // Consume an exact range of the immutable full display run. A parent
  // advances once; child spans inherit its range. Never search ahead or drop
  // context when a transform fails to project: that could invent Arabic proof.
  const scopeContext = emissionState.scopeContext;
  const retainedContext = substituteContext
    ?? Object.freeze({ text: scopeContext.text, offset: scopeContext.cursor });
  assertTextShapeRunContext({ text, substituteContext: retainedContext }, scopeContext.text);
  if (!substituteContext) scopeContext.cursor += text.length;

  if (
    compatOf(environment).balanceSingleByteDoubleByteWidth &&
    !cs &&
    text.includes('\u3000') &&
    [...text].some((character) => character !== '\u3000')
  ) {
    // The registered width-balance projection treats U+3000 as a half-delta space while
    // other East-Asian glyphs receive the full delta. Split only at that
    // semantic boundary so Canvas can retain one uniform letterSpacing per
    // segment (measure == paint); the space itself has no contextual shape.
    let partOffset = 0;
    for (const part of text.split(/(\u3000+)/u).filter(Boolean)) {
      pushSegmentPiece(
        emissionState,
        part,
        cs,
        fontFamily,
        undefined,
        compressCharacterWhitespace,
        mappedSymbolUnicode,
        retainedContext
          ? { text: retainedContext.text, offset: retainedContext.offset + partOffset } : undefined,
      );
      partOffset += part.length;
    }
    return;
  }
  // ECMA-376 §17.15.1.18 / §17.18.7 — dispatch the exact
  // ST_CharacterSpacing value and split each eligible full-width character
  // so its selected face's tight ink bounds can define the removable
  // whitespace. Non-eligible text retains contextual shaping.
  if (
    !compressCharacterWhitespace &&
    documentCharacterCompressionApplies &&
    fitTextRegionIndex === undefined
  ) {
    const boundaries = [0, ...graphemeClusterOffsets(text), text.length];
    const graphemes = boundaries
      .slice(0, -1)
      .map((start, index) => text.slice(start, boundaries[index + 1]));
    if (
      graphemes.some((grapheme) =>
        characterSpacingControlCompresses(grapheme, environment.characterSpacingControl, environment.characterSpacingKeepsPunctuationCells === true),
      )
    ) {
      pushSegmentPiece(
        emissionState, text, cs, fontFamily, undefined, true, mappedSymbolUnicode, retainedContext,
      );
      return;
    }
  }
  const bold = cs ? csBold : base.bold;
  const italic = cs ? csItalic : base.italic;
  const weight = bold ? 700 : 400;
  const style = italic ? ('italic' as const) : ('normal' as const);
  const unpinnedTextShapeRequest =
    unpinnedPieceShapeRequest(emissionState, text, cs, weight, style, mappedSymbolUnicode, retainedContext);
  const shaped = authoritativeSpan
    ? { spans: [authoritativeSpan] }
    : environment.layoutServices?.text.shape(unpinnedTextShapeRequest);
  // A piece that is one unit (one span, or spans differing in the applied
  // language alone) has its route language decided here: every probe below,
  // and everything derived from the segment later, shapes through that
  // acquired route. (A piece of several units is emitted again unit by unit,
  // each with its own decision.)
  // (Text naming no language, all text without languages, takes the
  // request as built: inline field reads, no helper call.)
  const textShapeRequest = shaped && shaped.spans.length > 0
    && (unpinnedTextShapeRequest.language !== undefined || unpinnedTextShapeRequest.eastAsiaLanguage !== undefined || unpinnedTextShapeRequest.complexScriptLanguage !== undefined || unpinnedTextShapeRequest.scriptClassLanguage !== undefined || unpinnedTextShapeRequest.canvasEastAsiaLanguage !== undefined || unpinnedTextShapeRequest.languageRanges !== undefined)
    && (shaped.spans.length === 1
      || (emissionState.crossesLanguageRanges && languageSpanUnits(shaped.spans).length === 1))
    ? withPieceFace(withAcquiredRouteLanguage(unpinnedTextShapeRequest, shaped.spans)) : unpinnedTextShapeRequest;
  const punctuationCompressions =
    compressCharacterWhitespace && documentCharacterCompressionApplies
      ? (() => {
          const boundaries = [0, ...graphemeClusterOffsets(text), text.length];
          const compressions: Array<{ end: number; adjustmentPt: number }> = [];
          for (let index = 0; index < boundaries.length - 1; index += 1) {
            const start = boundaries[index]!;
            const end = boundaries[index + 1]!;
            const compressedGrapheme = text.slice(start, end);
            if (
              !characterSpacingControlCompresses(
                compressedGrapheme,
                environment.characterSpacingControl,
                environment.characterSpacingKeepsPunctuationCells === true,
              )
            )
              continue;
            const punctuationRequest = sliceTextShapeRequest(textShapeRequest, start, end);
            const measured = environment.layoutServices?.text.shape({
              ...punctuationRequest,
              measure: true,
              clusterGeometry: false,
            });
            // ECMA-376 §17.15.1.18 defines only compression eligibility. Where
            // punctuation is eligible at all (below mode 15, or a justified
            // mode-15 paragraph; WORD_MODE15_CHARACTER_SPACING_KEEPS_PUNCTUATION_CELLS)
            // the registered Word observation retains half of the selected route's
            // ideographic cell for punctuation; this is not assumed to be half
            // of a proportional punctuation glyph's own advance. Kana in
            // `compressPunctuationAndJapaneseKana` has no observed cell floor,
            // so only its measured trailing sidebearing is removed.
            const removableUnscaledPt =
              measured?.inkBounds && measured.horizontalInkBoundsAreTight === true
                ? (() => {
                    const trailingWhitespacePt = Math.max(
                      0,
                      Math.min(measured.advancePt, measured.advancePt - measured.inkBounds.xMaxPt),
                    );
                    if (!COMPRESSIBLE_TRAILING_FULL_WIDTH_PUNCTUATION.has(compressedGrapheme)) {
                      return trailingWhitespacePt;
                    }
                    const punctuationRoute = measured.spans[0]?.fontRoute.fingerprint;
                    // The cell is probed in the punctuation's own language
                    // state: in a piece crossing language ranges, the range
                    // holding the mark (its slice), not the piece's first.
                    // (Without ranges the slice's state is the piece's.)
                    const ideographicCell = environment.layoutServices?.text.shape({
                      ...independentTextShapeRequest(
                        textShapeRequest.languageRanges === undefined ? textShapeRequest : punctuationRequest,
                        '\u4e00',
                      ),
                      // U+3000 is semantically an ideographic space, but several
                      // proportional East Asian faces expose it to Canvas with
                      // the same narrow advance as their punctuation. The grid's
                      // full-width character cell is represented by an
                      // ideograph, not by that platform-specific space metric.
                      fontHint: 'eastAsia',
                      measure: true,
                      clusterGeometry: false,
                    });
                    const cellRoute = ideographicCell?.spans[0]?.fontRoute.fingerprint;
                    const cellAdvancePt = ideographicCell?.advancePt;
                    if (
                      !punctuationRoute ||
                      cellRoute !== punctuationRoute ||
                      cellAdvancePt === undefined ||
                      !Number.isFinite(cellAdvancePt) ||
                      cellAdvancePt <= 0
                    ) {
                      return 0;
                    }
                    const retainedExtentPt = wordJapanesePunctuationRetainedExtentPt({
                      punctuationAdvancePt: measured.advancePt,
                      punctuationInkEndPt: measured.inkBounds.xMaxPt,
                      ideographicCellAdvancePt: cellAdvancePt,
                    });
                    return Math.max(
                      0,
                      Math.min(trailingWhitespacePt, measured.advancePt - retainedExtentPt),
                    );
                  })()
                : 0;
            // §17.3.2.43 w:w scales the glyph and both of its sidebearings;
            // trim in the same post-scale coordinate space as segAdvanceWidth.
            const removablePt = removableUnscaledPt * (effectiveCharacterScale ?? 1);
            if (removablePt > 0) {
              compressions.push({ end, adjustmentPt: -removablePt });
            }
          }
          return compressions.length === 0
            ? undefined
            : Object.freeze(compressions.map((compression) => Object.freeze(compression)));
        })()
      : undefined;
  emitResolvedTextSegment(emissionState, {
    text,
    cs,
    fontFamily,
    authoritativeSpan,
    compressCharacterWhitespace,
    mappedSymbolUnicode,
    bold,
    italic,
    weight,
    style,
    textShapeRequest,
    shaped,
    punctuationCompressions,
  }); // glue applies only to a piece's FIRST segment
}

/** WORD_TATE_CHU_YOKO_LINE_CELL: a tate-chu-yoko run without East Asian
 * characters takes the horizontal single line of its face along the column,
 * in a line of any spacing rule. Undefined where the face's box is unknown or
 * the line boxes are not in Word's projection. */
function tateChuYokoLineCellOf(
  text: string,
  font: ResolvedFontMetric | undefined,
  environment: LineLayoutEnvironment,
): TateChuYokoLineCell | undefined {
  void WORD_TATE_CHU_YOKO_LINE_CELL;
  const projection = fontLineBoxProjection(environment.layoutServices?.text, environment.lineGridActive === true, true);
  if (projection !== 'word' || EAST_ASIAN_RE.test(text)) return undefined;
  const line = selectedFontLineMetric(font, true, projection).lineMetric;
  const { lineHeightRatio: heightEm, designAscentRatio: ascent, designDescentRatio: descent } = line ?? {};
  if (heightEm == null || ascent == null || descent == null) return undefined;
  return { heightEm, baselineBelowMiddleEm: (ascent - descent) / 2 };
}

/** ECMA-376 §20.1.10.83 eaVert/mongolianVert and the §17.18.93 `V` cell
 * directions keep East Asian glyphs upright in vertical lines, as a tbRl
 * section (§17.6.20) does: the same UAX #50 / OpenType `vert` glyph plan
 * (vertical forms of punctuation and brackets, corner placement) applies to
 * the glyphs of such a frame. Its line geometry stays the frame's own
 * (verticalFrameLines); only glyph routing joins the section path. */
export function verticalGlyphFlow(
  environment: Pick<LineLayoutEnvironment, 'verticalCJK' | 'verticalFrameLines'>,
): boolean {
  return environment.verticalCJK === true || environment.verticalFrameLines === 'upright';
}

/** The shape request of one piece of the run's display text in the
 * language state `emissionState.r`, before its route language is acquired
 * (withAcquiredRouteLanguage). */
function unpinnedPieceShapeRequest(
  emissionState: SegmentEmissionState,
  text: string,
  cs: boolean,
  weight: number,
  style: 'italic' | 'normal',
  mappedSymbolUnicode: boolean,
  retainedContext: TextShapeRequest['substituteContext'],
): TextShapeRequest {
  const {
    base, environment, r, effectiveKerningThreshold, csFontSize, csFontFamily,
    highAnsiFontFamily, eaFontFamily,
  } = emissionState;
  const fontSizePt = cs ? csFontSize : base.fontSize;
  // A successfully decoded Symbol/Wingdings code point is Unicode text,
  // not a request for the legacy font encoding. Clear every authored
  // slot so the text service resolves a Unicode-capable generic route;
  // otherwise its §17.3.2.26 slot resolver selects Symbol again and the
  // mapped character can still be drawn with the wrong cmap.
  const fonts = mappedSymbolUnicode
    ? { ascii: null, highAnsi: null, eastAsia: null, complexScript: null }
    : (r.fontSlots?.direct ?? {
        ascii: base.fontFamily,
        highAnsi: highAnsiFontFamily,
        eastAsia: eaFontFamily,
        complexScript: csFontFamily,
      });
  // A piece of a sequence without language ranges and without a
  // §17.3.2.20 language field beyond the regional w:eastAsia (all text of a
  // document without languages) builds its request as before languages: no
  // language-fields object, no spread. Vertical presentation forms join the
  // language proof (TextShapeRequest.verticalForms), so only a regional
  // w:eastAsia in vertical text adds that field.
  if (!emissionState.languageRanges && !r.lang && !r.langBidi
    && !r.langEastAsiaAutomatic && r.langScriptClass === undefined) {
    const request: { -readonly [K in keyof TextShapeRequest]: TextShapeRequest[K] } = {
      text,
      ...(retainedContext ? { substituteContext: retainedContext } : {}),
      fontSizePt,
      fonts,
      themeFonts: mappedSymbolUnicode ? undefined : r.fontSlots?.theme,
      themeFontPresence: mappedSymbolUnicode ? undefined : r.fontSlots?.themePresent,
      weight,
      style,
      complexScript: cs,
      fontHint: r.fontHint,
      eastAsiaLanguage: r.langEastAsia,
      kerning: wordKerningApplies(fontSizePt, effectiveKerningThreshold),
      measure: false,
    };
    if (r.langEastAsia !== undefined && verticalGlyphFlow(environment) && r.eastAsianVert !== true) {
      request.verticalForms = true;
    }
    return Object.freeze(request);
  }
  const verticalForms = verticalGlyphFlow(environment) && r.eastAsianVert !== true;
  return Object.freeze({
        text,
        ...(retainedContext ? { substituteContext: retainedContext } : {}),
        fontSizePt,
        fonts,
        themeFonts: mappedSymbolUnicode ? undefined : r.fontSlots?.theme,
        themeFontPresence: mappedSymbolUnicode ? undefined : r.fontSlots?.themePresent,
        weight,
        style,
        complexScript: cs,
        fontHint: r.fontHint,
        // §17.3.2.20 languages (w:eastAsia is also the regional font input).
        ...runLanguageFields(r, cs),
        // A piece crossing language ranges is shaped range by range. Hinted
        // text inside one range names the ranges for scoped classification
        // of its context alone (TextShapeRequest.scopeLanguageRanges), so
        // every piece of the sequence shares one scan of it.
        ...(emissionState.crossesLanguageRanges
          ? { languageRanges: shapeLanguageRanges(emissionState, cs) }
          : r.fontHint === 'eastAsia' && emissionState.languageRanges
            ? { scopeLanguageRanges: shapeLanguageRanges(emissionState, cs) } : {}),
        ...(verticalForms ? { verticalForms: true as const } : {}),
        kerning: wordKerningApplies(fontSizePt, effectiveKerningThreshold),
        measure: false,
      });
}

/** `request` resolving its faces for the whole piece (TextShapeRequest
 * faceText) where it retains the piece's route language: the decision holds
 * for one route, so a fragment of the piece must resolve that route rather
 * than one for its own text. A request without a retained language (all text
 * of a document without languages) is returned as is: its fragments resolve
 * and key exactly as they did before languages. */
function withPieceFace(request: TextShapeRequest): TextShapeRequest {
  return request.canvasLanguagePin === undefined || request.faceText !== undefined || request.text === ''
    ? request : Object.freeze({ ...request, faceText: request.text });
}

/** `request` retaining the route language acquired for its piece (`spans`,
 * the piece's shaped spans: one, or several that differ in the applied
 * language alone): TextShapeRequest.canvasLanguagePin. A request without a
 * §17.3.2.20 language for that slot, or one already retaining a decision, is
 * returned as is. A piece crossing language ranges always retains its
 * decisions, one per span, including a withheld one. */
function withAcquiredRouteLanguage(
  request: TextShapeRequest,
  spans: readonly Pick<TextShapeSpan, 'script' | 'fontRoute' | 'end' | 'substituteScope'>[],
): TextShapeRequest {
  const span = spans[0]!;
  // Text naming no language takes no slot-language or tag work. A piece
  // shaped wholly through a scoped substitute route carries no Canvas
  // language (language-parts.ts bounded policies), so it retains no decision
  // either: it is shaped, keyed and resolved exactly as without languages.
  if (request.canvasLanguagePin !== undefined || !textShapeRequestNamesLanguage(request)
    || (request.languageRanges === undefined && scriptSlotLanguage(request, span.script) === undefined)
    || spans.every((part) => part.substituteScope === true)) {
    return request;
  }
  const offset = request.substituteContext?.offset ?? 0;
  return Object.freeze({ ...request, canvasLanguagePin: Object.freeze({
    group: languageSlotGroup(span.script),
    // The route the decision was proved on, without its language.
    route: canvasFontRouteFaces(span.fontRoute).fingerprint,
    lang: span.fontRoute.lang ?? null,
    ...(spans.length > 1 ? { parts: Object.freeze(spans.map((part) => Object.freeze({
      end: offset + part.end, lang: part.fontRoute.lang ?? null,
    }))) } : {}),
  }) });
}

interface ResolvedSegmentFrame {
  readonly text: string;
  readonly cs: boolean;
  readonly fontFamily: string | null;
  readonly authoritativeSpan: TextShapeSpan | undefined;
  readonly compressCharacterWhitespace: boolean;
  readonly mappedSymbolUnicode: boolean;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly weight: number;
  readonly style: 'normal' | 'italic';
  readonly textShapeRequest: TextShapeRequest;
  readonly shaped: Readonly<{ spans: readonly TextShapeSpan[] }> | undefined;
  readonly punctuationCompressions: LayoutTextSeg['punctuationCompressions'];
}

function emitResolvedTextSegment(
  emissionState: SegmentEmissionState,
  frame: ResolvedSegmentFrame,
): void {
  const {
    base,
    environment,
    segs,
    selectedMetric,
    selectedAverageWidth,
    r,
    effectiveVertAlign,
    effectivePosition,
    effectiveCharacterSpacing,
    documentCharacterCompressionApplies,
    effectiveCharacterScale,
    effectiveKerningThreshold,
    effectiveSnapToGrid,
    ruby,
    rubyGroup,
    revision,
    fitTextFragmentEntryIndex,
    fitTextRegionIndex,
    csFontSize,
    csFontFamily,
    highAnsiFontFamily,
    eaFontFamily,
    arabicNumber,
    hyperlink,
    rtl,
    overflowPunctuationEastAsianRun,
    topLinePunctRun,
    balancedRunSpacingPt,
    joinPreviousRun,
  } = emissionState;
  const {
    text,
    cs,
    fontFamily,
    authoritativeSpan,
    compressCharacterWhitespace,
    mappedSymbolUnicode,
    bold,
    italic,
    weight,
    style,
    textShapeRequest: initialTextShapeRequest,
    shaped: initialShape,
    punctuationCompressions,
  } = frame;
  let textShapeRequest = initialTextShapeRequest;
  let shaped = initialShape;
  // One physical grapheme or single-seam Latin word piece retains semantic slots.
  // Both ordinary slots use the same allocation policy only in the explicit
  // absence of character grid, spacing/scaling and atomic/transformed units.
  // The text service separately proves exact registered face and cmap cover.
  // The units the piece is emitted as; spans of a piece crossing language
  // ranges that differ in the applied language alone are one unit, never a
  // slot seam.
  // (Text naming no language holds no language seam: no span scan.)
  const spanUnits = shaped && shaped.spans.length > 1 && emissionState.crossesLanguageRanges
    ? languageSpanUnits(shaped.spans) : undefined;
  const severalUnits = shaped !== undefined && shaped.spans.length > 1
    && (spanUnits === undefined || spanUnits.length > 1);
  const hasSlotSeam = !authoritativeSpan && severalUnits;
  const joinGrapheme = hasSlotSeam && registeredLatinMarkGraphemeCandidate(text);
  // The slot seams are counted over the units, which are the spans of the
  // same text without its language seams (a piece inside one range, like
  // all text without languages: the spans themselves).
  const joinLatin = hasSlotSeam
    && registeredLatinSingleSeamCandidate(spanUnits
      ? spanUnits.map((end, index) => ({ text: text.slice(shaped!.spans[spanUnits[index - 1] ?? 0]!.start,
        shaped!.spans[end - 1]!.end) }))
      : shaped!.spans)
    && textShapeRequest.kerning === true && registeredLatinSlotRunCandidate(text);
  const uniformAllocation = environment.characterGridActive === false && environment.verticalCJK !== true
    && environment.paragraphRtl === false
    && !rtl && !rubyGroup && fitTextRegionIndex === undefined
    && !base.smallCaps && !base.allCaps && !effectiveVertAlign
    && (effectiveCharacterSpacing == null || effectiveCharacterSpacing === 0)
    && (effectiveCharacterScale == null || effectiveCharacterScale === 1)
    && !mappedSymbolUnicode && !compressCharacterWhitespace
    && (r.fontHint == null || r.fontHint === 'default');
  if (!authoritativeSpan && shaped && severalUnits && (joinGrapheme || joinLatin)
    && uniformAllocation) {
    // `text` is one splitTextForLayout piece, including its pure trailing
    // U+0020 sequence. That separator is not a second WORD slot seam; the full
    // piece still shares the uniform allocation/face/cmap proof. This is never
    // a new run/line merge. Authored paint/atomic and differing policies split.
    const compoundRequest = Object.freeze({ ...textShapeRequest,
      ...(joinGrapheme ? { joinRegisteredGrapheme: true } : { joinRegisteredLatinSlots: true }),
    });
    const compound = environment.layoutServices?.text.shape(compoundRequest);
    // A join is one span in one language state, also where the piece
    // crosses language ranges (text.ts bounded policy).
    if (compound?.spans.length === 1 && compound.spans[0]?.semanticSlotSpans) {
      shaped = compound;
      textShapeRequest = compoundRequest.joinRegisteredLatinSlots === true
        ? Object.freeze({ ...compoundRequest, registeredLatinPieceText: text })
        : compoundRequest;
    }
  }
  // ASCII Latin base + marks followed only by U+0020, when the whole piece was
  // not adopted above (kerning off, or a peer covering the body but not the
  // separator). Prove the body alone through the existing joinRegisteredGrapheme
  // gate; the separator stays its own span. The initial push already consumed
  // this piece's scope range, so: the body is emitted directly (pushSegmentPiece
  // would rebuild its request and drop admission); the tail is pushed exactly
  // as the multi-span loop below would push it (context given, no cursor move).
  // Cross-word pair probes still require their own whole face/cmap proof.
  // Any decline falls through to that unchanged loop with the original shape.
  const markBody = !authoritativeSpan && uniformAllocation && !cs && shaped && severalUnits
    ? /^([A-Za-z]\p{M}+)( +)$/u.exec(text) : null;
  const tailSpan = markBody ? shaped!.spans[shaped!.spans.length - 1] : undefined;
  if (markBody && tailSpan && registeredLatinMarkGraphemeCandidate(markBody[1]!)
    && tailSpan.text === markBody[2] && tailSpan.start === markBody[1]!.length
    && tailSpan.end === text.length
    && (tailSpan.script === 'ascii' || tailSpan.script === 'highAnsi')) {
    const body = markBody[1]!;
    const bodyRequest: TextShapeRequest = Object.freeze({
      ...sliceTextShapeRequest(textShapeRequest, 0, body.length),
      joinRegisteredGrapheme: true,
      joinRegisteredLatinSlots: undefined,
    });
    const bodyShape = environment.layoutServices?.text.shape(bodyRequest);
    if (bodyShape?.spans.length === 1 && bodyShape.spans[0]?.semanticSlotSpans) {
      emitResolvedTextSegment(emissionState, {
        ...frame, text: body, textShapeRequest: bodyRequest, shaped: bodyShape,
      });
      pushSegmentPiece(
        emissionState, tailSpan.text, false,
        tailSpan.script === 'highAnsi' ? highAnsiFontFamily : base.fontFamily,
        tailSpan, false, mappedSymbolUnicode,
        sliceTextShapeRequest(textShapeRequest, tailSpan.start, tailSpan.end).substituteContext,
      );
      return;
    }
  }
  // (A compound adoption above replaced `shaped` by its one span.)
  const units = shaped && shaped.spans.length > 1 ? spanUnits : undefined;
  // A piece of one unit takes its first span's slot axis, as the one span
  // the same text without languages shapes into does.
  const resolvedAxisDiffers = units?.length === 1
    ? (shaped!.spans[0]!.script === 'complexScript') !== cs
    : shaped?.spans.some((span) => (span.script === 'complexScript') !== cs) ?? false;
  if (shaped
    && ((shaped.spans.length > 1 && (units === undefined || units.length > 1)) || resolvedAxisDiffers)) {
    for (let unitIndex = 0, spanIndex = 0; spanIndex < shaped.spans.length; unitIndex += 1) {
      const span = shaped.spans[spanIndex]!;
      const unitEnd = units?.[unitIndex] ?? spanIndex + 1;
      const last = shaped.spans[unitEnd - 1]!;
      spanIndex = unitEnd;
      const spanCs = span.script === 'complexScript';
      const spanFamily = spanCs
        ? csFontFamily
        : span.script === 'eastAsia'
          ? eaFontFamily
          : span.script === 'highAnsi'
            ? highAnsiFontFamily
            : base.fontFamily;
      const unitText = last === span ? span.text : text.slice(span.start, last.end);
      const compressedSpan =
        documentCharacterCompressionApplies &&
        compressCharacterWhitespace &&
        [...unitText].some((grapheme) =>
          characterSpacingControlCompresses(grapheme, environment.characterSpacingControl, environment.characterSpacingKeepsPunctuationCells === true),
        );
      // A unit of several spans (applied languages alone differ) is shaped
      // again as its own piece, which is then that one unit; it keeps its
      // first span's break protection.
      if (last !== span && span.breakBefore === false) emissionState.unitContinuesPrevious = true;
      pushSegmentPiece(
        emissionState, unitText, spanCs, spanFamily, last === span ? span : undefined,
        compressedSpan, mappedSymbolUnicode,
        sliceTextShapeRequest(textShapeRequest, span.start, last.end).substituteContext,
      );
      emissionState.unitContinuesPrevious = false;
    }
    return;
  }
  const resolvedSpan = shaped?.spans[0];
  const localFont = resolvedSpan ? selectedMetric(resolvedSpan.font, text) : undefined;
  const eaResolution = environment.layoutServices?.text.resolve({
    fonts: textShapeRequest.fonts,
    themeFonts: textShapeRequest.themeFonts,
    themeFontPresence: textShapeRequest.themeFontPresence,
    slot: 'eastAsia',
    weight,
    style,
  });
  // A DrawingML/WPS text-body floor is reserved by its independently
  // selected eastAsia slot, even when this run paints Latin glyphs through
  // ascii. Empty coverage here means "no glyph is borrowed from this face";
  // the selected resource contributes vertical geometry only. Ordinary
  // segments still require coverage of their actual text.
  const eaFloorProbe = (r as DocxTextRun & { textBoxLineFloor?: boolean }).textBoxLineFloor
    ? ''
    : text;
  const localEaFloor = eaResolution ? selectedMetric(eaResolution, eaFloorProbe) : undefined;
  // Once a service selected a face, do not re-admit metrics by the authored
  // family name after the selected-face lookup failed (e.g. a substitute).
  // §17.3.1.33 atLeast is max(normal single-line height, authored minimum).
  // The Word OpenType projection supplies that normal box by inference;
  // exact spacing instead suppresses it.
  const naturalMetricAllowed = environment.lineSpacing?.rule !== 'exact';
  const { resourceMetric: resourceFamilyLineMetric, lineMetric: familyLineMetric } = selectedFontLineMetric(
    localFont, naturalMetricAllowed,
    fontLineBoxProjection(environment.layoutServices?.text, environment.lineGridActive === true,
      environment.verticalCJK === true || environment.wordLineBoxes === true));
  // The cells of a table were not measured: there the run stands upright in a
  // tbRl section only, in a cell of one em.
  const tateChuYoko = r.eastAsianVert === true
    && (environment.verticalCellLines ? environment.verticalCJK === true : verticalGlyphFlow(environment));
  const tateChuYokoLineCell = tateChuYoko && !environment.verticalCellLines ? tateChuYokoLineCellOf(text, localFont, environment) : undefined;
  const { lineMetric: eaLineMetric } = selectedFontLineMetric(localEaFloor, naturalMetricAllowed,
    fontLineBoxProjection(environment.layoutServices?.text, environment.lineGridActive === true,
      environment.verticalCJK === true || environment.wordLineBoxes === true));
  const resolvedEaFloorFamily =
    eaResolution?.resolvedFamily ?? localEaFloor?.family ?? eaFontFamily;
  // WORD_USE_FE_LAYOUT_INHERITED_GRID_MINIMUM was observed for an active
  // document line grid. ECMA-376 §17.6.5 disables an omitted/default grid
  // type and excludes table-cell line pitch unless §17.15.3.1
  // adjustLineHeightInTable is enabled. An inherited eastAsia font axis
  // alone must not raise a Latin-only non-grid line's normal-line floor.
  const useFeEastAsianMetric =
    compatOf(environment).useFeLayout &&
    environment.lineGridActive &&
    (r.fontHint === 'eastAsia' || Boolean(resolvedEaFloorFamily?.trim()));
  const resolvedScript =
    resolvedSpan?.script ??
    authoritativeSpan?.script ??
    (cs ? 'complexScript' : EAST_ASIAN_RE.test(text) ? 'eastAsia' : 'ascii');
  // WORD_LATIN_INTERWORD_XAVG_FLOOR: the document gate (compatibility mode,
  // OpenType features) is resolved in the profile.
  const latinSpaceCompressionEligible =
    environment.characterSpacingControl === 'compressPunctuation' &&
    compatOf(environment).latinInterwordXavgFloor &&
    // The xAvg floor was measured for horizontal Latin words; upright
    // vertical runs and tate-chu-yoko use distinct advance allocation.
    !verticalGlyphFlow(environment) &&
    (resolvedScript === 'ascii' || resolvedScript === 'highAnsi');
  const latinSpaceAverageWidthRatio = latinSpaceCompressionEligible
    || (environment.justifiedSpaceMaximumNeedsFace === true && text.includes(' '))
    ? selectedAverageWidth(resolvedSpan?.font, text)
    : undefined;
  // WORD_COMPRESSED_SPACE_LINE_FIT: U+0020 on mixed East Asian / Latin lines.
  // The line breaker applies it only once its line holds East Asian text;
  // OpenType features and explicit kerning thresholds do not gate it.
  const mixedSpaceCompressionEligible =
    wordCompressedSpaceLineFitApplies(
      compatOf(environment),
      environment.characterSpacingControl,
    ) &&
    !compatOf(environment).lineWrapLikeWord6 &&
    environment.verticalCJK !== true &&
    documentCharacterCompressionApplies &&
    (resolvedScript === 'ascii' || resolvedScript === 'highAnsi') &&
    !emissionState.reduced &&
    effectiveVertAlign == null &&
    (effectiveCharacterSpacing == null || effectiveCharacterSpacing === 0) &&
    (effectiveCharacterScale == null || effectiveCharacterScale === 1);
  const mixedSpaceAverageWidthRatio = mixedSpaceCompressionEligible
    ? latinSpaceAverageWidthRatio ?? selectedAverageWidth(resolvedSpan?.font, text)
    : undefined;
  const widthBalanceGridDeltaFactor = compatOf(environment).balanceSingleByteDoubleByteWidth
    ? wordBalancedLinesAndCharsGridDeltaFactor(text, resolvedScript)
    : undefined;
  // (Read once and cleared: only the first emission of a reshaped unit.)
  const unitContinuesPrevious = emissionState.unitContinuesPrevious === true;
  if (unitContinuesPrevious) emissionState.unitContinuesPrevious = false;
  const trackChangesMarkup = trackChangeMarkup(base, environment);
  segs.push({
    text,
    script: resolvedScript,
    ...(r.spaceAdvancePt !== undefined ? { spaceAdvancePt: r.spaceAdvancePt } : {}),
    ...(r.listLabel !== undefined ? { listLabel: r.listLabel } : {}),
    ...(resolvedSpan?.semanticSlotSpans ? { semanticSlotSpans: resolvedSpan.semanticSlotSpans } : {}),
    ...(widthBalanceGridDeltaFactor !== undefined
      ? {
          // §17.15.3.3 defines the SBCS:DBCS width ratio as 1:2; the
          // registered Word matrix defines how that setting projects onto
          // linesAndChars charSpace. Production shaping has already split
          // the segment at §17.3.2.26 script-slot boundaries.
          widthBalanceGridDeltaFactor,
        }
      : {}),
    ...(useFeEastAsianMetric ? { metricEastAsian: true as const } : {}),
    ...(useFeEastAsianMetric && resolvedScript !== 'eastAsia' && !EAST_ASIAN_RE.test(text)
      && resolvedSpan !== undefined && resolvedSpan.font.authoredFarEast !== true
      && resourceFamilyLineMetric?.farEastCodePage !== true
      ? { ownFaceGridCells: true as const } : {}),
    bold,
    italic,
    underline: base.underline,
    // §17.3.2.40 underline style / colour — carried only on DocxTextRun (a
    // FieldRun draws single). Kept raw ST_Underline; the renderer normalizes
    // to DrawingML §20.1.10.82 at draw time.
    underlineStyle: r.underlineStyle,
    underlineColor: r.underlineColor,
    strikethrough: base.strikethrough,
    fontSize: cs ? csFontSize : base.fontSize,
    color: base.color,
    fontFamily: resolvedSpan?.font.resolvedFamily ?? localFont?.family ?? fontFamily,
    authoredFontFamily: resolvedSpan?.font.requestedFamily ?? fontFamily,
    fontSource: resolvedSpan?.font.source,
    fontResolution: resolvedSpan?.font,
    fontRoute: resolvedSpan?.fontRoute,
    resolvedLineHeightRatio: familyLineMetric?.lineHeightRatio,
    resolvedLatinGridCellAllocation: resourceFamilyLineMetric?.farEastCodePage !== undefined,
    ...(resourceFamilyLineMetric?.farEastCodePage === true
      ? { resolvedFarEastLineClass: true as const } : {}),
    ...(environment.verticalFrameLines ? { verticalFrameRun: environment.verticalFrameLines } : {}),
    ...(resourceFamilyLineMetric?.lineHeightRatio != null
      ? {
          resolvedResourceVerticalMetric: true as const,
          resolvedDesignAscentRatio: resourceFamilyLineMetric.designAscentRatio,
          resolvedDesignDescentRatio: resourceFamilyLineMetric.designDescentRatio,
        }
      : {}),
    resolvedEastAsianLineHeightRatio: familyLineMetric?.eastAsianLineHeightRatio,
    ...(latinSpaceAverageWidthRatio != null && latinSpaceAverageWidthRatio > 0
      ? {
          latinSpaceFloorRatio: wordLatinSpaceFloorRatio(
            latinSpaceAverageWidthRatio, compatOf(environment).balanceSingleByteDoubleByteWidth,
          ),
          ...(latinSpaceCompressionEligible ? { latinSpaceCompressionEligible: true as const } : {}),
        }
      : {}),
    ...(mixedSpaceAverageWidthRatio != null && mixedSpaceAverageWidthRatio > 0
      // With balanceSingleByteDoubleByteWidth the floor is a quarter em for every face.
      ? { mixedSpaceAverageWidthRatio: compatOf(environment).balanceSingleByteDoubleByteWidth
        ? Math.max(mixedSpaceAverageWidthRatio, 1 / 2) : mixedSpaceAverageWidthRatio }
      : {}),
    vertAlign: effectiveVertAlign,
    measuredWidth: 0,
    textLayoutService: environment.layoutServices?.text,
    // The piece's route language is decided once and retained on its request
    // (withAcquiredRouteLanguage): every fragment, fit, kashida and pair probe
    // derived from it shapes through the route the piece is painted through.
    textShapeRequest: resolvedSpan && (textShapeRequest.canvasLanguagePin !== undefined
      || (textShapeRequest.language !== undefined || textShapeRequest.eastAsiaLanguage !== undefined || textShapeRequest.complexScriptLanguage !== undefined || textShapeRequest.scriptClassLanguage !== undefined || textShapeRequest.canvasEastAsiaLanguage !== undefined || textShapeRequest.languageRanges !== undefined))
      ? withPieceFace(withAcquiredRouteLanguage(textShapeRequest, shaped!.spans)) : textShapeRequest,
    ...(resolvedSpan?.substituteScope !== undefined
      ? { substituteScope: resolvedSpan.substituteScope } : {}),
    breakBefore: unitContinuesPrevious ? false : resolvedSpan?.breakBefore ?? authoritativeSpan?.breakBefore ?? true,
    smallCaps: emissionState.reduced,
    joinPrev:
      (emissionState.firstSeg && (r.noBreakBefore === true || joinPreviousRun)) ||
      emissionState.gluePending ||
      authoritativeSpan?.breakBefore === false || unitContinuesPrevious
        ? true
        : undefined,
    hardJoinPrev:
      emissionState.firstSeg && (r.noBreakBefore === true || joinPreviousRun) ? true : undefined,
    doubleStrikethrough: base.doubleStrikethrough ?? false,
    ...(base.effects ? { effects: base.effects } : {}),
    highlight: base.highlight ?? null,
    // §17.3.2.12 w:em — carried on both DocxTextRun and FieldRun (a field's
    // resolved/fallback text stamps the mark the same as a plain run).
    emphasisMark: base.emphasisMark,
    background: base.background ?? null,
    colorAuto: r.colorAuto ?? false,
    border: r.border ?? null,
    ruby: emissionState.firstSeg && ruby ? ruby : undefined,
    ...(rubyGroup ? {
      rubyGroup,
      rubyPieceIndex: rubyGroup.pieces.length,
      // A cell's later pieces never leave its first.
      ...(rubyGroup.pieces.length > 0 ? { joinPrev: true as const, hardJoinPrev: true as const } : {}),
    } : {}),
    revision,
    ...(trackChangesMarkup ? { trackChangesMarkup } : {}),
    rtl,
    digitsAsAN: arabicNumber ? true : undefined,
    // §17.3.2.26 declared eastAsia axis — used by text-box line floors and
    // the compatibility-owned useFELayout body metric path.
    eaFloorFamily: resolvedEaFloorFamily,
    eaFloorRoute: eaResolution?.route,
    resolvedEaFloorLineHeightRatio: eaLineMetric?.lineHeightRatio,
    resolvedEaFloorEastAsianLineHeightRatio: eaLineMetric?.eastAsianLineHeightRatio,
    textBoxLineFloor: (r as DocxTextRun & { textBoxLineFloor?: boolean }).textBoxLineFloor,
    textBoxVertical: (r as DocxTextRun & { textBoxVertical?: boolean }).textBoxVertical,
    // IX1 — resolved hyperlink target of the originating run, for the
    // text-layer clickable overlay and URL-aware line-break opportunities.
    // It does not change glyph measurement or drawing.
    hyperlink,
    snapToCharacterGrid: effectiveSnapToGrid !== false,
    // WD4 — run character metrics (§17.3.2.35 spacing / §17.3.2.43 w /
    // §17.3.2.24 position / §17.3.2.19 kern). Uniform across the run, so
    // every emitted segment carries the same values; the measure and paint
    // passes apply them identically (measure==paint).
    // WORD_RUBY_ALIGN_PLACEMENT: a horizontal line narrows every letter of a
    // base under a rightVertical guide by one amount, taken of the size of
    // the run that holds the ruby; it replaces the base's own spacing.
    charSpacing: rubyGroup?.rightVerticalColumn === true
      ? -WORD_RUBY_RIGHT_VERTICAL_BASE_NARROWING_EM * (rubyGroup.ruby.runFontSizePt ?? base.fontSize)
      : effectiveCharacterSpacing,
    punctuationCompressions,
    eastAsiaLanguage: r.langEastAsia,
    // WORD_TOP_LINE_PUNCTUATION_COMPRESSION (topLinePunctRun above).
    ...(topLinePunctRun ? { topLinePunct: true as const } : {}),
    ...(balancedRunSpacingPt !== undefined && !cs && !mappedSymbolUnicode ? { balancedRunSpacingPt } : {}),
    overflowPunctuationEastAsianRun,
    overflowPunctuationBidiLanguage: r.langBidi,
    charScale: effectiveCharacterScale,
    fitTextVal: fitTextRegionIndex === undefined ? undefined : r.fitTextVal,
    fitTextId: fitTextRegionIndex === undefined ? undefined : r.fitTextId,
    fitTextRegionIndex,
    fitTextRunIndex: fitTextRegionIndex === undefined ? undefined : fitTextFragmentEntryIndex,
    position: effectivePosition,
    positionExtendsLineBox: environment.positionExtendsLineBox !== false,
    kerning: effectiveKerningThreshold,
    // ECMA-376 §17.3.2.10 eastAsianLayout — 縦中横 is meaningful ONLY where
    // East Asian glyphs stand upright in vertical lines (a tbRl page, an
    // eaVert text box), so fold the vertical gate in HERE at build time
    // (buildSegments receives it through LineLayoutEnvironment). Measure/paint then read a single
    // pre-gated flag. `vertCompress` rides only when `vert` is set (spec: it
    // is ignored otherwise).
    tateChuYoko: tateChuYoko ? true : undefined,
    tateChuYokoCompress: tateChuYoko && r.eastAsianVertCompress === true ? true : undefined,
    ...(tateChuYokoLineCell ? { tateChuYokoLineCell } : {}),
    // #1014 — an upright-vertical (tbRl) per-glyph segment (NOT a 縦中横 cell,
    // which is one drawTateChuYokoRun cell). Marks the segment for the vo=Tr
    // rotate-fallback ink-extent advance correction in the measure passes.
    // An upright vertical frame (eaVert/mongolianVert text box, tbRlV cell)
    // sets its East Asian glyphs as a tbRl section does (verticalGlyphFlow).
    verticalRun: verticalGlyphFlow(environment) && r.eastAsianVert !== true ? true : undefined,
  });
  // A piece crossing language ranges keeps them: its eastAsiaLanguage and
  // overflowPunctuationBidiLanguage above are then read per character
  // (segmentPunctuationRange). (Assigned here so that the segment literal of
  // text without ranges is as before languages.)
  if (emissionState.crossesLanguageRanges && textShapeRequest.substituteContext) {
    (segs[segs.length - 1] as LayoutTextSeg).languageRanges = emissionState.languageRanges;
  }
  if (rubyGroup) (rubyGroup.pieces as LayoutTextSeg[]).push(segs.at(-1) as LayoutTextSeg);
  emissionState.firstSeg = false;
  emissionState.gluePending = false;
}

/** The single line of the face `font` selected for a guide's `text`, as a base
 * run in that face resolves it; undefined when no line data is admitted for
 * the face. */
function guideFaceLine(
  environment: LineLayoutEnvironment,
  selectedMetric: SegmentBuildContext['selectedMetric'],
  font: FontResolution,
  text: string,
): Readonly<{ boxPerEm?: number; farEast: boolean }> | undefined {
  // The line's own spacing rule does not size the guide's line.
  const { resourceMetric, lineMetric } = selectedFontLineMetric(selectedMetric(font, text), true,
    fontLineBoxProjection(environment.layoutServices?.text, environment.lineGridActive === true,
      environment.verticalCJK === true || environment.wordLineBoxes === true));
  const farEast = resourceMetric?.farEastCodePage === true;
  if (!farEast && lineMetric?.lineHeightRatio == null) return undefined;
  return lineMetric?.designAscentRatio != null && lineMetric.designDescentRatio != null
    ? { boxPerEm: lineMetric.designAscentRatio + lineMetric.designDescentRatio, farEast }
    : { farEast };
}

/** ECMA-376 §20.4.2.6: an inline object's line box is its extent widened by
 * `wp:effectExtent` on every edge (Word #2063 controls: pictures and shapes;
 * the advance gains left + right, the line gains top + bottom). The edges are
 * physical: a picture or chart that a vertical section keeps upright maps
 * them onto the logical line axes (shapes and placeholders turn with the line) (clockwise: logical left/top/right/bottom = physical
 * top/right/bottom/left; counter-clockwise: bottom/left/top/right). Signed
 * values (ST_Coordinate) apply as authored; the box never goes below zero.
 *
 * `turnedFootprint` (WORD_INLINE_DRAWING_TURNED_FOOTPRINT) lays the object
 * out in its quarter-turned base box, height x width, before the
 * effect edges apply. The object still paints at its authored size, centred
 * in that footprint so its rotation about the centre fills it; the returned
 * `effectExtent` is therefore the object's inset in the box, not the authored
 * edges alone. */
function inlineEffectExtentBox(
  extent: readonly number[] | undefined,
  widthPt: number,
  heightPt: number,
  orientation?: import('../layout/types.js').UprightResourceOrientation,
  turnedFootprint = false,
): {
  widthPt: number;
  heightPt: number;
  effectExtent?: readonly [number, number, number, number];
  objectSizePt?: readonly [number, number];
} {
  // A counter-turned (upright) object in a vertical page frame keeps its
  // §20.4.2.7 wp:extent on the physical page: its physical height runs along
  // the line and its physical width across it, so the logical box swaps the
  // two (`word-vertical-inline-picture-upright-extent`).
  if (orientation !== undefined) [widthPt, heightPt] = [heightPt, widthPt];
  const authored = extent && extent.length === 4 && extent.some((edge) => Number.isFinite(edge) && edge !== 0);
  if (!authored && !turnedFootprint) return { widthPt, heightPt };
  const [l, t, r, b] = authored
    ? extent.map((edge) => (Number.isFinite(edge) ? edge : 0)) as [number, number, number, number]
    : [0, 0, 0, 0];
  const logical: [number, number, number, number] = orientation === 'upright-physical'
    ? [t, r, b, l]
    : orientation === 'upright-physical-counter-clockwise'
      ? [b, l, t, r]
      : [l, t, r, b];
  // A quarter turn keeps the centre, so the centring is the same in the
  // physical and the logical frame.
  const insetX = turnedFootprint ? (heightPt - widthPt) / 2 : 0;
  const insetY = turnedFootprint ? (widthPt - heightPt) / 2 : 0;
  const [left, top, right, bottom] = logical;
  return {
    widthPt: Math.max(0, widthPt + left + right + 2 * insetX),
    heightPt: Math.max(0, heightPt + top + bottom + 2 * insetY),
    effectExtent: [left + insetX, top + insetY, right + insetX, bottom + insetY],
    objectSizePt: [widthPt, heightPt],
  };
}

/** Own clockwise a:xfrm rotation (degrees) of a DrawingML inline picture. A
 * VML picture (v:imagedata, no DrawingML origin) reports none: the
 * WORD_INLINE_DRAWING_TURNED_FOOTPRINT and WORD_INLINE_ROTATED_PICTURE_LINE_CLIP
 * controls are DrawingML only. */
function drawingMlInlinePictureTurn(
  run: Partial<Pick<import('../layout/text.js').ParagraphImageRun, 'inlineObjectOrigin' | 'rotation'>>,
): number | undefined {
  return run.inlineObjectOrigin === 'drawingml' ? run.rotation : undefined;
}

/** Own clockwise rotation (degrees) of an inline DrawingML shape or group:
 * a group's grpSpPr xfrm, else a DrawingML shape's xfrm. A VML inline shape
 * reports none (WORD_INLINE_DRAWING_TURNED_FOOTPRINT is unmeasured there). */
function inlineShapeTurn(
  run: Partial<Pick<import('../layout/text.js').ParagraphShapeRun, 'inlineGroupRotation' | 'inlineObjectOrigin' | 'rotation'>>,
): number | undefined {
  return run.inlineGroupRotation ?? (run.inlineObjectOrigin === 'drawingml' ? run.rotation : undefined);
}

/** LIBREOFFICE_FONT_LINE_BOX sides of a tab's own face (its run's ascii
 * slot), so a line holding only tabs keeps that face's box. Empty when no
 * geometry of the face is admitted: the tab then keeps the synthetic box. */
function tabFaceLineBox(
  run: DocxTextRun,
  environment: LineLayoutEnvironment,
  selectedMetric: SegmentBuildContext['selectedMetric'],
): Partial<Pick<import('./model.js').LayoutTabSeg, 'textOwnedLineBox' | 'lineBoxAscentRatio' | 'lineBoxDescentRatio'>> {
  const service = environment.layoutServices?.text;
  const weight = run.bold ? 700 : 400;
  const style = run.italic ? 'italic' as const : 'normal' as const;
  const selected = service?.resolve({
    text: 'x',
    fonts: { ascii: run.fontFamily, highAnsi: run.fontFamily, eastAsia: run.fontFamilyEastAsia, complexScript: run.fontFamily },
    slot: 'ascii', weight, style,
  });
  if (!selected) return {};
  const { lineMetric } = selectedFontLineMetric(selectedMetric(selected, 'x'), true,
    fontLineBoxProjection(service, false));
  return lineMetric?.designAscentRatio != null && lineMetric.designDescentRatio != null
    ? { textOwnedLineBox: true, lineBoxAscentRatio: lineMetric.designAscentRatio, lineBoxDescentRatio: lineMetric.designDescentRatio }
    : {};
}

/** The number a note reference shows; '' for a custom mark. */
function noteReferenceLabel(
  run: Pick<ParagraphTextBearingRun, 'text'>, noteRef: NonNullable<ParagraphTextBearingRun['noteRef']>,
  environment: LineLayoutEnvironment,
): string {
  const noteText = noteRef.id
    ? environment.noteNumbers?.get(`${noteRef.kind}:${noteRef.id}`)
    : environment.noteReferenceNumber;
  // CT_FtnEdnRef/@customMarkFollows suppresses the automatic glyph, not
  // the note relationship. Keep an immutable zero-width host so a note
  // remains attached to the physical line/page of this reference.
  // A negative number is the acquisition map's custom-note sentinel
  // (CUSTOM_NOTE_MARK); the note's own automatic *Ref placeholder is
  // suppressed by the same contract.
  if (noteRef.customMarkFollows === true || (noteText !== undefined && noteText < 0)) return '';
  return noteText != null
    ? formatNoteNumber(noteText, noteNumberingOf(environment.noteNumbering, noteRef.kind, noteRef.id))
    : run.text || '';
}

/** LIBREOFFICE_PARAGRAPH_BIDI: the complex-script slots of each run (of a
 * sequence, under its first run), resolved over the text between two line
 * breaks. Undefined where nothing takes one: the paragraph runs from left to
 * right and holds no right-to-left character. */
function paragraphComplexSlots(
  runs: readonly ParagraphLayoutRun[],
  sequences: ReturnType<typeof acquireTextSequences>,
  environment: LineLayoutEnvironment,
): ReadonlyMap<number, ComplexSlots> | undefined {
  const baseRtl = environment.paragraphRtl === true;
  if (!baseRtl && !runs.some((run) => run.type === 'text' && hasStrongRtl(run.text))) return undefined;
  const found = new Map<number, ComplexSlots>();
  let parts: BidiPart[] = [];
  let members: [runIndex: number, start: number][] = [];
  let length = 0;
  const resolve = (): void => {
    const bidi = paragraphBidiText(parts, baseRtl);
    for (const [runIndex, start] of members) found.set(runIndex, { bidi, start });
    parts = [];
    members = [];
    length = 0;
  };
  const add = (text: string, field?: BidiPart['field']): void => {
    parts.push({ text, field });
    length += text.length;
  };
  let label = false;
  let sequenceEnd = -1;
  for (const [runIndex, sourceRun] of runs.entries()) {
    if (runIndex <= sequenceEnd) continue;
    const sequence = sequences.get(runIndex);
    const run = sequence?.run ?? sourceRun;
    if (sequence) sequenceEnd = sequence.sources.at(-1)!.runIndex;
    if (revisionIsOmitted((run as { revision?: { kind?: string } }).revision?.kind, environment.showTrackedChanges)) continue;
    if (run.type === 'break') {
      resolve();
      continue;
    }
    // (A list label is no text of the paragraph: it is ordered by itself.)
    const isLabel = (run as { listLabel?: string }).listLabel !== undefined;
    if (label && !isLabel) resolve();
    label = isLabel;
    members.push([runIndex, length]);
    for (const source of sequence?.sources ?? [undefined]) {
      // (An optional hyphen shows nothing inside a sequence.)
      if (source && source.end === source.start) continue;
      const part = source === undefined ? run : runs[source.runIndex]!;
      if (part.type === 'field') {
        add(transformedRunText(resolveFieldText(part as FieldRun, environment), part, environment), 'number');
      } else if (part.type !== 'text') {
        add('\ufffc');
      } else if (part.noteRef) {
        add(transformedRunText(noteReferenceLabel(part, part.noteRef, environment), part, environment), 'number');
      } else {
        const bearing = part as ParagraphTextBearingRun;
        add(transformedRunText(bearing.optionalHyphen ? '-' : part.text, part, environment),
          bearing.fieldValue ? 'text' : undefined);
      }
    }
  }
  resolve();
  return found;
}

function appendRunsToSegments(
  runs: readonly ParagraphLayoutRun[],
  environment: LineLayoutEnvironment,
  segs: LayoutSeg[],
  segmentBuildContext: SegmentBuildContext,
  selectedMetric: SegmentBuildContext['selectedMetric'],
): void {
  // A reserved-separator paragraph holds only text-free metric
  // participants; coalescing them would drop a participant's own properties.
  const sequences = runs.some((run) => run.type === 'text'
    && (run as ParagraphTextBearingRun).noteSeparatorCharacter !== undefined)
    ? new Map<number, never>()
    : acquireTextSequences(runs, environment, (text, run) => transformedRunText(text, run, environment));
  const complexSlots = environment.layoutServices?.text.libreOfficeLineBoxes === true
    ? paragraphComplexSlots(runs, sequences, environment) : undefined;
  let sequenceEnd = -1;
  let joinNextVisibleText = false;
  // The last strong letter of the stretch of w:rtl text so far (digitSlices).
  // Tabs, objects, w:sym and text without w:rtl end the stretch.
  let lastLetter: SegmentBuildContext['lastLetter'];
  const nearbyRun = nearbyTextRunLookup(runs);
  const nearbyFontSize = (index: number): number => nearbyRun(index)?.fontSize ?? 10; // pt fallback
  // WORD_TAB_ONLY_LINE_MARK_HEIGHT, WORD_TRAILING_BREAK_LINE_HEIGHT: a ruby
  // paragraph keeps its uniform allocation, and LibreOffice its own boxes.
  const lineOfRunCharacter = environment.paragraphHasRuby !== true;
  const libreOfficeBoxes = environment.layoutServices?.text.libreOfficeLineBoxes === true
    && environment.wordLineBoxes !== true;
  const characterOf = (run: ParagraphTextBearingRun, runIndex: number) => (): LayoutTextSeg => {
    const probe: LayoutSeg[] = [];
    appendTextPiece({ ...segmentBuildContext, segs: probe, complexSlots: undefined }, 'x', run, run.vertAlign, runIndex,
      ownRunContext('x', run, environment));
    return probe[0] as LayoutTextSeg;
  };
  for (const [runIndex, sourceRun] of runs.entries()) {
    if (runIndex <= sequenceEnd) continue;
    segmentBuildContext.complexSlots = complexSlots?.get(runIndex);
    const sequence = sequences.get(runIndex);
    const run = sequence?.run ?? sourceRun;
    if (sequence) sequenceEnd = sequence.sources.at(-1)!.runIndex;
    // ECMA-376 §17.13.5 final view (the default): deleted (`w:del`,
    // §17.13.5.14) and moved-away (`w:moveFrom`, §17.13.5.22) content is not
    // part of the document's final state, so no segment is produced and line
    // breaking/pagination see the accepted document state. The markup view
    // (`showTrackedChanges`) keeps every revision run visible so it can be
    // decorated. Insertions/moveTo render in both views, and revision metadata
    // remains available through the parsed model for consumer-owned review UI.
    const runRevisionKind = (run as { revision?: { kind?: string } }).revision?.kind;
    if (revisionIsOmitted(runRevisionKind, environment.showTrackedChanges)) {
      continue;
    }
    const joinFromPreviousNoBreakHyphen = joinNextVisibleText;
    joinNextVisibleText =
      run.type === 'text' && (run as ParagraphTextBearingRun).noBreakAfter === true;
    const emittedStart = segs.length;
    const stretchLetter = run.type === 'text' && run.rtl === true ? lastLetter : undefined;
    lastLetter = undefined;
    if (run.type === 'text') {
      const t = run as unknown as DocxTextRun & { type: 'text' };
      if ((run as ParagraphTextBearingRun).optionalHyphen === true) {
        // §17.3.3.29: acquire the conditional hyphen through the ordinary
        // font/shape/paint route, retaining its own run rather than borrowing
        // either neighbor. Its empty source marker contributes no geometry
        // unless the breaker chooses this authored boundary.
        appendTextPiece(segmentBuildContext, '-', t, t.vertAlign ?? null, runIndex,
          ownRunContext('-', t, environment));
        for (let index = emittedStart; index < segs.length; index += 1) {
          const glyph = segs[index];
          if (!('text' in glyph)) throw new Error('An optional hyphen lost its text authority');
          // The glyph's '-' acquisition belongs to the frozen conditional
          // glyph only. The empty source marker keeps an empty request of
          // the same run (as the metric probes below do), so any joined-unit
          // measurement of the unselected marker acquires zero advance
          // instead of a request that contradicts its retained text (#2193).
          segs[index] = { ...glyph, text: '', metricOnly: true,
            optionalHyphen: Object.freeze({ ...glyph }), measuredWidth: 0,
            sourceRunIndex: runIndex,
            ...(glyph.textShapeRequest ? {
              nativeLevelUnit: undefined,
              nativeVisiblePrefix: undefined,
              textShapeRequest: Object.freeze(independentTextShapeRequest(glyph.textShapeRequest, '')),
            } : {}) };
        }
        continue;
      }
      if ((run as ParagraphTextBearingRun).noteSeparatorCharacter !== undefined
        || (run as Readonly<{ __noteSeparatorMarker?: boolean }>).__noteSeparatorMarker === true) {
        // Reserved separator character: the U+0003/U+0004 rule
        // control or its story's content paragraph mark, or the marker run of
        // a listed DOCX separator story (selected-note-separators.ts), whose
        // inline object carries the rule. None has a glyph
        // here; the rule ink is retained separately. As for a suppressed note
        // mark, a bounded Latin probe resolves the run's own four font slots
        // and selected face through the ordinary text service, and only its
        // vertical metrics remain (zero advance, no ink). Control/mark code
        // points are not East Asian, so an East Asian slot alone is not used.
        // The run context is the transformed display probe (caps/small caps
        // or symbol mapping), exactly as for any other text piece.
        const probeContext = ownRunContext('x', t, environment);
        const probe = probeContext.text;
        appendTextPiece(segmentBuildContext, 'x', t, t.vertAlign ?? null, runIndex, probeContext);
        for (let index = emittedStart; index < segs.length; index += 1) {
          const segment = segs[index];
          if (!('text' in segment)) throw new Error('A separator metric probe lost its text authority');
          segment.text = '';
          segment.metricOnly = true;
          // Keep the probe for vertical metrics only (pass-operations,
          // paragraph sourceMetrics); display and width stay empty.
          segment.metricProbeText = probe;
          segment.sourceRunIndex = runIndex;
          if (segment.textShapeRequest) {
            segment.nativeLevelUnit = undefined;
            segment.nativeVisiblePrefix = undefined;
            segment.textShapeRequest = Object.freeze(independentTextShapeRequest(segment.textShapeRequest, ''));
          }
        }
        continue;
      }
      // ECMA-376 §17.11: substitute a footnote/endnote reference marker's glyph
      // with the note's resolved sequential number. The body `*Reference` run
      // (§17.11.14 footnoteReference / §17.11.7 endnoteReference) carries the
      // id; the in-note `*Ref` placeholder (§17.11.13 footnoteRef / §17.11.6
      // endnoteRef) carries an empty id, so we fall back to the note number
      // currently being drawn. Numbering and formatting are independent: the
      // mark takes its run's effective §17.3.2.42 w:vertAlign (direct §17.3.2.28
      // rPr or style), and no superscript is synthesized when it is absent.
      if (t.noteRef) {
        const label = noteReferenceLabel(t, t.noteRef, environment);
        // A suppressed label (§17.18.59 numFmt none) keeps the same
        // zero-width host as a custom mark, so the note stays attached.
        if (label.length === 0) {
          // As for an empty/anchor-only mark, a bounded Latin probe resolves
          // the four font slots and selected-face metrics through the ordinary
          // text service. Discard its ink/text, never its font authority.
          const probeContext = ownRunContext('x', t, environment);
          appendTextPiece(segmentBuildContext, 'x', t, t.vertAlign ?? null, runIndex, probeContext);
          for (let index = emittedStart; index < segs.length; index += 1) {
            const segment = segs[index];
            if (!('text' in segment)) throw new Error('A note metric probe lost its text authority');
            segment.text = '';
            segment.metricOnly = true;
            // A native route (installed authored face or fallback) has no
            // selected resource, so the host's vertical box comes from its
            // painting face. Every registered face (embedded, local,
            // substitute, CSS, font source) keeps its established metric-only
            // behaviour.
            if (segment.fontSource === 'native') {
              segment.metricProbeText = probeContext.text;
            }
            segment.sourceRunIndex = runIndex;
            if (segment.textShapeRequest) {
              segment.nativeLevelUnit = undefined;
              segment.nativeVisiblePrefix = undefined;
              segment.textShapeRequest = Object.freeze(independentTextShapeRequest(segment.textShapeRequest, ''));
            }
          }
          continue;
        }
        appendTextPiece(
          segmentBuildContext,
          label,
          t,
          t.vertAlign ?? null,
          runIndex,
          ownRunContext(label, t, environment),
          0,
          joinFromPreviousNoBreakHyphen,
        );
        for (let index = emittedStart; index < segs.length; index += 1) {
          segs[index].sourceRunIndex = runIndex;
          const segment = segs[index];
          if ('text' in segment) segment.noteMark = true;
        }
        continue;
      }
      // Split on tab chars so tab alignment can be resolved during layout.
      const parts = t.text.split('\t');
      const tabListLabel = (t as { listLabel?: LayoutTextSeg['listLabel'] }).listLabel;
      const fullDisplayText = transformedRunText(t.text, t, environment);
      let displayOffset = 0;
      for (let i = 0; i < parts.length; i++) {
        if (parts[i].length > 0) {
          appendTextPiece(
            stretchLetter && i === 0 ? { ...segmentBuildContext, lastLetter: stretchLetter } : segmentBuildContext,
            parts[i],
            t,
            t.vertAlign,
            runIndex,
            { text: fullDisplayText, offset: displayOffset },
            i,
            i === 0 && joinFromPreviousNoBreakHyphen,
          );
        }
        displayOffset += transformedRunText(parts[i], t, environment).length + 1;
        if (i < parts.length - 1) {
          segs.push({
            isTab: true,
            fontSize: t.fontSize,
            ...(t.position ? { position: t.position } : {}),
            measuredWidth: 0,
            // LIBREOFFICE_FONT_LINE_BOX: a tab portion takes its own face's
            // box, not the synthetic em box.
            ...(environment.layoutServices?.text.libreOfficeLineBoxes === true && environment.lineGridActive !== true
              && environment.verticalCJK !== true && environment.wordLineBoxes !== true
              ? tabFaceLineBox(t, environment, selectedMetric)
              : lineOfRunCharacter ? { runCharacter: characterOf(run as ParagraphTextBearingRun, runIndex) } : {}),
            bold: t.bold,
            italic: t.italic,
            sourceRunIndex: runIndex,
            ...(sequence ? { sourceTextOffset: displayOffset - 1 } : {}),
            ...(tabListLabel !== undefined ? { listLabel: tabListLabel } : {}),
            // WORD_TAB_DISPLACED_READING_FRAME
            ...(compatOf(environment).tabDisplacedReadingFrame
              ? { displacedFloatTabFrame: true } : {}),
            ...(environment.layoutServices?.text.libreOfficeLineBoxes === true ? { libreOffice: true as const } : {}),
          });
        }
      }
      if (t.rtl === true) {
        if ((run as ParagraphTextBearingRun).symbolCharacter === true) {
          for (const segment of segs.slice(emittedStart)) (segment as LayoutTextSeg).runIsolate = 'ltr';
        } else {
          lastLetter = lastStrongLetter(parts.at(-1)!) ?? (parts.length === 1 ? stretchLetter : undefined);
        }
      }
    } else if (run.type === 'image') {
      segs.push({ ...imageSegment(run, environment), ...listLabelOf(run) });
    } else if (run.type === 'chart') {
      segs.push(chartSegment(run, environment));
    } else if (run.type === 'shape' && run.inline === true) {
      // `wp:inline` hosts arbitrary DrawingML, including WPS shapes (§20.4.2.8).
      // Reserve its extent in the same line-breaking path as an inline picture;
      // paragraph acquisition replaces the sentinel with a retained drawing
      // placement at the resolved pen position.
      segs.push({
        imagePath: '',
        mimeType: '',
        anchor: false,
        anchorXPt: 0,
        anchorYPt: 0,
        anchorXFromMargin: false,
        anchorYFromPara: false,
        inlineShape: true,
        inlinePicture: true,
        ...((run as Partial<import('../layout/text.js').ParagraphShapeRun>).inlinePositionPt
          ? { positionPt: (run as Partial<import('../layout/text.js').ParagraphShapeRun>).inlinePositionPt } : {}),
        // An inline shape is not counter-turned in a vertical section, so its
        // effect edges stay on the object's own (logical) edges. A DrawingML
        // shape turns by its own xfrm, a group by its grpSpPr xfrm (its
        // children carry the composed transform already).
        ...inlineEffectExtentBox(run.inlineEffectExtent, run.widthPt, run.heightPt, undefined,
          wordInlineDrawingTurnsFootprint(inlineShapeTurn(
            run as Partial<import('../layout/text.js').ParagraphShapeRun>,
          ))),
        ...(run.inlineOffsetXPt ? { inlineOffsetXPt: run.inlineOffsetXPt } : {}),
        ...(run.inlineOffsetYPt ? { inlineOffsetYPt: run.inlineOffsetYPt } : {}),
        measuredWidth: 0,
      });
    } else if (run.type === 'unavailableDrawing') {
      // A placeholder is built as the picture or chart it stands for (same
      // segment kind, box, position and leading metadata); availability only
      // changes what is painted.
      const anchored = 'anchorAcquisitionInput' in run && run.anchorAcquisitionInput !== undefined;
      segs.push({
        ...(run.resourceKind === 'chart'
          ? chartSegment({
              widthPt: run.widthPt, heightPt: run.heightPt, anchor: anchored,
              ...(run.inlinePositionPt ? { inlinePositionPt: run.inlinePositionPt } : {}),
            }, environment)
          : imageSegment({
              imagePath: '', mimeType: '', widthPt: run.widthPt, heightPt: run.heightPt, anchor: anchored,
              ...(run.inlineEffectExtent ? { inlineEffectExtent: run.inlineEffectExtent } : {}),
              ...(run.inlinePositionPt ? { inlinePositionPt: run.inlinePositionPt } : {}),
              ...(run.rotation ? { rotation: run.rotation } : {}),
              ...(run.flipH ? { flipH: true } : {}),
              ...(run.flipV ? { flipV: true } : {}),
              inlineObjectOrigin: 'drawingml',
            }, environment)),
        unavailableResourceKind: run.resourceKind,
      });
    } else if (run.type === 'break') {
      if (run.breakType === 'line') {
        // Without the break's own font, a run of text near it stands for it,
        // else the paragraph's properties. Only the break's own raise counts,
        // and lowering it does not.
        const own = (run as BreakRunLayoutFacts).fontFacts;
        const near = own ?? nearbyRun(runIndex) ?? environment.paragraphRun;
        segs.push({
          lineBreak: true, fontSize: near?.fontSize ?? 10, measuredWidth: 0, ...clearOf(run),
          ...(near && lineOfRunCharacter && !libreOfficeBoxes
            ? { runCharacter: characterOf({ type: 'text', ...near, vertAlign: null, position: Math.max(0, own?.position ?? 0), typographyInput: undefined } as unknown as ParagraphTextBearingRun, runIndex) }
            : {}),
        });
      }
      // page/column breaks handled at the document level (splitPages)
    } else if (run.type === 'field') {
      const f = run as unknown as FieldRun & { type: 'field' };
      const text = resolveFieldText(f, environment);
      if (text) {
        appendTextPiece(
          segmentBuildContext,
          text,
          f,
          f.vertAlign,
          runIndex,
          ownRunContext(text, f, environment),
          undefined,
          joinFromPreviousNoBreakHyphen,
        );
        if (paginationFieldDependency(f)) {
          for (const segment of segs.slice(emittedStart)) (segment as LayoutTextSeg).runIsolate = 'own';
        }
      }
    } else if (run.type === 'math') {
      // The parser resolves the paragraph font size; fall back to a nearby run only
      // if it is somehow absent.
      const fontSize = run.fontSize || nearbyFontSize(runIndex);
      const resourceKey = 'resourceKey' in run ? run.resourceKey : undefined;
      if (environment.layoutServices && !resourceKey) {
        throw new Error('Service-backed math layout requires a normalized structural resource key');
      }
      const mathMetadata = resourceKey
        ? environment.layoutServices?.math.resolve(resourceKey)
        : undefined;
      segs.push({
        math: true,
        mathResourceKey: resourceKey ?? '',
        mathMetadata,
        display: run.display,
        fontSize,
        color: null,
        fallbackText: 'fallbackText' in run ? run.fallbackText : mathFallbackText(run.nodes),
        measuredWidth: 0,
        mathAscent: 0,
        mathDescent: 0,
        jc: run.jc,
      });
    } else if (run.type === 'ptab') {
      // ECMA-376 §17.3.3.23 absolute-position tab. Emit a tab segment carrying the
      // ptab descriptor; layoutLines resolves it to an absolute X (independent of
      // the paragraph's tab stops) and fills the gap with the run's leader.
      segs.push({
        isTab: true,
        fontSize: run.fontSize || nearbyFontSize(runIndex),
        measuredWidth: 0,
        leader: run.leader,
        ptab: { alignment: run.alignment, relativeTo: run.relativeTo },
      });
    } else if (run.type === 'anchorHost') {
      const eastAsian = run.fontFamilyEastAsia != null;
      const bold = run.bold ?? false;
      const italic = run.italic ?? false;
      const authoredFamily = run.fontFamilyEastAsia ?? run.fontFamily ?? null;
      const weight = bold ? 700 : 400;
      const style = italic ? ('italic' as const) : ('normal' as const);
      // An anchor host has no glyph of its own. Resolve a script-matched probe
      // as for an empty paragraph mark, then require selected-face identity and
      // cmap coverage. Empty text would vacuously admit any subset resource.
      const probeText = eastAsian ? 'あ' : 'x';
      const selected = environment.layoutServices?.text.resolve({
        text: probeText,
        fonts: {
          ascii: run.fontFamily,
          highAnsi: run.fontFamily,
          eastAsia: run.fontFamilyEastAsia,
          complexScript: run.fontFamily,
        },
        slot: eastAsian ? 'eastAsia' : 'ascii',
        weight,
        style,
      });
      const localFont = selectedMetric(selected, probeText);
      // The mark hosting a floating anchor participates in the same natural
      // atLeast line box as a visible text line.
      const naturalMetricAllowed = environment.lineSpacing?.rule !== 'exact';
      const resourceMetric = naturalMetricAllowed || localFont?.designAscentRatio == null
        ? projectedResourceMetric(localFont,
          fontLineBoxProjection(environment.layoutServices?.text, environment.lineGridActive === true,
        environment.verticalCJK === true || environment.wordLineBoxes === true))
        : undefined;
      const familyLineMetric = resourceMetric;
      segs.push({
        text: '',
        metricOnly: true,
        // (On a grid LIBREOFFICE_GRID_LINE_CELLS leaves the anchor out too.)
        ...(environment.layoutServices?.text.libreOfficeLineBoxes === true && environment.lineGridActive !== true
          ? {} : { floatingAnchor: true as const }),
        ...(eastAsian ? { metricEastAsian: true as const } : {}),
        bold,
        italic,
        underline: false,
        strikethrough: false,
        fontSize: run.fontSize,
        color: null,
        fontFamily: selected?.resolvedFamily ?? authoredFamily,
        authoredFontFamily: selected?.requestedFamily ?? authoredFamily,
        fontSource: selected?.source,
        fontRoute: selected?.route,
        resolvedLineHeightRatio: familyLineMetric?.lineHeightRatio,
        ...(resourceMetric?.lineHeightRatio != null
          ? {
              resolvedResourceVerticalMetric: true as const,
              resolvedDesignAscentRatio: resourceMetric.designAscentRatio,
              resolvedDesignDescentRatio: resourceMetric.designDescentRatio,
            }
          : {}),
        resolvedEastAsianLineHeightRatio: familyLineMetric?.eastAsianLineHeightRatio,
        vertAlign: null,
        measuredWidth: 0,
        eaFloorFamily: eastAsian ? (selected?.resolvedFamily ?? authoredFamily) : null,
        resolvedEaFloorLineHeightRatio: eastAsian ? familyLineMetric?.lineHeightRatio : undefined,
        resolvedEaFloorEastAsianLineHeightRatio: eastAsian
          ? familyLineMetric?.eastAsianLineHeightRatio
          : undefined,
        snapToCharacterGrid: false,
        ...listLabelOf(run),
      });
    }
    let sequenceOffset = 0;
    let markerIndex = 0;
    for (let index = emittedStart; index < segs.length; index += 1) {
      const segment = segs[index];
      segment.sourceRunIndex = runIndex;
      if (sequence) {
        segment.sourceTextSequence = sequence.sources;
        // Authored optional controls need the displayed source sweep even
        // when no shaping service is installed. Sequences without controls
        // retain their existing anchor projection unchanged.
        segment.sourceTextOffset = sequence.optionalHyphens.length > 0 ? sequenceOffset
          : 'text' in segment ? segment.textShapeRequest?.substituteContext?.offset ?? 0
          : segment.sourceTextOffset ?? 0;
        const end = sequenceOffset + ('text' in segment ? segment.text.length : 'isTab' in segment ? 1 : 0);
        if ('text' in segment) {
          const opportunities: NonNullable<LayoutTextSeg['optionalHyphenBreaks']>[number][] = [];
          while (markerIndex < sequence.optionalHyphens.length
            && sequence.optionalHyphens[markerIndex]!.offset <= end) {
            const marker = sequence.optionalHyphens[markerIndex++]!;
            const glyphs: LayoutSeg[] = [];
            appendTextPiece({ ...segmentBuildContext, segs: glyphs, complexSlots: undefined }, '-', marker.run,
              marker.run.vertAlign ?? null, marker.runIndex, ownRunContext('-', marker.run, environment));
            if (glyphs.length !== 1 || !('text' in glyphs[0]!)) {
              throw new Error('An optional hyphen lost its single conditional glyph');
            }
            const glyph = glyphs[0] as LayoutTextSeg;
            glyph.sourceRunIndex = marker.runIndex;
            opportunities.push(Object.freeze({ offset: marker.offset - sequenceOffset,
              glyph: Object.freeze(glyph) }));
          }
          if (opportunities.length) segment.optionalHyphenBreaks = Object.freeze(opportunities);
        }
        sequenceOffset = end;
      }
    }
  }
}

/** WORD_GLUE_CHARACTER_NO_BREAK: a UAX #14 glue (GL) or word-joiner (WJ)
 * character, and an ordinary space sequence that touches one, is protected
 * like an authored noBreakHyphen glyph: a no-break range of its own in its
 * segment, so neither of its edges is a line boundary, and a hard seam where
 * it meets another segment. Every split path (CJK, SEA, hyphen and URL
 * opportunities, emergency grapheme splits, kinsoku retraction) already
 * honours those. Text across a non-text segment is not contiguous. */
function protectGlueCharacters(segs: LayoutSeg[]): void {
  for (let start = 0; start < segs.length;) {
    if (!('text' in segs[start]!)) { start += 1; continue; }
    let end = start;
    while (end < segs.length && 'text' in segs[end]!) end += 1;
    const block = segs.slice(start, end) as LayoutTextSeg[];
    const text = block.map((segment) => segment.text).join('');
    let glue = false;
    for (let at = 0; at < text.length && !glue; at += 1) glue = isWordGlueCodeUnit(text.charCodeAt(at));
    if (glue) protectGlueBlock(block, text);
    start = end;
  }
}

function protectGlueBlock(block: readonly LayoutTextSeg[], text: string): void {
  const protectedAt = new Uint8Array(text.length);
  for (let at = 0; at < text.length;) {
    if (isWordGlueCodeUnit(text.charCodeAt(at))) { protectedAt[at] = 1; at += 1; continue; }
    if (text.charCodeAt(at) !== 0x20) { at += 1; continue; }
    let spacesEnd = at;
    while (spacesEnd < text.length && text.charCodeAt(spacesEnd) === 0x20) spacesEnd += 1;
    if (at > 0 && isWordGlueCodeUnit(text.charCodeAt(at - 1))
      || spacesEnd < text.length && isWordGlueCodeUnit(text.charCodeAt(spacesEnd))) protectedAt.fill(1, at, spacesEnd);
    at = spacesEnd;
  }
  let origin = 0;
  for (const segment of block) {
    const length = segment.text.length;
    if (origin > 0 && length > 0 && (protectedAt[origin] === 1 || protectedAt[origin - 1] === 1)) {
      segment.joinPrev = true;
      segment.hardJoinPrev = true;
    }
    const ranges: { start: number; end: number }[] = [];
    for (let at = 0; at < length; at += 1) {
      if (protectedAt[origin + at] === 1) ranges.push({ start: at, end: at + 1 });
    }
    if (ranges.length > 0) {
      const merged = [...(segment.noBreakRanges ?? []), ...ranges]
        // Ascending by start, as slicedNoBreakRanges reads them.
        .sort((a, b) => a.start - b.start || a.end - b.end)
        .map((range) => Object.freeze({ ...range }));
      segment.noBreakRanges = Object.freeze(merged);
    }
    origin += length;
  }
}

function projectNoBreakRanges(runs: readonly ParagraphLayoutRun[], segs: LayoutSeg[]): void {
  for (const [runIndex, run] of runs.entries()) {
    if (run.type !== 'text') continue;
    const textRun = run as Extract<ParagraphTextBearingRun, { type: 'text' }>;
    const sourceRanges = textRun.noBreakRanges;
    if (!sourceRanges || sourceRanges.length === 0) continue;
    const displayedRanges = sourceRanges.map((range) => {
      const transformOffset = (offset: number) => {
        const prefix = textRun.text.slice(0, offset);
        return textRun.allCaps || textRun.smallCaps ? prefix.toUpperCase().length : prefix.length;
      };
      return { start: transformOffset(range.start), end: transformOffset(range.end) };
    });
    let displayedCursor = 0;
    for (const candidate of segs) {
      if (candidate.sourceRunIndex !== runIndex) continue;
      if (!('text' in candidate)) {
        if ('isTab' in candidate) displayedCursor += 1;
        continue;
      }
      const segmentEnd = displayedCursor + candidate.text.length;
      if (
        displayedCursor > 0 &&
        displayedRanges.some(
          (range) => range.start === displayedCursor || range.end === displayedCursor,
        )
      ) {
        candidate.joinPrev = true;
        candidate.hardJoinPrev = true;
      }
      const local = displayedRanges
        .filter((range) => range.start >= displayedCursor && range.end <= segmentEnd)
        // Ascending by start, as slicedNoBreakRanges reads them.
        .sort((a, b) => a.start - b.start || a.end - b.end)
        .map((range) =>
          Object.freeze({
            start: range.start - displayedCursor,
            end: range.end - displayedCursor,
          }),
        );
      if (local.length > 0) candidate.noBreakRanges = Object.freeze(local);
      displayedCursor = segmentEnd;
    }
  }
}

/** A picture list label and its font's metric carry the label's alignment
 * (`ParagraphImageRun.listLabel`, projected from the private wire field). */
function listLabelOf(run: object): { listLabel?: LayoutTextSeg['listLabel'] } {
  const listLabel = (run as { listLabel?: LayoutTextSeg['listLabel'] }).listLabel;
  return listLabel === undefined ? {} : { listLabel };
}

/** The numbering a note reference label uses: its own section format when
 * the note's number is a display value (NoteNumbering.formats), else its
 * kind's format and start. */
function noteNumberingOf(
  numbering: LineLayoutEnvironment['noteNumbering'],
  kind: string,
  id: string,
): Readonly<{ format: string; start: number }> | undefined {
  if (!numbering || (kind !== 'footnote' && kind !== 'endnote')) return undefined;
  const format = id ? numbering.formats?.get(`${kind}:${id}`) : undefined;
  return format === undefined ? numbering[kind] : { format, start: 1 };
}
