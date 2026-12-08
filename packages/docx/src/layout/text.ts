import { checkedMetadataUtf16Work, checkedPrefixWorkTotal } from '../line-breaker/prefix-work-budget.js';
import { wordTextBoxVerticalMode } from './compatibility.js';
import { wordArabicTextKerned } from './line-compatibility.js';
import { canvasLanguageTag } from './language-tag.js';
import type { LayoutDiagnostic } from './types.js';
import {
  cssGenericFamily,
  genericClassFromFontData,
  fontSubstituteScriptCoversText,
  fontSubstituteScriptScope,
  graphemeClusterOffsets,
  localFontMetricClusterOwnership,
  normalizeFontMetricFamily,
  isSymbolFontFamily,
  symbolTextToUnicodeSegments,
  type SymbolTextSegment,
  type CjkLang,
  type FontSubstituteScript,
  type ResolvedFontMetric,
} from '@silurus/ooxml-core';
import {
  nativeRouteTailLists,
  type FontResolution,
  type FontResolver,
  type FontStyle,
} from './font-service.js';
import {
  canvasFontRouteWithLanguage, verticalBracketFormSubstitute, verticalFormSubstitute, type CanvasFontRoute,
} from '@silurus/ooxml-core';
export type { ResolvedFontMetric } from '@silurus/ooxml-core';
import { stableFingerprint } from './fingerprint.js';
import type {
  DocParagraph,
  DocRun,
  DocxTextRun,
  ShapeTextRun,
  TabStop,
} from '../types.js';
import type {
  DeepReadonly,
  NumberingMarkerShapeInput,
  SourceRef,
  VmlTextPathAcquisitionInput,
} from './types.js';
import { containsHanScript, fallbackScriptsOf, type FallbackScript } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import { parseFamilyList, type FamilyEntry } from '@silurus/ooxml-core/internal/css-font-family';
import { joiningType, joinsToFollowing, joinsToPreceding } from '@silurus/ooxml-core/internal/joining-type';
import type { TextBoxAcquisitionInput } from './textbox-input.js';
import type { AnchorAcquisitionInput } from './anchor-input.js';
import type { InternalParagraphTypographyWire } from './typography-input.js';

/** The subset of a measured text segment needed to resolve its effective size. */
export interface EffectiveFontSegment {
  readonly fontSize: number;
  readonly smallCaps?: boolean;
  readonly vertAlign?: 'super' | 'sub' | null;
}

export type ResolvedTabStop = Readonly<{
  pos: number;
  alignment: TabStop['alignment'];
  leader?: TabStop['leader'];
}>;

/** Internal line-acquisition flags layered onto the stable public text-run model. */
export type ShapeTextDocRun = Extract<DocRun, { type: 'text' }> & Readonly<{
  textBoxLineFloor: true;
  textBoxVertical: boolean;
}>;

/** ECMA-376 §17.3.2.33 effective size in the caller's scaled coordinate space. */
export function calcEffectiveFontPx(segment: EffectiveFontSegment, scale: number): number {
  const fontSizePt = segment.smallCaps ? Math.max(segment.fontSize - 2, 1) : segment.fontSize;
  let size = fontSizePt * scale;
  if (segment.vertAlign) size *= 0.65;
  return size;
}

/** The margin a picture list label (`LayoutSegSource.listLabel`) keeps on
 * every side, in pt: its box is the picture plus this inset. The label font's
 * ascent places the box top while the line is sized (the box extends the
 * line's descent at most), and the box is drawn centred in the natural line.
 * Measured on LibreOffice 26.8 for `style:vertical-pos="middle"` relative to
 * the line; producers that emit such labels admit only that placement. */
export const LIST_LABEL_PICTURE_INSET_PT = 0.5;

/** East Asian content predicate used by both legacy and retained line acquisition. */
export const EAST_ASIAN_RE =
  /[ᄀ-ᇿ⺀-⿟　-〿぀-ヿ㄰-㆏㐀-䶿一-鿿ꥠ-꥿가-퟿豈-﫿＀-￯]/u;

/** ECMA-376 §17.3.1.37 and §17.15.1.25 tab-stop resolution. */
export function nextTabStop(
  curMarginPx: number,
  customStopsPx: readonly ResolvedTabStop[],
  intervalPx: number,
): ResolvedTabStop | null {
  let custom: ResolvedTabStop | null = null;
  let maxCustomPx = 0;
  for (const stop of customStopsPx) {
    // ECMA-376 §17.18.84: bar draws a vertical rule but "does not result in a
    // custom tab stop" and is skipped when positioning a tab character.
    if (stop.alignment === 'bar') continue;
    // Library robustness policy (#2056): a stop whose position is not a
    // finite coordinate (an overflowed unit conversion) cannot place content.
    if (!Number.isFinite(stop.pos)) continue;
    if (stop.pos > maxCustomPx) maxCustomPx = stop.pos;
    if (stop.pos > curMarginPx && (custom === null || stop.pos < custom.pos)) custom = stop;
  }

  let automatic: ResolvedTabStop | null = null;
  if (intervalPx > 0) {
    const epsilon = 1e-6;
    const from = Math.max(curMarginPx, maxCustomPx);
    const index = Math.ceil((from + epsilon) / intervalPx);
    // §17.15.1.25 puts an automatic stop at every multiple of the interval.
    // Library robustness policy (#2056): when the multiple's index overflows
    // (an interval finer than the floating-point resolution at `from`), the
    // next multiple lies within the epsilon tolerance used above, so the stop
    // is taken there, as the finite path yields for slightly larger intervals.
    let pos = Number.isFinite(index) ? index * intervalPx : from + epsilon;
    if (pos <= curMarginPx) pos += intervalPx;
    // A multiple that is not a finite coordinate (an interval near the
    // largest double) is no stop.
    if (Number.isFinite(pos)) automatic = { pos, alignment: 'left' };
  }

  if (custom && automatic) return custom.pos <= automatic.pos ? custom : automatic;
  return custom ?? automatic;
}

/** RTL tab coordinates use the same distance-from-leading-edge stop grid. */
export function nextTabStopRtl(
  curMarginPx: number,
  customStopsPx: readonly ResolvedTabStop[],
  intervalPx: number,
): ResolvedTabStop | null {
  return nextTabStop(curMarginPx, customStopsPx, intervalPx);
}

/** Adapt public shape text to the neutral body-run contract before line acquisition. */
export function shapeRunToDocRun(
  run: ShapeTextRun,
  textVert?: string | null,
): ShapeTextDocRun {
  const textBoxVertical = wordTextBoxVerticalMode(textVert) !== undefined;
  return {
    type: 'text',
    text: run.text,
    bold: run.bold ?? false,
    italic: run.italic ?? false,
    rtl: run.rtl,
    cs: run.cs,
    // Public compatibility policy: a hand-built run that opts into complex-
    // script formatting (rtl/cs) but omits a CS companion keeps its Latin
    // value, so it renders as it did before those flags existed. Parser
    // projections resolve every companion explicitly (including false), and a
    // run without rtl/cs keeps exactly its previous facts.
    ...(run.rtl || run.cs ? {
      fontFamilyCs: run.fontFamilyCs ?? run.fontFamily ?? undefined,
      fontSizeCs: run.fontSizeCsPt ?? run.fontSizePt,
      boldCs: run.boldCs ?? run.bold ?? false,
      italicCs: run.italicCs ?? run.italic ?? false,
    } : {
      ...(run.fontFamilyCs != null ? { fontFamilyCs: run.fontFamilyCs } : {}),
      ...(run.fontSizeCsPt !== undefined ? { fontSizeCs: run.fontSizeCsPt } : {}),
      ...(run.boldCs !== undefined ? { boldCs: run.boldCs } : {}),
      ...(run.italicCs !== undefined ? { italicCs: run.italicCs } : {}),
    }),
    underline: false,
    strikethrough: false,
    fontSize: run.fontSizePt,
    color: run.color ?? null,
    fontFamily: run.fontFamily ?? null,
    fontFamilyEastAsia: run.fontFamilyEastAsia ?? null,
    isLink: false,
    background: null,
    vertAlign: null,
    hyperlink: null,
    ruby: run.ruby ?? undefined,
    textBoxLineFloor: true,
    textBoxVertical,
  };
}

/** Plain parser-boundary snapshot used by retained line acquisition. Private
 * parser extensions are copied into named immutable fields exactly once. */
type ParagraphTextFacts = Readonly<{
  /** Authored discretionary opportunity with its own conditional glyph style.
   * Its source run is otherwise empty, independent of dictionary hyphenation. */
  optionalHyphen?: boolean;
  /** A §17.3.3.25 w:rubyBase run after the first: part of the ruby cell the
   * preceding annotated run opens. */
  rubyBaseContinuation?: true;
  /** Explicit advance (pt) of every U+0020 in the run, replacing the space
   * glyph's advance as a width horizontal scaling does not change; character
   * spacing still applies. Producers other than DOCX set it where their format fixes it. */
  spaceAdvancePt?: number;
  /** A leading list-label run (producers other than DOCX) and its alignment
   * at the label position: see `LayoutSegSource.listLabel`. */
  listLabel?: 'start' | 'end' | 'center';
  /** Parser-projected CT_R boundary constraint around an authored
   * `<w:noBreakHyphen/>`. These names are layout facts, not parser wire keys. */
  noBreakBefore?: boolean;
  noBreakAfter?: boolean;
  noBreakRanges?: readonly Readonly<{ start: number; end: number }>[];
  fontFamilyHighAnsi?: string | null;
  fontFamilyEastAsia?: string | null;
  fontHint?: 'default' | 'eastAsia' | 'cs';
  rtl?: boolean;
  cs?: boolean;
  fontFamilyCs?: string | null;
  fontSizeCs?: number;
  boldCs?: boolean;
  italicCs?: boolean;
  langBidi?: string;
  langEastAsia?: string;
  /** ECMA-376 §17.3.2.20 w:lang/@w:val, lower-cased. */
  lang?: string;
  /** The one language of all the run's text where the source format resolved
   * it per run by its own script classification (ODF 1.3 Part 3 §20.358);
   * empty: that class names none. See {@link TextShapeRequest.scriptClassLanguage}. */
  langScriptClass?: string;
  /** §17.3.2.20 per attribute: the deepest level naming w:eastAsia (w:bidi)
   * names it empty, leaving that axis to automatic determination, while the
   * per-attribute {@link langEastAsia} ({@link langBidi}) keeps an inherited tag.
   * Such text takes no Canvas language on that axis. Absent when false. See
   * {@link canvasLanguageAxes}. */
  langEastAsiaAutomatic?: boolean;
  langBidiAutomatic?: boolean;
  fontSlots?: Readonly<{
    direct: TextFontSlots;
    theme: TextFontSlots;
    themePresent: TextFontSlotPresence;
  }>;
  /** Private reserved-separator character (ECMA-376 §17.18.33 story): the
   * U+0003/U+0004 control or the story paragraph's content mark. It carries
   * that character's own effective properties and has no text; line acquisition
   * resolves its selected face as a zero-advance, inkless metric participant.
   * Its rule ink is retained separately, never as a glyph. */
  noteSeparatorCharacter?: 'rule-control' | 'paragraph-mark';
}>;

export type ParagraphTextBearingRun =
  | (DeepReadonly<Extract<DocRun, { type: 'text' }>> & ParagraphTextFacts)
  | (DeepReadonly<Extract<DocRun, { type: 'field' }>> &
    DeepReadonly<Partial<DocxTextRun>> & ParagraphTextFacts);

export type ParagraphMathRun = Readonly<{
  type: 'math';
  revision?: DeepReadonly<DocRun['revision']>;
  display: boolean;
  fontSize: number;
  jc?: string;
  source: SourceRef;
  resourceKey: string;
  fallbackText: string;
}>;

export type ParagraphShapeRun = DeepReadonly<Extract<DocRun, { type: 'shape' }> & import('./types.js').VmlShapeAcquisitionFacts> & Readonly<{
  vmlTextPathInput?: VmlTextPathAcquisitionInput;
  textBoxInput?: TextBoxAcquisitionInput;
  inlineObjectShapeInput?: NumberingMarkerShapeInput;
  /** §17.3.2.24 raise (+) / lower (-) in pt of the hosting run. */
  inlinePositionPt?: number;
  inlineObjectOrigin?: 'drawingml' | 'vmlStaticTextbox';
  /** Clockwise rotation (degrees) of an inline `wpg:wgp` group's own
   * grpSpPr transform; its children already carry the composed transform. */
  inlineGroupRotation?: number;
  anchorAcquisitionInput?: AnchorAcquisitionInput;
}>;

export type ParagraphImageRun = DeepReadonly<Extract<DocRun, { type: 'image' }>> & Readonly<{
  inlineObjectShapeInput?: NumberingMarkerShapeInput;
  /** §17.3.2.24 raise (+) / lower (-) in pt of the hosting run. */
  inlinePositionPt?: number;
  inlineObjectOrigin?: 'drawingml' | 'vmlStaticTextbox';
  anchorAcquisitionInput?: AnchorAcquisitionInput;
  /** A picture list label (producers other than DOCX): see
   * `LayoutSegSource.listLabel`. */
  listLabel?: 'start' | 'end' | 'center';
}>;

export type ParagraphChartRun = DeepReadonly<Omit<Extract<DocRun, { type: 'chart' }>, 'chart'>> & Readonly<{
  resourceKey: string;
  /** §17.3.2.24 raise (+) / lower (-) in pt of the hosting run. */
  inlinePositionPt?: number;
  anchorAcquisitionInput?: AnchorAcquisitionInput;
}>;

/** Parser-private placeholder for a recognized DrawingML payload whose package
 * resource could not be resolved. Authored geometry survives acquisition so
 * surrounding flow and anchor ownership remain deterministic, but this type is
 * intentionally excluded from the public `DocRun` contract. */
export interface UnavailableDrawingAcquisitionRun {
  readonly type: 'unavailableDrawing';
  readonly resourceKind: 'image' | 'chart';
  readonly widthPt: number;
  readonly heightPt: number;
  /** ECMA-376 §20.4.2.6 inline effect extent [left, top, right, bottom] (pt). */
  readonly inlineEffectExtent?: readonly number[];
  /** §17.3.2.24 position of the hosting run of an inline picture or chart
   * placeholder. */
  readonly inlinePositionPt?: number;
  /** A picture placeholder's §20.1.7.6 orientation (`ParagraphImageRun`). */
  readonly rotation?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  /** An inline picture placeholder's picture facts (`ParagraphImageRun`). */
  readonly inlineObjectOrigin?: 'drawingml';
  readonly inlineObjectShapeInput?: NumberingMarkerShapeInput;
  readonly anchorAcquisitionInput?: AnchorAcquisitionInput;
}

type ParagraphAnchorHostRun = DeepReadonly<Extract<DocRun, { type: 'anchorHost' }>> & Readonly<{
  anchorOccurrenceId?: string;
  /** The label font's metric before a picture list label, not an anchor's
   * host: see `LayoutSegSource.listLabel`. */
  listLabel?: 'start' | 'end' | 'center';
}>;

export type ParagraphAcquisitionRun =
  | ParagraphTextBearingRun
  | DeepReadonly<Exclude<DocRun, { type: 'text' } | { type: 'field' } | { type: 'math' } | { type: 'shape' } | { type: 'image' } | { type: 'chart' } | { type: 'anchorHost' } | { type: 'unavailableDrawing' }>>
  | ParagraphImageRun
  | ParagraphChartRun
  | ParagraphAnchorHostRun
  | ParagraphShapeRun
  | ParagraphMathRun
  | UnavailableDrawingAcquisitionRun;

/** Immutable parser-boundary event describing one edge of a complex field's
 * cached result interval (ECMA-376 §17.16). The interval is structural only:
 * it does not add a flow segment or affect measurement until a dedicated field
 * compatibility rule explicitly consumes it. */
export interface ComplexFieldBoundaryInput {
  readonly occurrenceKey: string;
  readonly boundary: 'start' | 'end';
  readonly runIndex: number;
  readonly fieldType: 'ref' | 'pageRef' | 'other';
  readonly instruction: string;
  readonly hyperlinkAnchor?: string;
}

export type ParagraphAcquisitionInput = DeepReadonly<Omit<DocParagraph, 'runs'>> & Readonly<{
  typographyInput?: Readonly<InternalParagraphTypographyWire>;
  runs: readonly ParagraphAcquisitionRun[];
  /** Markup-only note shapes this paragraph carries (parser-model
   * withNoteShapeHostParagraph), numbered after `runs` but never among them:
   * layout places them after the paragraph is laid out. */
  carriedAnchorRuns?: readonly ParagraphAcquisitionRun[];
  /** WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT (decided by parser-model on the
   * paragraph's siblings): it lays out with no spacing and no line extent. */
  joinsNextParagraph?: true;
  complexFieldBoundaries?: readonly ComplexFieldBoundaryInput[];
  numberingMarkerShapeInput?: NumberingMarkerShapeInput;
  paragraphMarkShapeInput?: NumberingMarkerShapeInput;
}>;

/** Read-only paragraph shape accepted by layout-only policy helpers. Public
 * hand-built paragraphs and canonical acquisition paragraphs both satisfy this
 * structural contract; production always supplies the canonical arm. */
export type ParagraphLayoutSource = DeepReadonly<Omit<DocParagraph, 'runs'>> & Readonly<{
  runs: readonly (DeepReadonly<DocRun> | ParagraphAcquisitionRun)[];
  complexFieldBoundaries?: readonly ComplexFieldBoundaryInput[];
  numberingMarkerShapeInput?: NumberingMarkerShapeInput;
  paragraphMarkShapeInput?: NumberingMarkerShapeInput;
}>;

export type ParagraphLayoutRun = ParagraphLayoutSource['runs'][number];

export type FontScriptSlot = 'ascii' | 'highAnsi' | 'eastAsia' | 'complexScript';

export interface TextFontSlots {
  readonly ascii?: string | null;
  readonly highAnsi?: string | null;
  readonly eastAsia?: string | null;
  readonly complexScript?: string | null;
}

export interface TextFontSlotPresence {
  readonly ascii?: boolean;
  readonly highAnsi?: boolean;
  readonly eastAsia?: boolean;
  readonly complexScript?: boolean;
}

export type NativeBaseDirection = 'ltr' | 'rtl';

export interface TextShapeRequest {
  /** Explicit native shaping base, not an OOXML direction inference. UAX #9
   * rev51 §3.5 and HTML Canvas text preparation require acquisition and paint
   * to share it. Absence retains the existing provider/ambient contract. */
  readonly baseDirection?: NativeBaseDirection;
  readonly text: string;
  readonly fontSizePt: number;
  readonly fonts: TextFontSlots;
  readonly themeFonts?: TextFontSlots;
  readonly themeFontPresence?: TextFontSlotPresence;
  readonly weight?: number;
  readonly style?: FontStyle;
  readonly complexScript?: boolean;
  /** ECMA-376 §17.3.2.26 rFonts@hint after style inheritance. */
  readonly fontHint?: 'default' | 'eastAsia' | 'cs';
  /** Resolved w:lang@eastAsia, normalized to lower case. */
  readonly eastAsiaLanguage?: string;
  /** Resolved w:lang@val (§17.3.2.20): language of ascii/highAnsi text. */
  readonly language?: string;
  /** Resolved w:lang@bidi (§17.3.2.20): language of complex-script text. */
  readonly complexScriptLanguage?: string;
  /** The language of all this text, whatever §17.3.2.26 slot a character
   * takes, where the source format resolved one language for the run from
   * its own script classification (ODF 1.3 Part 3 §20.358 Table 22, whose
   * classes differ from the slot table); empty: that class names none. When
   * present it alone selects the Canvas language; {@link eastAsiaLanguage}
   * stays the regional font-selection input. */
  readonly scriptClassLanguage?: string;
  /** The route language acquired for the source piece this request derives
   * from (one slot language group; null: withheld). A request re-resolves its
   * route from run facts on every shape, and the language is the one part of
   * that route which depends on the acquired piece's text (named-family
   * coverage), so derived requests (fragments, fits, pair or generated
   * probes) retain the decision: text of that group shapes through the same
   * route, language included, that the piece is painted through. */
  readonly canvasLanguagePin?: CanvasLanguagePin;
  /** The language fields of each stretch of the run context
   * (substituteContext) where the runs of one text sequence name different
   * §17.3.2.20 languages (ascending `end`, the last closing the context).
   * Text of this request in a stretch shapes in that stretch's fields, which
   * replace the request's own five language fields; adjacent stretches shape
   * as one span wherever they select the same faces and the same Canvas
   * language is applied to both (admitted or withheld alike), so a language
   * seam that changes nothing shaped is no shaping seam. Absent on every
   * request of text whose runs agree (always, without languages). */
  readonly languageRanges?: readonly TextShapeLanguageRange[];
  /** The {@link languageRanges} of the run context for hinted text
   * (fontHint eastAsia) that lies inside one of them. Read only to classify
   * the context for scoped substitution (each scalar in its own range's
   * w:eastAsia), as text crossing the ranges classifies it, so every piece of
   * the sequence shares one classification and one scan of the context. It
   * changes no language field of the request. */
  readonly scopeLanguageRanges?: readonly TextShapeLanguageRange[];
  /** The source piece's whole text when this request shapes a fragment of
   * it: faces are resolved for that text (regional fallback looks at its Han,
   * for instance), so a fragment measures through the route paint draws the
   * piece with. Independent probes resolve their own text. Only a piece
   * that retains a route language ({@link canvasLanguagePin}) sets it, so
   * that its fragments resolve the route the language was decided on; text
   * without a language resolves each fragment's own text, as it always has.
   * Shape caches key it by what a resolution reads from it, never by its
   * content. */
  readonly faceText?: string;
  /** The text is set in a vertical CJK line (§17.6.20 tbRl), where layout
   * draws vertical presentation forms in place of some characters: a
   * language is admitted only when named families draw those forms too. */
  readonly verticalForms?: true;
  /** Canvas language of East Asian text when it differs from the regional
   * font-selection input {@link eastAsiaLanguage}; null names none (a ruby
   * guide, which never takes its base run's language). */
  readonly canvasEastAsiaLanguage?: string | null;
  /** fontTable w:charset for the selected eastAsia face (hex byte). */
  readonly eastAsiaFontCharset?: string;
  readonly genericFamily?: 'serif' | 'sans-serif' | 'monospace';
  readonly letterSpacingPt?: number;
  /** Resolved §17.3.2.19 w:kern state at this run size. Absence preserves the
   * measurement adapter's inherited kerning policy, matching the paint path. */
  readonly kerning?: boolean;
  /** Builder-owned proof that one registered grapheme has no per-slot
   * allocation policy. The shaper still revalidates resource and cmap facts. */
  readonly joinRegisteredGrapheme?: boolean;
  /** Builder-owned uniform allocation of one Latin word piece with a single
   * ordinary WORD slot seam (two maximal body spans, plus an optional pure
   * trailing U+0020 span owned by the builder piece). §17.3.2.26 slots still
   * select faces per scalar; matching registered faces may share
   * native GPOS/GSUB context. This is library shaping policy, not an Office
   * metric rule. The service re-proves exact face/route and snapshot cmap. */
  readonly joinRegisteredLatinSlots?: boolean;
  /** Exact text of a builder-adopted Latin physical piece. Only actual slices
   * preserve this internal provenance; generated/expanded probes clear it. */
  readonly registeredLatinPieceText?: string;
  /** Resolve script slots and faces without touching the measurement adapter. */
  readonly measure?: boolean;
  /** False acquires only aggregate metrics; 'spaces' acquires contextual
   * scalar U+0020 advances for fit arithmetic. Full clusters are acquired after
   * wrapping, avoiding repeated prefix shaping of overlong words. Acquisition
   * detail must not change aggregate metrics for an otherwise identical
   * request and service fingerprint. */
  readonly clusterGeometry?: boolean | 'spaces';
  /** The same run's surrounding text, with this request's offset in it. A
   * script-scoped substitute's scope is decided over the whole contiguous
   * context, so a word of Arabic digits after proven Arabic text continues it,
   * while digits alone never enable the substitute. */
  readonly substituteContext?: Readonly<{ text: string; offset: number }>;
}

/** The measured class has a strong Latin base with attached marks. rFonts
 * ascii is a semantic slot, not proof of ASCII or bidi direction: it also
 * contains unmarked Hebrew/Arabic, which must retain their existing path. */
export function registeredLatinMarkGraphemeCandidate(text: string): boolean {
  return /^[A-Za-z]\p{M}+$/u.test(text) && graphemeClusterOffsets(text).length === 0;
}

/** Exclude non-Latin scripts even when §17.3.2.26 selects their ascii slot.
 * Soft hyphens and nonordinary separators keep their existing break path. */
const REGISTERED_LATIN_SLOT_CHARSET =
  /^(?:[\p{Script=Latin}\u0020-\u0040\u005B-\u0060\u007B-\u007E\u00A0-\u00AC\u00AE-\u00BF\u00D7\u00F7\u0300-\u036F])+$/u;
export function registeredLatinSlotRunCandidate(text: string): boolean {
  return /\p{Script=Latin}/u.test(text) && REGISTERED_LATIN_SLOT_CHARSET.test(text);
}

/** Structural word-seam admission over already resolved maximal slots.
 * splitTextForLayout owns a word's trailing U+0020 sequence in the same piece;
 * that pure separator span does not add a WORD slot seam. Face/route/cmap and
 * allocation admission still cover every scalar, including these spaces.
 * A third span containing any non-space scalar is not a separator exception. */
export function registeredLatinSingleSeamCandidate(
  spans: readonly Readonly<{ text: string }>[],
): boolean {
  if (spans.length < 2 || spans.length > 3) return false;
  const lastIsSeparator = /^ +$/u.test(spans[spans.length - 1]!.text);
  return spans.length - (lastIsSeparator ? 1 : 0) === 2;
}

/** Rebase semantic ownership after an actual retained-text slice. Physical
 * shaping admission is re-proved over that slice by the text service. */
export function semanticSlotStartIndex(
  spans: NonNullable<TextShapeSpan['semanticSlotSpans']>, offset: number,
): number {
  let low = 0, high = spans.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (spans[middle]!.end <= offset) low = middle + 1;
    else high = middle;
  }
  return low;
}

export function sliceSemanticSlotSpans(
  spans: TextShapeSpan['semanticSlotSpans'], start: number, end: number,
): TextShapeSpan['semanticSlotSpans'] {
  if (!spans) return undefined;
  const result: NonNullable<TextShapeSpan['semanticSlotSpans']>[number][] = [];
  for (let index = semanticSlotStartIndex(spans, start); index < spans.length; index++) {
    const span = spans[index]!;
    if (span.start >= end) break;
    const from = Math.max(start, span.start), to = Math.min(end, span.end);
    if (from < to) result.push(Object.freeze({ ...span, start: from - start, end: to - start }));
  }
  return Object.freeze(result);
}

/** Validate against the owning transformed run, not merely a self-consistent
 * fragment. Acquisition knows the full run; partial measurements inherit it. */
export function assertTextShapeRunContext(
  request: Readonly<Pick<TextShapeRequest, 'text' | 'substituteContext'>>,
  fullRunText: string,
): void {
  const context = request.substituteContext;
  if (!context || context.text !== fullRunText
    || !Number.isInteger(context.offset) || context.offset < 0
    || context.offset + request.text.length > fullRunText.length
    || !fullRunText.startsWith(request.text, context.offset)) {
    throw new Error('Text shape request does not match its full run context; project the range explicitly');
  }
}

/** Slice retained shaping input without re-judging a fragment's script proof.
 * UTF-16 offsets match both Canvas text and the shared run-scope descriptor. */
export function sliceTextShapeRequest(
  request: Readonly<TextShapeRequest>,
  start: number,
  end: number,
): TextShapeRequest {
  const context = request.substituteContext ?? { text: request.text, offset: 0 };
  const text = request.text.slice(start, end);
  return {
    ...request,
    text,
    registeredLatinPieceText: request.joinRegisteredLatinSlots === true
      && request.registeredLatinPieceText === request.text ? text : undefined,
    joinRegisteredGrapheme: start === 0 && end === request.text.length
      ? request.joinRegisteredGrapheme : undefined,
    substituteContext: { text: context.text, offset: context.offset + start },
  };
}

/** A generated probe or ruby guide is independent text, even when its glyphs
 * happen to occur in the base run. It inherits neither that run's Arabic proof
 * nor its explicit native base. A caller establishing a new directed probe
 * must request that authority independently.
 *
 * It keeps the piece's retained route language (canvasLanguagePin): a metric
 * probe stands in for the piece and is measured in the piece's state.
 * Generated text that is painted on its own (a ruby guide, an emphasis mark)
 * clears it, so its language is proved for its own text. */
export function independentTextShapeRequest(
  source: Readonly<TextShapeRequest>,
  text: string,
): TextShapeRequest {
  const request = source.languageRanges === undefined ? source : textShapeRequestAtStart(source);
  return { ...request, text, baseDirection: undefined, joinRegisteredGrapheme: undefined, joinRegisteredLatinSlots: undefined,
    registeredLatinPieceText: undefined,
    // (Only a tagged request carries face text to clear.)
    ...(request.faceText !== undefined ? { faceText: undefined } : {}),
    substituteContext: { text, offset: 0 } };
}

/** The shape request of a ruby guide over `base`: independent text, shaped
 * without a Canvas language. The guide's own languages (its runs' w:lang,
 * w:rubyPr/w:lid) are not carried to shaping yet, and the base run's are not
 * the guide's, so no language reaches Canvas for it; regional font selection
 * keeps the base's w:eastAsia input, as before languages. Line metrics and
 * paint both use this request. */
export function rubyGuideShapeRequest(
  base: Readonly<TextShapeRequest>,
  text: string,
): TextShapeRequest {
  const guide = independentTextShapeRequest(base, text);
  // A base naming no language (all text without languages) keys and shapes
  // its guide exactly as before languages: no further copy.
  if (base.canvasLanguagePin === undefined && !textShapeRequestNamesLanguage(base)) return guide;
  return {
    ...guide,
    canvasLanguagePin: undefined,
    language: undefined,
    complexScriptLanguage: undefined,
    // Only a base w:eastAsia needs withholding; an untagged guide's request
    // (and its keys) stay as before languages.
    ...(base.eastAsiaLanguage !== undefined ? { canvasEastAsiaLanguage: null } : {}),
    // A base's script-class language is not the guide's either.
    ...(base.scriptClassLanguage !== undefined ? { scriptClassLanguage: '' } : {}),
  };
}

/** Transform this range in its run (e.g. inserting justification kashidas),
 * keeping substitution proof on either side and recomputing its scope. The new
 * string has no borrowed native-direction receipt/base; directed transformed
 * acquisition requires the caller to establish that authority again. */
export function replaceTextShapeRequest(
  source: Readonly<TextShapeRequest>,
  text: string,
): TextShapeRequest {
  const request = source.languageRanges === undefined ? source : textShapeRequestAtStart(source);
  const context = request.substituteContext ?? { text: request.text, offset: 0 };
  return { ...request, text, baseDirection: undefined, joinRegisteredGrapheme: undefined, joinRegisteredLatinSlots: undefined,
    registeredLatinPieceText: undefined, substituteContext: {
    text: context.text.slice(0, context.offset) + text
      + context.text.slice(context.offset + request.text.length),
    offset: context.offset,
  } };
}

/** `text` followed by the vertical presentation forms a vertical line may
 * draw for its characters (core vertical-orientation.ts), each once. */
function withVerticalForms(text: string): string {
  let forms = '';
  for (const scalar of text) {
    const cp = scalar.codePointAt(0)!;
    for (const form of [verticalBracketFormSubstitute(cp), verticalFormSubstitute(cp)]) {
      if (form === null) continue;
      const glyph = String.fromCodePoint(form);
      if (!forms.includes(glyph)) forms += glyph;
    }
  }
  return forms ? text + forms : text;
}

/** The shape-request Canvas axes of run language facts. ECMA-376 §17.3.2.20
 * resolves each axis per attribute (an omitted attribute inherits; the
 * deepest level naming w:eastAsia or w:bidi empty leaves that axis to
 * automatic determination), so
 * an axis the parser marks automatic (`langEastAsiaAutomatic` /
 * `langBidiAutomatic`) names no Canvas language, while regional font
 * selection and bidi digit classes keep reading the per-attribute values. Keys are present only when a value is, so
 * untagged requests (and their cache keys) are unchanged. */
export function canvasLanguageAxes(facts: Readonly<{
  langEastAsiaAutomatic?: boolean; langBidi?: string; langBidiAutomatic?: boolean;
}>): Pick<TextShapeRequest, 'complexScriptLanguage' | 'canvasEastAsiaLanguage'> {
  const bidi = facts.langBidiAutomatic ? undefined : facts.langBidi;
  return {
    ...(bidi ? { complexScriptLanguage: bidi } : {}),
    ...(facts.langEastAsiaAutomatic ? { canvasEastAsiaLanguage: null } : {}),
  };
}

/** §17.3.2.20 language axes: w:val (ascii/highAnsi), w:eastAsia, w:bidi. */
export type LanguageSlotGroup = 'latin' | 'eastAsia' | 'complexScript';

export const languageSlotGroup = (slot: FontScriptSlot): LanguageSlotGroup =>
  slot === 'eastAsia' || slot === 'complexScript' ? slot : 'latin';

/** A piece's Canvas language decision: for one slot group and the font route
 * (fingerprint) it was proved on. A derived request that resolves another
 * route proves its own language. */
export type CanvasLanguagePin = Readonly<{
  group: LanguageSlotGroup; route: string; lang: string | null;
  /** The decisions of a piece that holds several ({@link TextShapeRequest.languageRanges}):
   * ascending `end` offsets in the request's run context
   * (substituteContext), each closing the stretch decided as `lang`; `lang`
   * above is the first stretch's. Absent when the piece has one decision. */
  parts?: readonly Readonly<{ end: number; lang: string | null }>[];
}>;

/** The §17.3.2.20 language fields of a shape request. */
export type TextShapeLanguageFields = Pick<TextShapeRequest, 'language' | 'eastAsiaLanguage'
  | 'complexScriptLanguage' | 'canvasEastAsiaLanguage' | 'scriptClassLanguage'>;

/** The language fields of one stretch of a request's run context
 * ({@link TextShapeRequest.languageRanges}), ending at UTF-16 offset `end`
 * of that context. */
export type TextShapeLanguageRange = Readonly<{ end: number }> & Readonly<TextShapeLanguageFields>;

/** Whether `request` names any §17.3.2.20 language: field reads only, so
 * text without languages is told apart without any tag work. */
export function textShapeRequestNamesLanguage(request: Readonly<TextShapeRequest>): boolean {
  return request.language !== undefined || request.eastAsiaLanguage !== undefined
    || request.complexScriptLanguage !== undefined || request.scriptClassLanguage !== undefined
    || request.canvasEastAsiaLanguage !== undefined || request.languageRanges !== undefined;
}

/** `request` with every §17.3.2.20 Canvas language withheld but its
 * face-selection inputs kept: the regional w:eastAsia of the request (and of
 * each of its language ranges) still selects faces and hinted slots. */
function textShapeRequestWithoutCanvasLanguage(request: Readonly<TextShapeRequest>): TextShapeRequest {
  const withheld = <T extends Readonly<TextShapeLanguageFields>>(fields: T) => ({
    ...fields, language: undefined, complexScriptLanguage: undefined, scriptClassLanguage: undefined,
    canvasEastAsiaLanguage: fields.eastAsiaLanguage !== undefined ? null : undefined,
  });
  return {
    ...withheld(request),
    canvasLanguagePin: undefined,
    ...(request.languageRanges ? { languageRanges: request.languageRanges.map(withheld) } : {}),
  };
}

/** Index of the entry of `ranges` (ascending `end`) holding `offset`; the
 * last entry at or past the final end. */
export function languageRangeIndex(ranges: readonly Readonly<{ end: number }>[], offset: number): number {
  let index = 0;
  let high = ranges.length - 1;
  while (index < high) {
    const middle = (index + high) >>> 1;
    if (ranges[middle]!.end <= offset) index = middle + 1;
    else high = middle;
  }
  return index;
}

/** The language decision `pin` retains for the unit at `offset` of the run
 * context. */
export function canvasLanguagePinAt(pin: CanvasLanguagePin, offset: number): string | null {
  return pin.parts ? pin.parts[languageRangeIndex(pin.parts, offset)]!.lang : pin.lang;
}

/** `request` in the one language state of its first unit: the language
 * fields of the range holding that unit and the route decision retained for
 * it, without {@link TextShapeRequest.languageRanges}. A request without
 * ranges is returned as is. Text that is no longer a slice of the run
 * context (a generated probe, replaced text) shapes in this state.
 *
 * Owner rule: a caller probing for a sub-slice slices the request to that
 * slice first (sliceTextShapeRequest), so the probe takes the slice's own
 * state. A probe standing in for a whole segment (line-metric, decoration,
 * emphasis-mark and kashida probes after the line split,
 * language-parts.ts) takes its first unit's: every unit of such a segment
 * shapes through the same faces and the same applied Canvas language; the
 * raw regional inputs of its later ranges (which select a face only for Han
 * text, and a slot only for hinted text where w:eastAsia is Chinese or not)
 * are not read for the generated text, which stands for the segment as one. */
export function textShapeRequestAtStart(request: Readonly<TextShapeRequest>): Readonly<TextShapeRequest> {
  const ranges = request.languageRanges;
  if (!ranges) return request;
  const offset = request.substituteContext?.offset ?? 0;
  const { end: _end, ...fields } = ranges[languageRangeIndex(ranges, offset)]!;
  const pin = request.canvasLanguagePin;
  return {
    ...request,
    language: undefined, complexScriptLanguage: undefined, canvasEastAsiaLanguage: undefined,
    scriptClassLanguage: undefined, ...fields,
    eastAsiaLanguage: fields.eastAsiaLanguage,
    languageRanges: undefined,
    ...(pin?.parts ? { canvasLanguagePin: { group: pin.group, route: pin.route, lang: canvasLanguagePinAt(pin, offset) } } : {}),
  };
}

export { canvasLanguageTag };

/** The §17.3.2.20 w:lang attribute that governs text of one §17.3.2.26 font
 * slot: the same classification that selects the slot's face selects its
 * language ({@link canvasLanguageTag}). A request whose source resolved one
 * language for all its text ({@link TextShapeRequest.scriptClassLanguage})
 * names that language for every slot, independently of the slot table. */
export function scriptSlotLanguage(
  request: Readonly<Pick<TextShapeRequest, 'language' | 'eastAsiaLanguage' | 'complexScriptLanguage'
    | 'canvasEastAsiaLanguage' | 'scriptClassLanguage'>>,
  slot: FontScriptSlot,
): string | undefined {
  if (request.scriptClassLanguage !== undefined) return canvasLanguageTag(request.scriptClassLanguage);
  return canvasLanguageTag(slot === 'eastAsia'
    ? request.canvasEastAsiaLanguage !== undefined ? request.canvasEastAsiaLanguage ?? undefined : request.eastAsiaLanguage
    : slot === 'complexScript' ? request.complexScriptLanguage : request.language);
}

export interface TextFontResolveRequest {
  /** Text covered by this request. Language-selected regional fallback applies
   * only when the text actually contains Han; it must not capture Latin glyphs. */
  readonly text?: string;
  readonly eastAsiaLanguage?: string;
  readonly fonts: TextFontSlots;
  readonly themeFonts?: TextFontSlots;
  readonly themeFontPresence?: TextFontSlotPresence;
  readonly slot: FontScriptSlot;
  readonly weight?: number;
  readonly style?: FontStyle;
  readonly genericFamily?: 'serif' | 'sans-serif' | 'monospace';
  /** Carried decision whether a script-scoped substitute covers this text,
   * made by the shaper with the shared per-cluster scope rule. When omitted,
   * the same rule judges `text` as a whole. */
  readonly substituteScope?: boolean;
}

export interface GlyphMeasureRequest {
  readonly baseDirection?: NativeBaseDirection;
  readonly text: string;
  readonly fontRoute: CanvasFontRoute;
  readonly fontSizePt: number;
  readonly weight: number;
  readonly style: FontStyle;
  readonly letterSpacingPt: number;
  readonly kerning?: boolean;
}

export interface GlyphMeasurement {
  /** Honored acquisition receipt; request presence alone is not proof. */
  readonly nativeBaseDirection?: NativeBaseDirection;
  /** May be negative when authored character spacing intentionally overlaps glyphs. */
  readonly advancePt: number;
  readonly ascentPt: number;
  readonly descentPt: number;
  /** Tight glyph ink relative to the run origin and alphabetic baseline.
   * Unlike advance/ascent/descent, this can describe ink from a zero-advance
   * combining mark and excludes the font's reserved ascender/descender space. */
  readonly inkBounds?: GlyphInkBounds;
  /** True only when the horizontal ink edges came from the measurement backend
   * rather than an advance-width fallback. */
  readonly horizontalInkBoundsAreTight?: boolean;
}

export interface GlyphInkBounds {
  readonly xMinPt: number;
  readonly xMaxPt: number;
  readonly ascentPt: number;
  readonly descentPt: number;
}

export interface GlyphMeasurer {
  readonly fingerprint: string;
  measure(request: Readonly<GlyphMeasureRequest>): GlyphMeasurement;
  /** Semantic opt-in BEFORE any directed call. A mismatched/missing receipt
   * is a contract error, never a retry through a stateful ordinary provider. */
  measureDirected?(request: Readonly<GlyphMeasureRequest & { baseDirection: NativeBaseDirection }>): GlyphMeasurement;
  /** The measured average character width (core weightedAverageCharWidth,
   * the OS/2 xAvgCharWidth definition) of the face that paints `fontRoute`
   * in the tuple, as a fraction of the em. Absent or unmeasurable: none. */
  averageCharWidthRatio?(request: Readonly<AverageCharWidthRequest>): number | undefined;
  /** True only when NAMED families of the route (before any generic) draw
   * every grapheme of `text` (core createNamedFamilyOracle). Absent or unable
   * to judge → false. */
  namedFamiliesDraw?(request: Readonly<NamedFamilyDrawRequest>): boolean;
}

/** Text drawn by one Canvas route in one weight/style tuple. */
export interface NamedFamilyDrawRequest {
  readonly text: string;
  readonly fontRoute: CanvasFontRoute;
  readonly weight: number;
  readonly style: FontStyle;
}

/** One Canvas route in one weight/style tuple. */
export interface AverageCharWidthRequest {
  readonly fontRoute: CanvasFontRoute;
  readonly weight: number;
  readonly style: FontStyle;
}

export interface TextShapeSpan extends GlyphMeasurement {
  /** Original ECMA-376 rFonts facts within one physical shape unit. These
   * carry no competing advance or ink authority. */
  readonly semanticSlotSpans?: readonly Readonly<{
    start: number; end: number; script: FontScriptSlot; font: FontResolution;
  }>[];
  /** Run-context substitute decision: true selects the scoped face, false
   * retains exclusion. Absence means this request has no scoped substitute. */
  readonly substituteScope?: boolean;
  readonly text: string;
  readonly start: number;
  readonly end: number;
  readonly script: FontScriptSlot;
  /** False when this scalar span continues the preceding grapheme cluster. */
  readonly breakBefore: boolean;
  readonly font: FontResolution;
  /** The route the span was measured through and is painted through. It
   * carries the span's language ({@link CanvasFontRoute.lang}) when a
   * §17.3.2.20 language was admitted; `font.route` is the same route without
   * one (the identity of the resolved faces and their line metrics). */
  readonly fontRoute: CanvasFontRoute;
  /** The resolution whose route's first available face paints this span's
   * clusters, when it differs from {@link font} (see lineBoxFaces in
   * createTextLayoutService): the span's line box ({@link lineBox} and the
   * selected line metric) comes from it, while advances, ink and paint keep
   * `font`. A span drawn by several faces carries none; its lineBox is then
   * the union of their boxes. */
  readonly lineBoxFont?: FontResolution;
  /** The font box of the faces that paint the span, when they differ from
   * the paint route's first face. Only line layout reads it (see
   * {@link textShapeLineBox}); ascentPt/descentPt stay the paint route's
   * measurement, which paint-space consumers (VML text path source
   * rectangle, tate-chu-yoko compression, highlight and ruby boxes) keep. */
  readonly lineBox?: Readonly<{ ascentPt: number; descentPt: number }>;
}

export interface TextShapeResult extends GlyphMeasurement {
  readonly spans: readonly TextShapeSpan[];
  /** UTF-16 offsets at which line splitting may legally separate graphemes. */
  readonly graphemeBoundaries: readonly number[];
  /** Contextually measured source clusters, relative to the shaped request.
   * For clusterGeometry:'spaces' these are scalar space ranges; the caller
   * must preserve grapheme-safe cuts when allocating their advances. */
  readonly clusters?: readonly Readonly<{
    range: Readonly<{ start: number; end: number }>;
    offsetPt: number;
    advancePt: number;
  }>[];
  readonly diagnostics: readonly LayoutDiagnostic[];
  /** The line box of the shaped text, when a span's differs from its paint
   * measurement ({@link TextShapeSpan.lineBox}): the maximum over spans of
   * each span's line box, or its paint box where it has none. */
  readonly lineBox?: Readonly<{ ascentPt: number; descentPt: number }>;
}

/** The ascent and descent a line reserves for shaped text: the faces that
 * paint it, which can differ from the paint route's first face
 * ({@link TextShapeSpan.lineBox}). Paint-space geometry keeps the shape's own
 * ascentPt/descentPt. */
export function textShapeLineBox(shape: Pick<TextShapeResult, 'ascentPt' | 'descentPt' | 'lineBox'>):
  Readonly<{ ascentPt: number; descentPt: number }> {
  return shape.lineBox ?? shape;
}

/** Native font authority acquires glyph contours before layout paint. The
 * numerical outline precision is in final point space, independent of DPR. */
export interface GlyphContourRequest {
  readonly baseDirection?: NativeBaseDirection;
  readonly spans: readonly Readonly<{ text: string; advancePt: number; fontRoute: CanvasFontRoute; font: Pick<FontResolution, 'weight' | 'style'> }>[];
  readonly fontSizePt: number;
  readonly ink: Readonly<{ xMinPt: number; xMaxPt: number; ascentPt: number; descentPt: number }>;
  readonly maximumScale: number;
  readonly maximumWork: number;
}

/** Exact already-acquired operation painted after an RTL ASCII suffix trim.
 * This is producer-owned source geometry, not an inferred parent translation. */
export interface NativeVisiblePrefixAuthority {
  readonly endUTF16: number;
  readonly request: Readonly<GlyphMeasureRequest>;
  readonly measurement: Readonly<GlyphMeasurement & {
    nativeBaseDirection: 'rtl'; horizontalInkBoundsAreTight: true; inkBounds: GlyphInkBounds;
  }>;
}
export interface ProjectableNativeUnitResult {
  readonly shape: TextShapeResult;
  readonly visiblePrefix?: NativeVisiblePrefixAuthority;
}

/** Validate the actual operation that will paint the visible prefix. Never
 * derive its ink from parent advance/SPACE subtraction or an advance fallback. */
export function nativeVisiblePrefixMatches(
  request: Readonly<TextShapeRequest>, shape: TextShapeResult,
  prefix: NativeVisiblePrefixAuthority | undefined,
): boolean {
  if (!prefix || request.baseDirection !== 'rtl' || !request.text.endsWith(' ')
    || shape.spans.length !== 1) return false;
  const span = shape.spans[0]!;
  if (prefix.measurement.nativeBaseDirection !== 'rtl' || prefix.request.baseDirection !== 'rtl') {
    throw new TypeError('Visible native prefix receipt mismatch');
  }
  const probe = prefix.request, ink = prefix.measurement.inkBounds;
  return prefix.endUTF16 === request.text.replace(/ +$/u, '').length
    && probe.text === request.text.slice(0, prefix.endUTF16)
    && probe.fontRoute.fingerprint === span.fontRoute.fingerprint
    && probe.fontRoute.familyList === span.fontRoute.familyList && probe.fontRoute.scope === span.fontRoute.scope
    && probe.fontSizePt === request.fontSizePt && probe.weight === span.font.weight && probe.style === span.font.style
    && probe.letterSpacingPt === (request.letterSpacingPt ?? 0)
    && probe.kerning === (wordArabicTextKerned(span.text) ? true : request.kerning)
    && prefix.measurement.horizontalInkBoundsAreTight === true && !!ink
    && Object.values(ink).every(Number.isFinite)
    && Number.isFinite(prefix.measurement.advancePt) && prefix.measurement.advancePt >= 0
    && prefix.measurement.advancePt <= shape.advancePt
    && Number.isFinite(prefix.measurement.ascentPt) && Number.isFinite(prefix.measurement.descentPt);
}

export interface ContextualAdvanceBatchItem {
  readonly request: Readonly<TextShapeRequest>;
  readonly ranges: readonly Readonly<{ start: number; end: number }>[];
  /** Preflighted caller-owned optional short-shape/proof metadata work. */
  readonly additionalWorkUtf16?: number;
}
export interface ContextualAdvanceReceipt {
  readonly shape: TextShapeResult;
  readonly clusters: NonNullable<TextShapeResult['clusters']>;
}

export interface TextLayoutService {
  readonly fingerprint: string;
  /** Optional bounded original-source prefix receipts. Unknown providers must
   * decline before calls; these uncached receipts are not published geometry. */
  acquireContextualAdvances?(batch: readonly ContextualAdvanceBatchItem[]): readonly ContextualAdvanceReceipt[] | undefined;
  /** Geometry keyed by a resolved resource identity. This is the authoritative
   * metric snapshot used by layout. */
  readonly fontMetrics?: Readonly<Record<string, Readonly<ResolvedFontMetric>>>;
  /** @deprecated Compatibility alias for {@link fontMetrics}. */
  readonly localMetrics: Readonly<Record<string, Readonly<ResolvedFontMetric>>>;
  /** Producer grid line boxes (TextLayoutServiceInput.plainLineBoxes). */
  readonly plainLineBoxes?: boolean;
  /** Producer unsnapped line boxes (TextLayoutServiceInput.libreOfficeLineBoxes). */
  readonly libreOfficeLineBoxes?: boolean;
  /** TextLayoutServiceInput.libreOfficeMsWordGridMetrics. */
  readonly libreOfficeMsWordGridMetrics?: boolean;
  /** With `libreOfficeLineBoxes`: AddExternalLeading off, no line gap. */
  readonly libreOfficeNoExternalLeading?: boolean;
  resolve(request: Readonly<TextFontResolveRequest>): FontResolution;
  shape(request: Readonly<TextShapeRequest>): TextShapeResult;
  /** Available only when measurement and every installed auxiliary explicitly
   * support direction. No source-unit splitting or DOCX admission is implied. */
  shapeDirected?(request: Readonly<TextShapeRequest & { baseDirection: NativeBaseDirection }>): TextShapeResult;
  /** Semantic producer opt-in beyond honoring a base: acquire one temporary
   * complete source bundle with projectable ASCII SPACE pens. Its semantic
   * behavior is covered by the service's stable fingerprint. Missing methods
   * decline before calls; undefined leaves the ordinary packet untouched. */
  acquireProjectableNativeUnits?(requests: readonly Readonly<TextShapeRequest & { baseDirection: NativeBaseDirection }>[]): readonly ProjectableNativeUnitResult[] | undefined;
  glyphContours?(request: GlyphContourRequest): readonly (readonly Readonly<{x: number; y: number}>[])[] | undefined;
  /** Per-source script-substitute proof, when configured. A mixed scope stays
   * a semantic face-selection boundary; plain runs return no scope key. */
  sourceScopeKey?(request: Readonly<TextShapeRequest>): string | undefined;
  /** Cached {@link GlyphMeasurer.averageCharWidthRatio} of the face a
   * resolution paints with (its route and tuple). */
  averageCharWidthRatio?(font: Readonly<Pick<FontResolution, 'route' | 'weight' | 'style'>>): number | undefined;
  /** {@link GlyphMeasurer.namedFamiliesDraw} of this service's measurer:
   * generated text that joins an acquired piece (a justification kashida)
   * must pass it before it may shape through that piece's route language. */
  namedFamiliesDraw?(request: Readonly<NamedFamilyDrawRequest>): boolean;
  /** Symbol-encoded text (core symbol-font.ts) as the faces this service
   * selects draw it: each scalar takes its §17.3.2.26 slot, exactly as
   * {@link shape} does, and only a symbol-font slot family is judged (see
   * {@link TextLayoutServiceInput.symbolText}). */
  symbolText?(request: Readonly<SymbolTextRequest>): readonly SymbolTextSegment[];
  /** Whether the font {@link shape} selects for `character` under
   * `request`'s slots is a symbol font whose face draws it as a symbol code
   * (core symbol-face.ts). Undefined: not judged. */
  symbolDraws?(request: Readonly<Omit<SymbolTextRequest, 'text'>>, character: string): boolean | undefined;
  /** Whether the fonts {@link shape} selects for the characters of `text`
   * under `request`'s slots paint them in the text colour: false when one
   * is painted in its own colours, undefined when one is inconclusive. */
  symbolMonochrome?(request: Readonly<Omit<SymbolTextRequest, 'text'>>, text: string): boolean | undefined;
  /** The authored family of the §17.3.2.26 slot that {@link shape} selects
   * for `character` under `request`'s slots. */
  scalarFamily?(request: Readonly<Omit<SymbolTextRequest, 'text'>>, character: string): string | null | undefined;
}

export type SymbolTextRequest = Pick<TextShapeRequest,
  'text' | 'fonts' | 'themeFonts' | 'themeFontPresence' | 'complexScript' | 'fontHint' | 'eastAsiaLanguage' | 'eastAsiaFontCharset'>
  & { readonly weight: number; readonly style: FontStyle };

export interface TextLayoutServiceInput {
  readonly fonts: FontResolver;
  readonly measurer: GlyphMeasurer;
  /** Internal native producer implementation, never inferred from a custom
   * measurer's identity or measureDirected presence. */
  readonly acquireProjectableNativeUnits?: (
    requests: readonly Readonly<TextShapeRequest & { baseDirection: NativeBaseDirection }>[],
    acquire: (request: Readonly<TextShapeRequest & { baseDirection: NativeBaseDirection }>) => ProjectableNativeUnitResult,
  ) => readonly ProjectableNativeUnitResult[] | undefined;
  readonly glyphContours?: TextLayoutService['glyphContours'];
  readonly glyphContoursSupportDirection?: true;
  readonly glyphContourFingerprint?: string;
  readonly cjkFallback?: CjkLang;
  readonly fontMetrics?: Readonly<Record<string, Readonly<ResolvedFontMetric>>>;
  /** Exact local aliases also participate in resolution; retained separately
   * from resource-only metrics so an embedded face is never mislabeled local. */
  readonly localMetrics?: Readonly<Record<string, Readonly<ResolvedFontMetric>>>;
  readonly eastAsiaFontCharsets?: Readonly<Record<string, string>>;
  readonly genericFamilies?: Readonly<Record<string, 'serif' | 'sans-serif' | 'monospace'>>;
  /** Judge symbol-encoded text against the resolved font (production: the
   * core oracle, asked in the measuring context). Absent: the face
   * cannot be judged and the 0.89 subset converts. Its decisions depend only
   * on this service's resources and context, like measured advances. */
  readonly symbolText?: (
    text: string, family: string, resolution: FontResolution,
    /** The route converted text paints with: every authored slot cleared,
     * the scalar's own slot and the run's weight/style (segment-builder). */
    convertedRoute: (converted: string) => FontResolution,
    /** Whether the F0-shifted form of a kept bare code would be shaped in
     * the font the code was judged in (core SymbolTextOptions.keepsShifted). */
    keepsShifted?: (shifted: string) => boolean,
  ) => readonly SymbolTextSegment[];
  /** Whether the resolved font draws one authored symbol code as its own
   * symbol glyph; undefined when it cannot be judged. */
  readonly symbolDraws?: (code: string, resolution: FontResolution) => boolean | undefined;
  /** Whether the resolved font paints `text` in the text colour (never a
   * colour glyph); undefined when inconclusive. */
  readonly symbolMonochrome?: (text: string, resolution: FontResolution) => boolean | undefined;
  /** Producer line boxes (never OOXML): lines snapped to an active line
   * grid count grid cells from each catalogued face's own hhea box, without
   * Word's Far East 1.3 x usWin projection, as LibreOffice does. */
  readonly plainLineBoxes?: boolean;
  /** Producer line boxes (never OOXML): lines not snapped to a line grid
   * take each face's own normal line with its line gap below the baseline
   * (LIBREOFFICE_FONT_LINE_BOX), and a proportional line may let its extra
   * space hang below a page bottom (LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT). */
  readonly libreOfficeLineBoxes?: boolean;
  /** With `libreOfficeLineBoxes`: lines in a Far East face keep Word's
   * projection (LibreOffice's MsWordCompGridMetrics). */
  readonly libreOfficeMsWordGridMetrics?: boolean;
  /** With `libreOfficeLineBoxes`: AddExternalLeading off, no line gap. */
  readonly libreOfficeNoExternalLeading?: boolean;
}

/** Generic tail for an authored DOCX face from its fontTable family/pitch
 * records (§17.8.3.10/§17.8.3.13/§17.8.3.14, core genericClassFromFontData). A face
 * the table does not classify takes sans-serif whatever its name. */
export function classifyDocxFontGeneric(
  family: string | null | undefined,
  fontFamilyClasses: Readonly<Record<string, string>> = {},
  fontFamilyPitches: Readonly<Record<string, string>> = {},
  fontFamilyPanoses: Readonly<Record<string, string>> = {},
): 'serif' | 'sans-serif' | 'monospace' {
  if (!family) return 'sans-serif';
  // fontTable maps are keyed by document face names: read own entries only.
  // §17.8.3.10/14 family and pitch first; §17.8.3.13 PANOSE fills the gap.
  return cssGenericFamily(genericClassFromFontData({
    familyClass: ownValue(fontFamilyClasses, family),
    pitch: ownValue(fontFamilyPitches, family),
    panose: ownValue(fontFamilyPanoses, family),
  }));
}

/** Consumer choice at the §17.3.2.26 boundary where no font slot resolves.
 * Keep the established East Asian fallback stable; Word-produced evidence for
 * this change covers Latin and complex-script text only. */
function defaultGenericForSlot(
  slot: FontScriptSlot,
): 'serif' | 'sans-serif' {
  return slot === 'eastAsia' ? 'sans-serif' : 'serif';
}

const FONT_METRIC_SNAPSHOT = Symbol('docx.fontMetricSnapshot');
type FontMetricSnapshot = Readonly<Record<string, Readonly<ResolvedFontMetric>>> & {
  readonly [FONT_METRIC_SNAPSHOT]: true;
};

function snapshotUnicodeRanges(
  ranges: readonly (readonly [number, number])[],
): readonly (readonly [number, number])[] {
  if (ranges.length > 32_768) throw new RangeError('Font cmap coverage has too many ranges');
  const sorted = ranges.map(([start, end]) => {
    if (!Number.isInteger(start) || !Number.isInteger(end)
      || start < 0 || end > 0x10ffff || start > end) {
      throw new RangeError('Font cmap coverage contains an invalid range');
    }
    return [start, end] as const;
  }).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const merged: Array<readonly [number, number]> = [];
  for (const [start, end] of sorted) {
    const last = merged[merged.length - 1];
    if (last && start <= last[1] + 1) {
      merged[merged.length - 1] = [last[0], Math.max(last[1], end)];
    } else {
      merged.push([start, end]);
    }
  }
  return Object.freeze(merged.map((range) => Object.freeze(range)));
}

/** Copy successful face routes once at the document boundary. The brand lets
 * downstream services share the same deeply frozen object without retaining
 * caller-owned mutable records. */
export function snapshotFontMetrics(
  input: Readonly<Record<string, Readonly<ResolvedFontMetric>>> = {},
): Readonly<Record<string, Readonly<ResolvedFontMetric>>> {
  if ((input as Partial<FontMetricSnapshot>)[FONT_METRIC_SNAPSHOT]) return input;
  const entries = Object.entries(input)
    .map(([key, metric]) => {
      if (!metric.family?.trim()) throw new TypeError(`Font metric ${key} requires a family`);
      if (metric.lineHeightRatio !== undefined
        && (!Number.isFinite(metric.lineHeightRatio) || metric.lineHeightRatio < 0)) {
        throw new RangeError(`Font metric ${key} lineHeightRatio must be finite and non-negative`);
      }
      if (metric.designAscentRatio !== undefined
        && (!Number.isFinite(metric.designAscentRatio) || metric.designAscentRatio < 0)) {
        throw new RangeError(`Font metric ${key} designAscentRatio must be finite and non-negative`);
      }
      if (metric.designDescentRatio !== undefined
        && (!Number.isFinite(metric.designDescentRatio) || metric.designDescentRatio < 0)) {
        throw new RangeError(`Font metric ${key} designDescentRatio must be finite and non-negative`);
      }
      // The face's own normal line (LIBREOFFICE_FONT_LINE_BOX) is optional
      // projection input: an invalid triple is dropped, never fatal.
      const normalLine = [metric.normalAscentRatio, metric.normalDescentRatio, metric.normalLineGapRatio];
      const keepsNormalLine = normalLine.every((value) => value !== undefined && Number.isFinite(value))
        && metric.normalAscentRatio! >= 0 && metric.normalDescentRatio! >= 0
        && metric.normalAscentRatio! + metric.normalDescentRatio! > 0;
      if (metric.eastAsianLineHeightRatio !== undefined
        && (!Number.isFinite(metric.eastAsianLineHeightRatio) || metric.eastAsianLineHeightRatio < 0)) {
        throw new RangeError(`Font metric ${key} eastAsianLineHeightRatio must be finite and non-negative`);
      }
      if (metric.fontBoxRatio !== undefined
        && (!Number.isFinite(metric.fontBoxRatio) || metric.fontBoxRatio <= 0)) {
        throw new RangeError(`Font metric ${key} fontBoxRatio must be finite and positive`);
      }
      if (metric.averageCharWidthRatio !== undefined
        && (!Number.isFinite(metric.averageCharWidthRatio) || metric.averageCharWidthRatio <= 0)) {
        throw new RangeError(`Font metric ${key} averageCharWidthRatio must be finite and positive`);
      }
      if (metric.weight !== undefined
        && (!Number.isFinite(metric.weight) || metric.weight < 1 || metric.weight > 1000)) {
        throw new RangeError(`Font metric ${key} weight must be finite and between 1 and 1000`);
      }
      const other = metric.otherClassLine;
      const otherClassLine = other && typeof other.farEastCodePage === 'boolean'
        && [other.lineHeightRatio, other.designAscentRatio, other.designDescentRatio]
          .every((value) => Number.isFinite(value) && value >= 0)
        ? Object.freeze({
          farEastCodePage: other.farEastCodePage,
          lineHeightRatio: other.lineHeightRatio,
          designAscentRatio: other.designAscentRatio,
          designDescentRatio: other.designDescentRatio,
        }) : undefined;
      const copy: ResolvedFontMetric = {
        family: metric.family,
        ...(metric.requiresGlyphCoverage === undefined ? {} : { requiresGlyphCoverage: metric.requiresGlyphCoverage }),
        ...(metric.nativeRoutePrimaryFamily === undefined ? {} : { nativeRoutePrimaryFamily: metric.nativeRoutePrimaryFamily }),
        ...(metric.farEastCodePage === undefined ? {} : { farEastCodePage: metric.farEastCodePage }),
        ...(metric.lineHeightRatio === undefined ? {} : { lineHeightRatio: metric.lineHeightRatio }),
        ...(metric.designAscentRatio === undefined ? {} : { designAscentRatio: metric.designAscentRatio }),
        ...(metric.designDescentRatio === undefined ? {} : { designDescentRatio: metric.designDescentRatio }),
        // The face's own normal line (LIBREOFFICE_FONT_LINE_BOX), kept only
        // whole: the three values project together.
        ...(metric.wordLineHeightRatio !== undefined && metric.wordAscentRatio !== undefined
          && metric.wordDescentRatio !== undefined
          && [metric.wordLineHeightRatio, metric.wordAscentRatio, metric.wordDescentRatio]
            .every((value) => Number.isFinite(value) && value >= 0) ? {
            wordLineHeightRatio: metric.wordLineHeightRatio,
            wordAscentRatio: metric.wordAscentRatio,
            wordDescentRatio: metric.wordDescentRatio,
          } : {}),
        ...(keepsNormalLine ? {
            normalAscentRatio: metric.normalAscentRatio,
            normalDescentRatio: metric.normalDescentRatio,
            normalLineGapRatio: metric.normalLineGapRatio,
          } : {}),
        ...(metric.eastAsianLineHeightRatio === undefined
          ? {}
          : { eastAsianLineHeightRatio: metric.eastAsianLineHeightRatio }),
        // The other class's line, kept only whole and valid.
        ...(otherClassLine ? { otherClassLine } : {}),
        ...(metric.fontBoxRatio === undefined ? {} : { fontBoxRatio: metric.fontBoxRatio }),
        ...(metric.averageCharWidthRatio === undefined
          ? {}
          : { averageCharWidthRatio: metric.averageCharWidthRatio }),
        ...(metric.unicodeRanges === undefined
          ? {}
          : { unicodeRanges: snapshotUnicodeRanges(metric.unicodeRanges) }),
        ...(metric.requestedFamily === undefined ? {} : { requestedFamily: metric.requestedFamily }),
        ...(metric.weight === undefined ? {} : { weight: metric.weight }),
        ...(metric.style === undefined ? {} : { style: metric.style }),
        ...(metric.sourceIdentity === undefined ? {} : { sourceIdentity: metric.sourceIdentity }),
        ...(metric.synthesized === undefined ? {} : { synthesized: metric.synthesized }),
      };
      return [normalizeFontMetricFamily(key), Object.freeze(copy)] as const;
    })
    .sort(([a], [b]) => a.localeCompare(b));
  const snapshot = Object.fromEntries(entries) as FontMetricSnapshot;
  Object.defineProperty(snapshot, FONT_METRIC_SNAPSHOT, { value: true });
  return Object.freeze(snapshot);
}

const LATIN1_EAST_ASIA = new Set([
  0x00a1, 0x00a4, 0x00a7, 0x00a8, 0x00aa, 0x00ad, 0x00af,
  0x00b0, 0x00b1, 0x00b2, 0x00b3, 0x00b4, 0x00b6, 0x00b7,
  0x00b8, 0x00b9, 0x00ba, 0x00bc, 0x00bd, 0x00be, 0x00bf, 0x00d7, 0x00f7,
]);
const LATIN1_CHINESE_EAST_ASIA = new Set([
  0x00e0, 0x00e1, 0x00e8, 0x00e9, 0x00ea, 0x00ec, 0x00ed,
  0x00f2, 0x00f3, 0x00f9, 0x00fa, 0x00fc,
]);

const SCOPE_NEUTRAL_SCALAR = /^[\s\p{Cf}\p{M}]$/u;
/** Recent run contexts whose substitute scope is retained (one per run). */
const SCOPE_CACHE_LIMIT = 64;
const SCOPE_CONFIGURATIONS_PER_RUN = 8;
const SCOPE_SLOTS = ['ascii', 'highAnsi', 'eastAsia', 'complexScript'] as const;
/** Tagged piece texts whose face facts a text service retains (see
 * pieceFaceFacts). */
const PIECE_HAN_FACTS_LIMIT = 64;

/**
 * The script fallbacks a route moves ahead of its generic family (core
 * fallbackFamilyList). The CJK faces follow the §17.3.2.26 font slot of
 * the text a route paints, the script segment DOCX already routes by: East
 * Asian text (Han, Kana, Hangul and their punctuation) reaches the library
 * CJK faces before a browser's generic family can paint it with a host face,
 * while Latin text (ascii, hAnsi) of the same run keeps them after the
 * generic, so a host's CJK face never draws or sizes it (docx-034). A slot is
 * a fact of each scalar, so every fragment, wrapped line and native unit of a
 * text selects the same route for the same scalars.
 * The faces of the other scripts (Arabic, Hebrew, Thai, Devanagari) follow
 * the scripts of the whole text sequence (complexScripts in shape): §17.3.2.26
 * routes Arabic and Hebrew text to the ascii slot unless the run is complex
 * script, so the slot cannot separate them from Latin text, and every
 * fragment of the sequence must share the route its native units take.
 */
const slotFallbackScripts = (
  slot: FontScriptSlot,
  complexScripts: readonly FallbackScript[],
): readonly FallbackScript[] =>
  slot === 'eastAsia' ? EAST_ASIAN_FALLBACK_SCRIPTS : complexScripts;
const EAST_ASIAN_FALLBACK_SCRIPTS: readonly FallbackScript[] = Object.freeze(['cjk']);
/** A grapheme cluster that draws no ink: white space, controls and default
 * ignorable characters (lineBoxFaces). */
const INKLESS_CLUSTER = /^[\p{White_Space}\p{Cc}\p{Default_Ignorable_Code_Point}]+$/u;
/** The complex script fallbacks of a text: its scripts other than CJK. */
const complexFallbackScriptsOf = (text: string): readonly FallbackScript[] =>
  fallbackScriptsOf(text).filter((script) => script !== 'cjk');

/** What a face resolution reads from the text it paints: its Han presence
 * (the CJK fallback and the language-selected regional list) and its complex
 * scripts (the library faces a complex script route promotes). */
type FaceFacts = Readonly<{ han: boolean; complexScripts: readonly FallbackScript[] }>;
const faceFactsOf = (text: string): FaceFacts =>
  ({ han: containsHanScript(text), complexScripts: complexFallbackScriptsOf(text) });


/** Two resolutions select the same registered face: the same resource,
 * weight, style and source. Native and generic routes name no resource, so
 * Canvas's eventual choice is unknown and they never compare equal. */
function sameEffectiveFace(a: FontResolution, b: FontResolution): boolean {
  if (a === b) return true;
  if (a.source === 'native' || a.source === 'generic') return false;
  return a.source === b.source && a.resolvedFamily === b.resolvedFamily
    && a.resourceIdentity === b.resourceIdentity && a.weight === b.weight && a.style === b.style;
}

/** The one fact of a w:eastAsia value §17.3.2.26 slot classification reads
 * (scriptSlot): whether it names Chinese. */
function isChineseLanguage(eastAsiaLanguage: string | undefined): boolean {
  return eastAsiaLanguage?.split(/[-_]/, 1)[0]?.toLowerCase() === 'zh';
}
const CHINESE_CHARSET = /^(?:86|88)$/i;
const chineseRangesKeys = new WeakMap<readonly TextShapeLanguageRange[], string>();
let chineseRangesOrdinal = 0;
/** A short identity of the language ranges of a run context for the
 * classification they give its scalars: one per ranges array (a sequence
 * has one per slot kind), so a key never spells the ranges out. Ranges with
 * no Chinese w:eastAsia classify as a context without them. */
function chineseRangesKey(ranges: readonly TextShapeLanguageRange[]): string | false {
  let key = chineseRangesKeys.get(ranges);
  if (key === undefined) {
    key = ranges.some(range => isChineseLanguage(range.eastAsiaLanguage)) ? `r${chineseRangesOrdinal += 1}` : '';
    chineseRangesKeys.set(ranges, key);
  }
  return key || false;
}

function scriptSlot(
  codePoint: number,
  forceComplex: boolean,
  hint: TextShapeRequest['fontHint'],
  eastAsiaLanguage: string | undefined,
  eastAsiaFontCharset: string | undefined,
): FontScriptSlot {
  const hintedEastAsia = hint === 'eastAsia';
  const chinese = eastAsiaLanguage !== undefined && isChineseLanguage(eastAsiaLanguage);
  const chineseCharset = CHINESE_CHARSET.test(eastAsiaFontCharset?.trim() ?? '');
  let tableSlot: Exclude<FontScriptSlot, 'complexScript'> = 'highAnsi';
  // ECMA-376 §17.3.2.26 assigns the Hebrew/Arabic-family ranges to the ASCII
  // slot unless the run is explicitly complex-script (`w:cs` / `w:rtl`). They
  // must not fall through to highAnsi merely because their scalar is > 0x7f.
  if (codePoint <= 0x007f) tableSlot = 'ascii';
  else if (codePoint <= 0x00ff) {
    tableSlot = hintedEastAsia && (
      LATIN1_EAST_ASIA.has(codePoint)
      || (chinese && LATIN1_CHINESE_EAST_ASIA.has(codePoint))
    ) ? 'eastAsia' : 'highAnsi';
  } else if (codePoint >= 0x0100 && codePoint <= 0x02af) {
    tableSlot = hintedEastAsia && (chinese || chineseCharset) ? 'eastAsia' : 'highAnsi';
  } else if (
    (codePoint >= 0x02b0 && codePoint <= 0x02ff)
    || (codePoint >= 0x0300 && codePoint <= 0x036f)
    || (codePoint >= 0x0370 && codePoint <= 0x03cf)
    || (codePoint >= 0x0400 && codePoint <= 0x04ff)
  ) {
    tableSlot = hintedEastAsia ? 'eastAsia' : 'highAnsi';
  } else if (
    (codePoint >= 0x0590 && codePoint <= 0x07bf)
    || (codePoint >= 0xfb1d && codePoint <= 0xfdff)
    || (codePoint >= 0xfe70 && codePoint <= 0xfefe)
  ) tableSlot = 'ascii';
  else if (
    (codePoint >= 0x1100 && codePoint <= 0x11ff)
    || (codePoint >= 0x2e80 && codePoint <= 0x2eff)
    || (codePoint >= 0x2f00 && codePoint <= 0x2fdf)
    || (codePoint >= 0x2ff0 && codePoint <= 0x318f)
    || (codePoint >= 0x3190 && codePoint <= 0x319f)
    || (codePoint >= 0x3200 && codePoint <= 0x4dbf)
    || (codePoint >= 0x4e00 && codePoint <= 0x9faf)
    || (codePoint >= 0xa000 && codePoint <= 0xa48f)
    || (codePoint >= 0xa490 && codePoint <= 0xa4cf)
    || (codePoint >= 0xac00 && codePoint <= 0xd7af)
    || (codePoint >= 0xf900 && codePoint <= 0xfaff)
    || (codePoint >= 0xfe30 && codePoint <= 0xfe4f)
    || (codePoint >= 0xfe50 && codePoint <= 0xfe6f)
    || (codePoint >= 0xff00 && codePoint <= 0xffef)
    // The normative table is expressed over UTF-16 code units and assigns the
    // complete high/high-private/low-surrogate ranges to eastAsia. This shaper
    // iterates Unicode scalars, so every supplementary scalar projects through
    // one listed surrogate pair and is therefore equivalent to eastAsia.
    || (codePoint >= 0x10000 && codePoint <= 0x10ffff)
  ) tableSlot = 'eastAsia';
  else if (codePoint >= 0x1e00 && codePoint <= 0x1eff) {
    tableSlot = hintedEastAsia && chinese ? 'eastAsia' : 'highAnsi';
  } else if (
    // §17.3.2.26 General Punctuation: U+2014 follows hint, not language
    // alone. Omitted/default hint selects highAnsi; eastAsia selects eastAsia.
    (codePoint >= 0x2000 && codePoint <= 0x27bf)
    || (codePoint >= 0xe000 && codePoint <= 0xf8ff)
    || (codePoint >= 0xfb00 && codePoint <= 0xfb1c)
  ) tableSlot = hintedEastAsia ? 'eastAsia' : 'highAnsi';

  // §17.3.2.26 step 2: an eastAsia table result is protected from w:cs/w:rtl
  // only when rFonts@hint explicitly selects eastAsia. Otherwise cs wins.
  if (tableSlot === 'eastAsia' && hintedEastAsia) return tableSlot;
  if (forceComplex) return 'complexScript';
  return tableSlot;
}

/** ECMA-376 §17.3.2.26 slot family: a present theme reference (even one that
 * resolved to no name) governs its slot, then the direct slot, then the ascii
 * theme/direct fallback. Exported so resource preloading requests exactly the
 * families this shaper will ask the font resolver for. */
export function requestedFamily(
  request: Readonly<Pick<TextShapeRequest, 'fonts' | 'themeFonts' | 'themeFontPresence'>>,
  slot: FontScriptSlot,
): string | null | undefined {
  const selectedThemePresent = request.themeFontPresence?.[slot]
    ?? request.themeFonts?.[slot] != null;
  if (selectedThemePresent) return request.themeFonts?.[slot];
  const selected = request.fonts[slot];
  if (selected != null) return selected;
  const asciiThemePresent = request.themeFontPresence?.ascii
    ?? request.themeFonts?.ascii != null;
  if (asciiThemePresent) return request.themeFonts?.ascii;
  return request.fonts.ascii;
}

/** Upper bound on distinct font routes a text service keeps ordinals for;
 * reaching it retires the ordinals together with the measurement cache. */
export const TEXT_ROUTE_ORDINAL_LIMIT = 4096;
const routeOrdinalTableSizes = new WeakMap<object, () => number>();
const scopeScanStats = new WeakMap<object, () => Readonly<{ scans: number; utf16Units: number }>>();

/** Internal resource diagnostic: whole-run work, independent of wall-clock noise. */
export function textScopeScanStats(service: TextLayoutService): Readonly<{ scans: number; utf16Units: number }> | undefined {
  return scopeScanStats.get(service)?.();
}

let faceHanTables = 0;

/** Internal resource diagnostic: per-group Han tables built, by all text
 * services, for text crossing language ranges (none for any other text). */
export function textFaceHanTableCount(): number {
  return faceHanTables;
}

/** Internal diagnostic: live route-ordinal entries held by a text service. */
export function textRouteOrdinalTableSize(service: TextLayoutService): number | undefined {
  return routeOrdinalTableSizes.get(service)?.();
}

/** @internal Exported for the linear-work test only. Boundaries are read
 * in ascending order (each cluster's start, then its end), so the whole
 * spans before a boundary are summed once through a cursor that only moves
 * forward: a line of many spans (one per admitted-language stretch) costs
 * one visit per span, not one per span per cluster. A boundary behind the
 * cursor restarts it, with the same left-to-right summation. */
export function contextualPrefixReader(
  request: Readonly<TextShapeRequest>, spans: readonly TextShapeSpan[], totalAdvancePt: number,
  measureContextualPrefix: (request: Readonly<GlyphMeasureRequest>) => GlyphMeasurement,
  onMeasured?: (boundary: number, span: TextShapeSpan, request: Readonly<GlyphMeasureRequest>, measured: GlyphMeasurement) => void,
): (boundary: number) => number {
  const prefixAdvances = new Map<number, number>([
    [0, 0],
    [request.text.length, totalAdvancePt],
  ]);
  // spans[0, wholeCount) end at or before the last boundary read; their
  // advances sum to wholeAdvancePt.
  let wholeCount = 0;
  let wholeAdvancePt = 0;
  const prefixAdvance = (boundary: number): number => {
    if (request.measure === false || boundary <= 0) return 0;
    const retained = prefixAdvances.get(boundary);
    if (retained !== undefined) return retained;
    if (wholeCount > 0 && spans[wholeCount - 1]!.end > boundary) {
      wholeCount = 0;
      wholeAdvancePt = 0;
    }
    while (wholeCount < spans.length && boundary >= spans[wholeCount]!.end) {
      wholeAdvancePt += spans[wholeCount]!.advancePt;
      wholeCount += 1;
    }
    let advancePt = wholeAdvancePt;
    const span = spans[wholeCount];
    if (span && boundary > span.start) {
      const prefixRequest: Readonly<GlyphMeasureRequest> = {
        text: span.text.slice(0, boundary - span.start),
        fontRoute: span.fontRoute,
        fontSizePt: request.fontSizePt,
        weight: span.font.weight,
        style: span.font.style,
        letterSpacingPt: request.letterSpacingPt ?? 0,
        kerning: wordArabicTextKerned(span.text) ? true : request.kerning,
        ...(request.baseDirection !== undefined ? { baseDirection: request.baseDirection } : {}),
      };
      const measuredPrefix = measureContextualPrefix(prefixRequest);
      advancePt += measuredPrefix.advancePt;
      onMeasured?.(boundary, span, prefixRequest, measuredPrefix);
    }
    // One boundary is the trailing edge of one cluster and the leading
    // edge of the next. Keep one contextual fact for this shape call.
    prefixAdvances.set(boundary, advancePt);
    return advancePt;
  };
  return prefixAdvance;
}

/**
 * Shape per script span because ECMA-376 §17.3.2.26 selects rFonts slots per
 * Unicode character; choosing one family for an entire mixed-script run loses
 * authored East Asian and complex-script faces.
 */
export function createTextLayoutService(input: TextLayoutServiceInput): TextLayoutService {
  const fontMetrics = snapshotFontMetrics({
    ...input.localMetrics,
    ...input.fontMetrics,
  });
  const metricTupleKey = (identity: string, family: string, weight: number, style: FontStyle) =>
    JSON.stringify([identity, family, weight, style]);
  const registeredMetrics = new Map<string, Readonly<ResolvedFontMetric>>();
  for (const metric of Object.values(fontMetrics)) {
    if (metric.sourceIdentity && metric.weight !== undefined && metric.style !== undefined) {
      registeredMetrics.set(metricTupleKey(metric.sourceIdentity, metric.family, metric.weight, metric.style), metric);
    }
  }
  // Metric resources represented in this immutable snapshot, grouped by the
  // case-insensitive Canvas family/weight/style tuple. This does not enumerate
  // registrations outside the snapshot in an external FontFaceSet.
  const canvasFaceKey = (family: string, weight: number, style: FontStyle) =>
    JSON.stringify([normalizeFontMetricFamily(family), weight, style]);
  const metricsByCanvasFace = new Map<string, Readonly<ResolvedFontMetric>[]>();
  for (const metric of Object.values(fontMetrics)) {
    const key = canvasFaceKey(metric.family, metric.weight ?? 400, metric.style ?? 'normal');
    const peers = metricsByCanvasFace.get(key);
    if (peers) peers.push(metric);
    else metricsByCanvasFace.set(key, [metric]);
  }
  const genericFamilies: Readonly<Record<string, 'serif' | 'sans-serif' | 'monospace'>> = Object.freeze(Object.fromEntries(
    Object.entries(input.genericFamilies ?? {})
      .map(([family, generic]) => [family.trim().toLowerCase(), generic] as const)
      .sort(([a], [b]) => a.localeCompare(b)),
  ));
  const eastAsiaFontCharsets = Object.freeze(Object.fromEntries(
    Object.entries(input.eastAsiaFontCharsets ?? {})
      .map(([family, charset]) => [family.trim().toLowerCase(), charset.trim()])
      .sort(([a], [b]) => a.localeCompare(b)),
  ));
  if (input.glyphContours && !input.glyphContourFingerprint?.trim()) {
    throw new TypeError('Native glyph contour acquisition requires an authority fingerprint');
  }
  const directedCapable = typeof input.measurer.measureDirected === 'function'
    && (!input.glyphContours || input.glyphContoursSupportDirection === true);
  // The slot shape selects for one scalar (scriptSlot with this service's
  // East Asian charset table), shared by symbolText and scalarFamily.
  const scalarSlot = (request: Readonly<Omit<SymbolTextRequest, 'text'>>, character: string) =>
    scriptSlot(character.codePointAt(0) ?? 0, request.complexScript ?? false,
      request.fontHint, request.eastAsiaLanguage, request.eastAsiaFontCharset
        ?? (() => {
          const family = requestedFamily(request, 'eastAsia');
          return family ? ownValue(eastAsiaFontCharsets, family.trim().toLowerCase()) : undefined;
        })());
  const fingerprint = stableFingerprint('text', {
    contextualAdvanceBatch: true,
    glyphContours: input.glyphContourFingerprint ?? 'unavailable',
    ...(directedCapable ? { directedMeasurement: true } : {}),
    ...(directedCapable && input.acquireProjectableNativeUnits ? { projectableNativeUnits: true } : {}),
    fonts: input.fonts.fingerprint,
    measurer: input.measurer.fingerprint,
    cjkFallback: input.cjkFallback ?? null,
    fontMetrics,
    eastAsiaFontCharsets,
    genericFamilies,
    ...(input.plainLineBoxes ? { plainLineBoxes: true } : {}),
    ...(input.libreOfficeLineBoxes ? { libreOfficeLineBoxes: true } : {}),
    ...(input.libreOfficeMsWordGridMetrics ? { libreOfficeMsWordGridMetrics: true } : {}),
    ...(input.libreOfficeNoExternalLeading ? { libreOfficeNoExternalLeading: true } : {}),
  });
  /**
   * Face facts of a tagged piece's whole text (TextShapeRequest.faceText),
   * the only facts of that text a fragment's face resolution reads: Han
   * admits the CJK fallback and the language-selected regional list, and its
   * fallback scripts order the route's script fallbacks. A
   * scoped visual substitute's coverage is never read from it, because the
   * shaper carries the shared per-cluster scope (`substituteScope`) for every
   * slot that has one. All fragments of a piece share the fact, so the piece
   * is scanned once, never once per fragment (quadratic in its length). The
   * table is bounded ({@link PIECE_HAN_FACTS_LIMIT} texts, oldest evicted)
   * and keyed by the text: a lookup hashes a string object once. Requests
   * without faceText (untagged text, independent probes) never consult it.
   */
  const pieceHanFacts = new Map<string, FaceFacts>();
  const pieceFaceFacts = (text: string): FaceFacts => {
    // A pure fact of the text, so a hit is one lookup (no recency update).
    let facts = pieceHanFacts.get(text);
    if (facts !== undefined) return facts;
    facts = faceFactsOf(text);
    if (pieceHanFacts.size >= PIECE_HAN_FACTS_LIMIT) pieceHanFacts.delete(pieceHanFacts.keys().next().value!);
    pieceHanFacts.set(text, facts);
    return facts;
  };
  // `knownHan`: the Han presence a caller already holds (a tagged piece's
  // whole text); otherwise that of the request's own text, as before
  // languages. The fallback scripts a route promotes are those of the font
  // slot it paints (slotFallbackScripts); `knownComplexScripts` are those of
  // the text sequence a request belongs to, otherwise of its own text.
  const resolve = (
    request: Readonly<TextFontResolveRequest>,
    knownHan?: boolean,
    knownComplexScripts?: readonly FallbackScript[],
  ): FontResolution => {
    const hasHan = knownHan ?? containsHanScript(request.text ?? '');
    const fallbackScripts = slotFallbackScripts(
      request.slot,
      knownComplexScripts ?? complexFallbackScriptsOf(request.text ?? ''),
    );
    const authoredFamily = requestedFamily(request, request.slot);
    const genericFamily = authoredFamily
      ? ownValue(genericFamilies, authoredFamily.trim().toLowerCase())
        ?? request.genericFamily
        ?? 'sans-serif'
      // ECMA-376 §17.3.2.26 deliberately leaves the consumer's supported
      // default font unspecified when no rFonts slot resolves. This bounded
      // consumer policy changes only the script classes covered by Word output
      // evidence; every authored direct/theme face remains authoritative above.
      : request.genericFamily ?? defaultGenericForSlot(request.slot);
    // A scoped visual substitute (core substitute-script.ts) answers only text
    // of its script. The shaper carries the shared per-cluster scope
    // (`substituteScope`); otherwise the same shared rule judges `text` as a
    // whole: a complex-script span is covered once it proves the script, any
    // other span only when all of it belongs to the proven script.
    const scoped = input.fonts.scopedSubstituteScript?.(authoredFamily, request.weight, request.style);
    const covered = request.substituteScope ?? (scoped !== undefined && fontSubstituteScriptCoversText(
      scoped,
      request.text ?? '',
      request.slot === 'complexScript' ? 'any' : 'exclusive',
    ));
    const substituteScript = scoped && covered ? scoped : undefined;
    return input.fonts.resolve({
      requestedFamily: authoredFamily,
      ...(substituteScript ? { script: substituteScript } : {}),
      ...(fallbackScripts.length > 0 ? { fallbackScripts } : {}),
      cjkFallback: hasHan ? input.cjkFallback : undefined,
      language: request.slot === 'eastAsia' && hasHan
        ? request.eastAsiaLanguage
        : undefined,
      genericFamily,
      weight: request.weight,
      style: request.style,
    });
  };
  /** The entries of a family list up to and including `primary` (the CSS
   * text of its first available family), or undefined if it holds none. */
  const familyHead = (list: string, primary: string | undefined): string[] | undefined => {
    const entries = parseFamilyList(list)?.map((entry) => entry.text);
    const at = primary === undefined ? -1 : entries?.indexOf(primary) ?? -1;
    return at < 0 ? undefined : entries!.slice(0, at + 1);
  };
  /**
   * The faces that paint a span, for its line box (TextShapeSpan.lineBoxFont
   * and TextShapeSpan.lineBox), when they differ from the first
   * available face of the paint resolution `font`. Every fragment of a text
   * sequence paints and measures advances through one route that promotes
   * the library faces of the WHOLE sequence's complex scripts
   * (slotFallbackScripts), so the first available face of that route can be
   * a library face of a script the span does not hold. Its box belongs to the
   * span only while it draws the span's clusters (glyph ownership of the
   * measured line of a route's first available face,
   * native-route-line-metrics.ts). The clusters it does not draw fall through
   * to later faces of the route: those of the route without the promotion of
   * that face's script, so that promotion is undone, one script at a time,
   * for the clusters still to place. Script-neutral characters (digits,
   * punctuation, spaces) have no script of their own: like letters, they
   * take the box of the face that draws them. A cluster without ink (a space)
   * draws nothing to size, so it counts only in a span of such clusters
   * alone. When a face draws some of the clusters still to place and not all,
   * its box is kept and
   * joined with the boxes of the faces that draw the rest (`union`). The
   * demotion moves a script's other faces too; when one of them, which
   * paints before the generic family, draws any of the rest, the current
   * face's box is kept. Unknown ownership (no measured line, a cluster the
   * proof cannot settle, a realm that cannot judge) keeps the current face's
   * box, as does a face that is not a promoted face of a script the span lacks
   * (an authored face present on the host, the face of the span's own
   * script). East Asian slot routes never promote complex-script faces. The
   * routes reached are those of subsets of the sequence's scripts, which the
   * native route enumeration requests.
   */
  const lineBoxFaces = (
    font: FontResolution,
    text: string,
    slot: FontScriptSlot,
    basis: Readonly<{ request: Readonly<TextFontResolveRequest>; han: boolean | undefined }>,
    sequenceScripts: readonly FallbackScript[],
  ): Readonly<{ font?: FontResolution; union?: readonly FontResolution[] }> | undefined => {
    if (font.source !== 'native' || slot === 'eastAsia' || !text || sequenceScripts.length === 0) return undefined;
    const own = complexFallbackScriptsOf(text);
    let lacking = sequenceScripts.filter((script) => !own.includes(script));
    if (lacking.length === 0) return undefined;
    let current = font;
    let scripts = sequenceScripts;
    let pending: readonly string[] | undefined;
    const kept: FontResolution[] = [];
    // Whether a face (judged by `judge`) draws all of a cluster, none of it,
    // or cannot be judged. When a later face draws part of a cluster of
    // several scalars, it may draw all of it (CSS Fonts 4 §5.4.2, cluster
    // matching) or only a mark over this face's base; the proof cannot tell
    // which, unless this face draws none of the scalars even alone.
    type Ownership = ReturnType<typeof localFontMetricClusterOwnership>;
    const participation = (judge: (part: string) => Ownership, cluster: string, owned: boolean | undefined) => {
      if (owned !== false) return owned === true ? 'all' as const : undefined;
      const scalars = [...cluster];
      if (scalars.length === 1) return 'none' as const;
      for (const scalar of scalars) if (judge(scalar)?.[0]?.owned !== false) return undefined;
      return 'none' as const;
    };
    // At most one step per script the span lacks.
    while (lacking.length > 0) {
      const primary = current.routeLineMetric;
      // A measured line that needs no ownership proof draws every cluster.
      if (!primary?.requiresGlyphCoverage) break;
      const route = current.route;
      const judgeFirst = (part: string) => localFontMetricClusterOwnership(primary as ResolvedFontMetric, part, route);
      const ownership = judgeFirst(text);
      if (!ownership) break;
      if (pending === undefined) {
        const inked = ownership.filter(({ cluster }) => !INKLESS_CLUSTER.test(cluster));
        pending = (inked.length > 0 ? inked : ownership).map(({ cluster }) => cluster);
      }
      const owners = new Map(ownership.map(({ cluster, owned }) => [cluster, owned]));
      const judged = pending.map((cluster) => participation(judgeFirst, cluster, owners.get(cluster)));
      if (judged.includes(undefined)) break;
      const rest = pending.filter((_, index) => judged[index] !== 'all');
      if (rest.length === 0) break;
      // The script whose faces include the first available face: undoing its
      // promotion is the one change to the list up to that face.
      const head = familyHead(route.familyList, primary.nativeRoutePrimaryFamily);
      if (head === undefined) break;
      let next: FontResolution | undefined;
      let demoted: FallbackScript | undefined;
      let nextEntries: readonly FamilyEntry[] | undefined;
      const aheadOfGeneric = (entries: readonly FamilyEntry[]) => {
        const generic = entries.findIndex((entry) => entry.generic);
        return entries.slice(0, generic < 0 ? entries.length : generic).map((entry) => entry.text);
      };
      for (const script of lacking) {
        const resolved = resolve(basis.request, basis.han, scripts.filter((candidate) => candidate !== script));
        const entries = parseFamilyList(resolved.route.familyList) ?? undefined;
        if (!entries || head.some((entry, index) => entries[index]?.text !== entry)) {
          next = resolved;
          demoted = script;
          nextEntries = entries;
          break;
        }
      }
      if (!next) break;
      // The demotion also moves the later faces of that script behind the
      // generic family. They come before it in paint order, so they must
      // draw none of the clusters still to place; otherwise the faces that
      // paint them are not those of the demoted route. What the host has of
      // them is read from the admitted measured lines of the lists they head
      // (nativeRouteTailLists), which every layout realm shares: a list whose
      // verified first available face is a later family shows that this one
      // is absent; one this family heads judges its clusters; one whose
      // generic keyword draws first (nativeRouteGenericFirst) shows that
      // every family it names is absent. A list without an admitted result
      // settles nothing, and the box stays.
      const stillAhead = new Set(nextEntries ? aheadOfGeneric(nextEntries) : []);
      const weight = primary.weight ?? 400;
      const style = primary.style === 'italic' ? 'italic' as const : 'normal' as const;
      const drawsRest = nativeRouteTailLists(route.familyList).slice(head.length - 1).some(({ family, list }) => {
        if (stillAhead.has(family)) return false;
        const tail = input.fonts.nativeRouteLineMetric?.(list, weight, style);
        if (!tail) return input.fonts.nativeRouteGenericFirst?.(list, weight, style) !== true;
        if (!tail.requiresGlyphCoverage) return true;
        if (tail.nativeRoutePrimaryFamily !== family) return false;
        const judgeTail = (part: string) => localFontMetricClusterOwnership(tail as ResolvedFontMetric, part, route);
        const owned = judgeTail(rest.join(''));
        if (!owned) return true;
        const byCluster = new Map(owned.map((entry) => [entry.cluster, entry.owned]));
        return rest.some((cluster) => participation(judgeTail, cluster, byCluster.get(cluster)) !== 'none');
      });
      if (drawsRest) break;
      // The demoted route's first available face must be known from the
      // same shared table: an admitted line names it, or the table records
      // that its generic keyword draws first. Otherwise each realm would
      // measure the route against its own fonts, and main-thread and worker
      // layout could reserve different boxes; the current box stays.
      if (next.routeLineMetric === undefined
        && input.fonts.nativeRouteGenericFirst?.(next.route.familyList, next.weight, next.style) !== true) break;
      if (judged.some((state) => state !== 'none')) kept.push(current);
      pending = rest;
      current = next;
      scripts = scripts.filter((candidate) => candidate !== demoted);
      lacking = lacking.filter((candidate) => candidate !== demoted);
    }
    if (current === font) return undefined;
    return kept.length === 0 ? { font: current } : { union: [...kept, current] };
  };
  // Pagination convergence and later view variants revisit text under the same
  // service fingerprint. Keep recent pure results for those passes, but cap
  // document lifetime retention after long documents finish paginating.
  // The 295-page relayout probe used 33,024 distinct measurements and 73,436
  // shapes; a smaller cap caused sequential variant layouts to thrash.
  const measurementCacheLimit = 40960;
  const shapeCacheLimit = 81920;
  const measurementCache = new Map<string, Readonly<GlyphMeasurement>>();
  const cached = <T>(cache: Map<string, T>, key: string): T | undefined => {
    const value = cache.get(key);
    if (value !== undefined) {
      cache.delete(key);
      cache.set(key, value);
    }
    return value;
  };
  const retain = <T>(cache: Map<string, T>, key: string, value: T, limit: number): void => {
    cache.set(key, value);
    if (cache.size > limit) cache.delete(cache.keys().next().value as string);
  };
  // A route's identity is its (familyList, scope, fingerprint) triple. Spelling
  // that triple into every measurement key made each retained key ~1.8 KB for
  // a registered local face, so the measurement cache was dominated by copies
  // of three distinct routes. Keys carry a service-scoped ordinal assigned
  // one-to-one to the exact triple instead; the object map only skips
  // re-deriving the ordinal for the shared resolver routes.
  //
  // The ordinal table must not outlive the bounded cache it serves: a document
  // with ever-new routes would otherwise grow it without limit after the
  // measurement cache had evicted every key that used them. Only measurement
  // keys carry ordinals, so when the table reaches its bound, the table, the
  // object map and the measurement cache are dropped together. No key that
  // uses a retired ordinal survives, so a re-issued ordinal can never alias
  // two routes; the reset is a memoization miss, never a different result.
  let routeOrdinals = new Map<string, number>();
  let routeOrdinalByObject = new WeakMap<object, number>();
  const routeOrdinal = (route: Readonly<CanvasFontRoute>): number => {
    const known = routeOrdinalByObject.get(route);
    if (known !== undefined) return known;
    const identity = JSON.stringify([route.familyList, route.scope, route.fingerprint]);
    let ordinal = routeOrdinals.get(identity);
    if (ordinal === undefined) {
      if (routeOrdinals.size >= TEXT_ROUTE_ORDINAL_LIMIT) {
        routeOrdinals = new Map();
        routeOrdinalByObject = new WeakMap();
        measurementCache.clear();
      }
      ordinal = routeOrdinals.size;
      routeOrdinals.set(identity, ordinal);
    }
    // Only frozen routes are memoized by object: a mutable route could change
    // its triple after the ordinal was recorded.
    if (Object.isFrozen(route)) routeOrdinalByObject.set(route, ordinal);
    return ordinal;
  };
  // A language pin names the route it was proved on by its fingerprint, which
  // spells the route's whole family list (often more than a kilobyte). Shape
  // keys carry a service-scoped ordinal assigned one-to-one to the exact
  // fingerprint instead, bounded like the route ordinals above: at the bound
  // the table and the shape cache are dropped together, so no retained key
  // can alias two fingerprints.
  let pinRouteOrdinals = new Map<string, number>();
  const pinRouteOrdinal = (fingerprint: string): number => {
    let ordinal = pinRouteOrdinals.get(fingerprint);
    if (ordinal === undefined) {
      if (pinRouteOrdinals.size >= TEXT_ROUTE_ORDINAL_LIMIT) {
        pinRouteOrdinals = new Map();
        shapeCache.clear();
      }
      ordinal = pinRouteOrdinals.size;
      pinRouteOrdinals.set(fingerprint, ordinal);
    }
    return ordinal;
  };
  const acquireGlyph = (request: Readonly<GlyphMeasureRequest>): GlyphMeasurement => {
    if (request.baseDirection === undefined) return input.measurer.measure(request);
    if (!directedCapable) throw new TypeError('Directed text acquisition is unsupported');
    const measured = input.measurer.measureDirected!({ ...request, baseDirection: request.baseDirection });
    if (measured.nativeBaseDirection !== request.baseDirection) {
      throw new TypeError('Directed measurement receipt does not match its request');
    }
    return measured;
  };
  const measureGlyph = (request: Readonly<GlyphMeasureRequest>): Readonly<GlyphMeasurement> => {
    const parts: unknown[] = [
      request.text,
      routeOrdinal(request.fontRoute),
      request.fontSizePt,
      request.weight,
      request.style,
      request.letterSpacingPt,
      request.kerning ?? null,
    ];
    // Preserve ordinary cache keys byte-for-byte; no per-character work or
    // source occurrence IDs are introduced for callers without an explicit base.
    if (request.baseDirection !== undefined) parts.push(request.baseDirection);
    const key = JSON.stringify(parts);
    const retained = cached(measurementCache, key);
    if (retained) return retained;
    const measured = acquireGlyph(request);
    const snapshot = Object.freeze({
      ...measured,
      ...(measured.inkBounds ? {
        inkBounds: Object.freeze({ ...measured.inkBounds }),
      } : {}),
    });
    retain(measurementCache, key, snapshot, measurementCacheLimit);
    return snapshot;
  };
  // Contextual cluster geometry measures every grapheme prefix of a script
  // span. Those prefixes are useful only while deriving this shape result:
  // retaining their text-bearing keys for the document lifetime would consume
  // quadratic space for one long run. The per-shape prefixAdvances map below
  // already deduplicates shared cluster edges within the acquisition.
  const measureContextualPrefix = (
    request: Readonly<GlyphMeasureRequest>,
  ): GlyphMeasurement => acquireGlyph(request);
  // Ordinary cache values remain the original bare shape. Only a qualified
  // directed suffix entry also owns ONE final visible-prefix measurement. No
  // all-prefix strings, occurrence ids, extra cache or public detail payload.
  type ShapeEntry = TextShapeResult | ProjectableNativeUnitResult;
  const shapeCache = new Map<string, ShapeEntry>();
  const scopeCache = new Map<string, Map<string, Uint8Array>>();
  let scopeScans = 0;
  let scopeUtf16Units = 0;
  // Bounded per document service: authored family names are arbitrary.
  const averageWidths = new Map<string, number | undefined>();
  const averageWidthLimit = 256;
  const averageCharWidthRatio = input.measurer.averageCharWidthRatio
    ? (font: Readonly<Pick<FontResolution, 'route' | 'weight' | 'style'>>): number | undefined => {
        const key = JSON.stringify([font.route.fingerprint, font.weight, font.style]);
        if (averageWidths.has(key)) return averageWidths.get(key);
        const ratio = input.measurer.averageCharWidthRatio!({
          fontRoute: font.route, weight: font.weight, style: font.style,
        });
        if (averageWidths.size >= averageWidthLimit) averageWidths.clear();
        averageWidths.set(key, ratio);
        return ratio;
      }
    : undefined;
  const service: TextLayoutService = Object.freeze({
    acquireContextualAdvances(batch: readonly ContextualAdvanceBatchItem[]) {
      // Charge all source/context/key and possible span-prefix work BEFORE any
      // optional acquisition, including cache hits. Dense long sources decline
      // atomically; never acquire every grapheme or retain prefix-shaped keys.
      let work = 0;
      for (const { request, ranges, additionalWorkUtf16 = 0 } of batch) {
        const additional = checkedPrefixWorkTotal(work, additionalWorkUtf16);
        if (additional === undefined) return undefined;
        work = additional;
        const { text: _text, substituteContext: _context, ...metadata } = request;
        const metadataWork = checkedMetadataUtf16Work(metadata);
        const keyWork = metadataWork === undefined ? undefined : checkedPrefixWorkTotal(work, metadataWork);
        if (keyWork === undefined) return undefined;
        work = keyWork;
        const fixed = checkedPrefixWorkTotal(request.text.length, request.text.length);
        const contextWork = fixed === undefined ? undefined
          : checkedPrefixWorkTotal(fixed, request.substituteContext?.text.length ?? request.text.length);
        const next = contextWork === undefined ? undefined : checkedPrefixWorkTotal(work, contextWork);
        if (next === undefined) return undefined;
        work = next;
        let previousEnd = 0;
        for (const { start, end } of ranges) {
          if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end)
            || start < previousEnd || end <= start || end > request.text.length) return undefined;
          previousEnd = end;
          const startWork = checkedPrefixWorkTotal(work, start);
          const endWork = startWork === undefined ? undefined : checkedPrefixWorkTotal(startWork, end);
          if (endWork === undefined) return undefined;
          work = endWork;
        }
      }
      const receipts: ContextualAdvanceReceipt[] = [];
      for (const { request, ranges } of batch) {
        const shape = service.shape({ ...request, measure: true, clusterGeometry: false });
        let boundaryIndex = 0;
        // Ordered two-pointer validation: no range×grapheme scan or retained Set.
        for (const range of ranges) for (const endpoint of [range.start, range.end]) {
          while (boundaryIndex < shape.graphemeBoundaries.length
            && shape.graphemeBoundaries[boundaryIndex]! < endpoint) boundaryIndex++;
          if (shape.graphemeBoundaries[boundaryIndex] !== endpoint) return undefined;
        }
        const prefix = contextualPrefixReader({ ...request, measure: true }, shape.spans,
          shape.advancePt, measureContextualPrefix);
        const clusters = ranges.map(range => {
          const offsetPt = prefix(range.start);
          return Object.freeze({ range: Object.freeze({ ...range }), offsetPt,
            advancePt: prefix(range.end) - offsetPt });
        });
        if (clusters.some(cluster => !Number.isFinite(cluster.offsetPt) || !Number.isFinite(cluster.advancePt))) return undefined;
        receipts.push(Object.freeze({ shape, clusters: Object.freeze(clusters) }));
      }
      return Object.freeze(receipts);
    },
    ...(directedCapable && input.acquireProjectableNativeUnits ? {
      acquireProjectableNativeUnits: (requests: readonly Readonly<TextShapeRequest & { baseDirection: NativeBaseDirection }>[]) =>
        input.acquireProjectableNativeUnits!(requests, request => {
          const entry = acquireShapeEntry(request);
          return 'shape' in entry ? entry : { shape: entry };
        }),
    } : {}),
    ...(input.glyphContours ? { glyphContours: (request: GlyphContourRequest) => {
      if (request.baseDirection !== undefined && !directedCapable) {
        throw new TypeError('Directed contour acquisition is unsupported');
      }
      return input.glyphContours!(request);
    } } : {}),
    ...(directedCapable ? { shapeDirected: (request: Readonly<TextShapeRequest & { baseDirection: NativeBaseDirection }>) => service.shape(request) } : {}),
    ...(averageCharWidthRatio ? { averageCharWidthRatio } : {}),
    ...(input.measurer.namedFamiliesDraw
      ? { namedFamiliesDraw: (request: Readonly<NamedFamilyDrawRequest>) => input.measurer.namedFamiliesDraw!(request) }
      : {}),
    scalarFamily(request: Readonly<Omit<SymbolTextRequest, 'text'>>, character: string) {
      return requestedFamily(request, scalarSlot(request, character));
    },
    symbolDraws(request: Readonly<Omit<SymbolTextRequest, 'text'>>, character: string) {
      const slot = scalarSlot(request, character);
      if (!isSymbolFontFamily(requestedFamily(request, slot))) return false;
      return input.symbolDraws?.(character, resolve({ ...request, text: character, slot }));
    },
    symbolMonochrome(request: Readonly<Omit<SymbolTextRequest, 'text'>>, text: string) {
      let proven: boolean | undefined = true;
      for (const character of text) {
        const verdict = input.symbolMonochrome?.(character,
          resolve({ ...request, text: character, slot: scalarSlot(request, character) }));
        if (verdict === false) return false;
        if (verdict === undefined) proven = undefined;
      }
      return proven;
    },
    symbolText(request: Readonly<SymbolTextRequest>) {
      const out: SymbolTextSegment[] = [];
      const push = (part: SymbolTextSegment) => {
        const last = out.at(-1);
        if (last && last.mapped === part.mapped) {
          out[out.length - 1] = { ...part, text: last.text + part.text };
        }
        else if (part.text) out.push(part);
      };
      for (const character of request.text) {
        const slot = scalarSlot(request, character);
        const family = requestedFamily(request, slot);
        if (!family || !isSymbolFontFamily(family)) { push({ text: character, mapped: false }); continue; }
        const parts = input.symbolText
          ? input.symbolText(character, family, resolve({ ...request, text: character, slot }), (converted) => {
            const cleared = { ...request, fonts: { ascii: null, highAnsi: null, eastAsia: null, complexScript: null },
              themeFonts: undefined, themeFontPresence: undefined };
            return resolve({ ...cleared, text: converted, slot: scalarSlot(cleared, converted) });
          },
          // A kept bare code that bidi mirroring would replace is written
          // F0-shifted (core symbol-font.ts): the same glyph only in the
          // font it was judged in. Where shaping would give the shifted
          // form another slot family, the code converts instead.
          (shifted) => requestedFamily(request, scalarSlot(request, shifted))?.trim().toLowerCase() === family.trim().toLowerCase())
          : symbolTextToUnicodeSegments(character, family);
        for (const part of parts) push(part);
      }
      return out;
    },
    fingerprint,
    fontMetrics,
    localMetrics: fontMetrics,
    ...(input.plainLineBoxes ? { plainLineBoxes: true as const } : {}),
    ...(input.libreOfficeLineBoxes ? { libreOfficeLineBoxes: true as const } : {}),
    ...(input.libreOfficeMsWordGridMetrics ? { libreOfficeMsWordGridMetrics: true as const } : {}),
    ...(input.libreOfficeNoExternalLeading ? { libreOfficeNoExternalLeading: true as const } : {}),
    resolve,
    sourceScopeKey(request: Readonly<TextShapeRequest>): string | undefined {
      if (!SCOPE_SLOTS.some(slot => input.fonts.scopedSubstituteScript?.(
        requestedFamily(request, slot), request.weight, request.style))) return undefined;
      // The key is the language-free route. §17.3.2.20 languages reach
      // Canvas only in piece shaping, which decides them per applied-language
      // stretch; admitting one here (from text whose final shaping may
      // withhold it) would make a language seam a sequence boundary, and so a
      // segmentation and line-break fact. The regional w:eastAsia stays: it
      // selects faces and hinted slots (§17.3.2.26) as in piece shaping.
      // (Field reads first: a request naming no language shapes as is.)
      const languageFree = request.canvasLanguagePin === undefined && !textShapeRequestNamesLanguage(request)
        ? request : textShapeRequestWithoutCanvasLanguage(request);
      const spans = service.shape({ ...languageFree, measure: false, clusterGeometry: false }).spans;
      const keys = [...new Set(spans.map(span => JSON.stringify([
        span.fontRoute.fingerprint, span.substituteScope,
      ])))];
      // The independent run-scope rule must not borrow Arabic proof from a
      // neighbouring run. Mixed scopes require their original source context.
      return keys.length === 1 ? keys[0] : 'mixed';
    },
    shape(request: Readonly<TextShapeRequest>): TextShapeResult {
      const entry = acquireShapeEntry(request);
      return 'shape' in entry ? entry.shape : entry;
    },
  });
  function acquireShapeEntry(source: Readonly<TextShapeRequest>): ShapeEntry {
    // Text of one language range shapes as a request in that range's fields;
    // only text crossing ranges is shaped range by range below.
    let request = source;
    let crossing: Readonly<{ ranges: readonly TextShapeLanguageRange[]; first: number; offset: number }> | undefined;
    if (source.languageRanges) {
      const offset = source.substituteContext?.offset ?? 0;
      const first = languageRangeIndex(source.languageRanges, offset);
      if (source.languageRanges[first]!.end >= offset + source.text.length) request = textShapeRequestAtStart(source);
      else crossing = { ranges: source.languageRanges, first, offset };
    }
    if (request.baseDirection !== undefined && !directedCapable) {
      throw new TypeError('Directed text acquisition is unsupported');
    }
    if (!Number.isFinite(request.fontSizePt) || request.fontSizePt < 0) {
      throw new RangeError('fontSizePt must be a finite non-negative number');
    }
    // Retained partial measurements must use sliceTextShapeRequest. Failing
    // closed prevents a stale offset from silently selecting a different face
    // than paint. Independent and transformed text have explicit helpers.
    const context = request.substituteContext ?? { text: request.text, offset: 0 };
    if (request.substituteContext) assertTextShapeRunContext(request, context.text);
    const configuredBySlot = new Map<FontScriptSlot, FontSubstituteScript>();
    const scopedBySlot = new Map<FontScriptSlot, FontSubstituteScript>();
    for (const slot of SCOPE_SLOTS) {
      const family = requestedFamily(request, slot);
      const configured = input.fonts.configuredSubstituteScript?.(family);
      if (configured) configuredBySlot.set(slot, configured);
      const scoped = input.fonts.scopedSubstituteScript?.(family, request.weight, request.style);
      if (scoped) scopedBySlot.set(slot, scoped);
    }
    const eastAsiaFamily = requestedFamily(request, 'eastAsia');
    const eastAsiaCharset = request.eastAsiaFontCharset
      ?? (eastAsiaFamily
        ? ownValue(eastAsiaFontCharsets, eastAsiaFamily.trim().toLowerCase())
        : undefined);
    // ECMA-376 §17.3.2.26 (and the MS-OI29500 table) selects the rFonts slot
    // per code point, including rFonts@hint. General text keeps that exactly.
    // `range`: the language range holding the scalar, only for text crossing
    // language ranges (other text builds the scalars as before languages).
    type Scalar = { text: string; start: number; end: number; slot: FontScriptSlot; inScope: boolean; range?: number };
    // `ranged`: the request's own text where it crosses language ranges; each
    // scalar is classified in its range's w:eastAsia.
    const scalarsOf = (text: string, ranged?: NonNullable<typeof crossing>): Scalar[] => {
      const result: Scalar[] = [];
      let offset = 0;
      if (!ranged) {
        for (const character of text) {
          const end = offset + character.length;
          result.push({
            text: character,
            start: offset,
            end,
            slot: scriptSlot(
              character.codePointAt(0) ?? 0,
              request.complexScript ?? false,
              request.fontHint,
              request.eastAsiaLanguage,
              eastAsiaCharset,
            ),
            inScope: false,
          });
          offset = end;
        }
        return result;
      }
      let range = ranged.first;
      for (const character of text) {
        const end = offset + character.length;
        while (range < ranged.ranges.length - 1 && ranged.ranges[range]!.end <= ranged.offset + offset) range += 1;
        result.push({
          text: character,
          start: offset,
          end,
          slot: scriptSlot(
            character.codePointAt(0) ?? 0,
            request.complexScript ?? false,
            request.fontHint,
            ranged.ranges[range]!.eastAsiaLanguage,
            eastAsiaCharset,
          ),
          inScope: false,
          range,
        });
        offset = end;
      }
      return result;
    };
    // Library substitution policy (§17.8.2), not an Office slot override:
    // core's one proof/extension/neutral rule judges clusters over the run.
    // Retain its scoped host slot at each UTF-16 position, including marks
    // and transparent controls, so word/span cuts cannot change the face.
    let scopeDescriptor: string | undefined;
    if (scopedBySlot.size > 0) {
      // The configuration names the slot-classification inputs as
      // scriptSlot reads them, never a raw tag: w:eastAsia and the charset
      // classify only hinted text (Chinese or not), so pieces naming
      // different languages share one descriptor of their context. Hinted
      // text of a sequence with language ranges classifies each scalar of
      // the context in its own range's w:eastAsia, in one scan whatever
      // piece asks first; the ranges are one array per sequence.
      const hinted = request.fontHint === 'eastAsia';
      const contextRanges = hinted ? source.languageRanges ?? source.scopeLanguageRanges : undefined;
      const key = JSON.stringify([
        [...scopedBySlot], [...configuredBySlot], request.complexScript ?? false, request.fontHint ?? null,
        !hinted ? null : contextRanges ? chineseRangesKey(contextRanges)
          : request.eastAsiaLanguage === undefined ? false : isChineseLanguage(request.eastAsiaLanguage),
        hinted && eastAsiaCharset !== undefined && CHINESE_CHARSET.test(eastAsiaCharset.trim()),
      ]);
      // The raw run string is a Map key only once, never JSON-serialized or
      // embedded in each word key. Parent tokens and their resolved children
      // can alternate cs and scalar-slot classification on every word. Keep
      // both configurations: replacing one descriptor would rescan the whole
      // run per child, making layout quadratic. Both LRU levels are bounded
      // resource policy (64 runs, 8 configurations per run); retained arrays
      // remain linear in the retained run lengths, independent of word count.
      let configurations = cached(scopeCache, context.text);
      if (!configurations) {
        configurations = new Map();
        retain(scopeCache, context.text, configurations, SCOPE_CACHE_LIMIT);
      }
      let slots = cached(configurations, key);
      if (!slots) {
        scopeScans += 1;
        scopeUtf16Units += context.text.length;
        const contextScalars = scalarsOf(context.text, contextRanges && { ranges: contextRanges, first: 0, offset: 0 });
        const indexAt = new Map(contextScalars.map((scalar, index) => [scalar.start, index]));
        slots = new Uint8Array(context.text.length);
        for (const script of new Set(scopedBySlot.values())) {
          const baseSlot = (start: number, end: number): FontScriptSlot | undefined => {
            let first: FontScriptSlot | undefined;
            for (let index = indexAt.get(start) ?? contextScalars.length; index < contextScalars.length
              && contextScalars[index]!.start < end; index += 1) {
              first ??= contextScalars[index]!.slot;
              if (!SCOPE_NEUTRAL_SCALAR.test(contextScalars[index]!.text)) return contextScalars[index]!.slot;
            }
            return first;
          };
          const scope = fontSubstituteScriptScope(script, context.text, (start, end) => {
            const slot = baseSlot(start, end);
            return slot !== undefined && (configuredBySlot.get(slot) ?? scopedBySlot.get(slot)) === script;
          });
          let host: FontScriptSlot | undefined;
          for (const cluster of scope) {
            if (!cluster.inScope) {
              host = undefined;
              continue;
            }
            if (cluster.cls !== 'neutral') host = baseSlot(cluster.start, cluster.end);
            // Surrounding Arabic can prove the run even when its own face
            // is unavailable or authored. Only an actually selected scoped
            // substitute may replace this cluster's normative scalar slots.
            if (host !== undefined && scopedBySlot.get(host) === script) slots.fill(SCOPE_SLOTS.indexOf(host) + 1, cluster.start, cluster.end);
          }
        }
        retain(configurations, key, slots, SCOPE_CONFIGURATIONS_PER_RUN);
      }
      // Exact, collision-free range descriptor: zero means normal scalar
      // classification; 1–4 carry the in-scope host slot. Key size is O(word),
      // and identical words with identical decisions share shapes across runs.
      scopeDescriptor = Array.from(
        slots.subarray(context.offset, context.offset + request.text.length),
        (slot) => String.fromCharCode(48 + slot),
      ).join('');
    }
    const shapeParts: unknown[] = [
      request.text,
      request.fontSizePt,
      [
        request.fonts.ascii ?? null,
        request.fonts.highAnsi ?? null,
        request.fonts.eastAsia ?? null,
        request.fonts.complexScript ?? null,
      ],
      [
        request.themeFonts?.ascii ?? null,
        request.themeFonts?.highAnsi ?? null,
        request.themeFonts?.eastAsia ?? null,
        request.themeFonts?.complexScript ?? null,
      ],
      [
        request.themeFontPresence?.ascii ?? null,
        request.themeFontPresence?.highAnsi ?? null,
        request.themeFontPresence?.eastAsia ?? null,
        request.themeFontPresence?.complexScript ?? null,
      ],
      request.weight ?? null,
      request.style ?? null,
      request.complexScript ?? null,
      request.fontHint ?? null,
      request.eastAsiaLanguage ?? null,
      request.eastAsiaFontCharset ?? null,
      request.genericFamily ?? null,
      request.letterSpacingPt ?? null,
      request.kerning ?? null,
      request.joinRegisteredGrapheme ?? null,
      request.joinRegisteredLatinSlots ?? null,
      request.registeredLatinPieceText !== undefined && request.registeredLatinPieceText === request.text,
      request.measure ?? null,
      request.clusterGeometry ?? null,
      ...(scopeDescriptor !== undefined ? [scopeDescriptor] : []),
    ];
    if (request.baseDirection !== undefined) shapeParts.push(['baseDirection', request.baseDirection]);
    if (request.language !== undefined || request.complexScriptLanguage !== undefined
      || request.canvasLanguagePin !== undefined || request.canvasEastAsiaLanguage !== undefined
      || request.scriptClassLanguage !== undefined) {
      shapeParts.push(['lang', canvasLanguageTag(request.language) ?? null,
        canvasLanguageTag(request.complexScriptLanguage) ?? null,
        request.canvasEastAsiaLanguage === undefined ? 'base' : canvasLanguageTag(request.canvasEastAsiaLanguage ?? undefined) ?? null,
        request.canvasLanguagePin?.group ?? null,
        request.canvasLanguagePin === undefined ? null : pinRouteOrdinal(request.canvasLanguagePin.route),
        request.canvasLanguagePin?.lang ?? null,
        // (Only a pin with decisions outside ranges adds a key.)
        ...(request.canvasLanguagePin?.parts && !crossing
          ? [request.canvasLanguagePin.parts.map(part => [part.end - (request.substituteContext?.offset ?? 0), part.lang])] : []),
        ...(request.scriptClassLanguage !== undefined
          ? [canvasLanguageTag(request.scriptClassLanguage) ?? ''] : [])]);
    }
    // Vertical forms join the language proof only for text that has a language.
    if (crossing) {
      // The ranges the text crosses, by their extent in it and the Canvas
      // language each slot would take, and the decisions retained for them.
      const end = crossing.offset + request.text.length;
      const ranges: unknown[] = [];
      for (let index = crossing.first; index < crossing.ranges.length; index += 1) {
        const range = crossing.ranges[index]!;
        ranges.push([Math.min(range.end, end) - crossing.offset, canvasLanguageTag(range.language) ?? null,
          range.eastAsiaLanguage ?? null, canvasLanguageTag(range.complexScriptLanguage) ?? null,
          range.canvasEastAsiaLanguage === undefined ? 'base' : canvasLanguageTag(range.canvasEastAsiaLanguage ?? undefined) ?? null,
          range.scriptClassLanguage === undefined ? null : canvasLanguageTag(range.scriptClassLanguage) ?? '']);
        if (range.end >= end) break;
      }
      const decisions: unknown[] = [];
      const parts = request.canvasLanguagePin?.parts;
      if (parts) {
        for (let index = languageRangeIndex(parts, crossing.offset); index < parts.length; index += 1) {
          decisions.push([Math.min(parts[index]!.end, end) - crossing.offset, parts[index]!.lang]);
          if (parts[index]!.end >= end) break;
        }
      }
      shapeParts.push(['ranges', ranges, decisions]);
    }
    if (request.verticalForms && (crossing !== undefined || request.language !== undefined || request.eastAsiaLanguage !== undefined
      || request.complexScriptLanguage !== undefined || request.scriptClassLanguage !== undefined)) {
      shapeParts.push('verticalForms');
    }
    // A fragment resolves its faces for the piece's whole text. The key
    // names what a resolution reads from that text (its face facts; see
    // pieceFaceFacts), never the text: its content would repeat in the key of
    // every fragment, quadratic in the piece's length.
    if (request.faceText !== undefined && request.faceText !== request.text) {
      shapeParts.push(['faceText', pieceFaceFacts(request.faceText).han ? 'H' : 'h']);
    }
    // The text of one sequence (a run's context or a tagged piece) shares the
    // non-CJK scripts of the whole sequence, so its fragments, words and
    // native units share one route (slotFallbackScripts). A sequence is
    // scanned once for all its fragments (pieceFaceFacts).
    const sequenceText = request.substituteContext?.text ?? request.faceText;
    const complexScripts = sequenceText !== undefined && sequenceText !== request.text
      ? pieceFaceFacts(sequenceText).complexScripts : complexFallbackScriptsOf(request.text);
    if (complexScripts.length > 0) shapeParts.push(['complexScripts', complexScripts.join(',')]);
    const shapeKey = JSON.stringify(shapeParts);
    const retainedShape = cached(shapeCache, shapeKey);
    if (retainedShape) return retainedShape;
    const grouped: {
      text: string; start: number; end: number; script: FontScriptSlot; breakBefore: boolean;
      substituteScript: boolean; range?: number;
    }[] = [];
    const graphemeBoundaries = Object.freeze(
      [...new Set([0, ...graphemeClusterOffsets(request.text), request.text.length])].sort((a, b) => a - b),
    );
    const graphemeStarts = new Set(graphemeBoundaries);
    const scalars = scalarsOf(request.text, crossing);
    scalars.forEach((scalar) => {
      const scopedSlot = Number(scopeDescriptor?.[scalar.start] ?? 0);
      if (scopedSlot > 0) {
        scalar.inScope = true;
        scalar.slot = SCOPE_SLOTS[scopedSlot - 1]!;
      }
    });
    for (const scalar of scalars) {
      const previous = grouped.at(-1);
      if (previous?.script === scalar.slot && previous.substituteScript === scalar.inScope
        && previous.range === scalar.range) {
        previous.text += scalar.text;
        previous.end = scalar.end;
      } else if (crossing) {
        grouped.push({
          text: scalar.text,
          start: scalar.start,
          end: scalar.end,
          script: scalar.slot,
          breakBefore: graphemeStarts.has(scalar.start),
          substituteScript: scalar.inScope,
          range: scalar.range,
        });
      } else {
        grouped.push({
          text: scalar.text,
          start: scalar.start,
          end: scalar.end,
          script: scalar.slot,
          breakBefore: graphemeStarts.has(scalar.start),
          substituteScript: scalar.inScope,
        });
      }
    }
    // Text crossing language ranges resolves each group's faces for the
    // contiguous text of its slot whose face-selection inputs agree (the
    // same scope and the same regional w:eastAsia, §17.3.2.20): that is the
    // text an untagged run resolves as one group, so a w:val or w:bidi seam
    // never changes a face (its Han fact, for instance). Only then do the
    // ranges' Canvas languages apply.
    // The Han fact is the only fact of that text a resolution reads besides
    // its slot and complex scripts; it is taken once per contiguous text. Other text
    // (all text of a document without languages) allocates no table.
    const faceHanOf: boolean[] | undefined = crossing && request.faceText === undefined ? [] : undefined;
    if (crossing && faceHanOf) {
      faceHanTables += 1;
      for (let first = 0; first < grouped.length;) {
        let last = first;
        let hasHan = containsHanScript(grouped[first]!.text);
        while (last + 1 < grouped.length && grouped[last + 1]!.script === grouped[first]!.script
          && grouped[last + 1]!.substituteScript === grouped[first]!.substituteScript
          && crossing.ranges[grouped[last + 1]!.range!]!.eastAsiaLanguage
            === crossing.ranges[grouped[first]!.range!]!.eastAsiaLanguage) {
          last += 1;
          hasHan ||= containsHanScript(grouped[last]!.text);
        }
        for (let index = first; index <= last; index += 1) faceHanOf[index] = hasHan;
        first = last + 1;
      }
    }
    const resolvedGroups = grouped.map((group, index) => {
      const resolveRequest: TextFontResolveRequest = {
        fonts: request.fonts,
        themeFonts: request.themeFonts,
        themeFontPresence: request.themeFontPresence,
        slot: group.script,
        text: request.faceText ?? group.text,
        // The language fields governing a group: its range's, else the request's.
        eastAsiaLanguage: (crossing ? crossing.ranges[group.range!]! : request).eastAsiaLanguage,
        weight: request.weight,
        style: request.style,
        genericFamily: request.genericFamily,
        // Carry the shared per-cluster scope; a fragment is never re-judged.
        ...(scopedBySlot.has(group.script) ? { substituteScope: group.substituteScript } : {}),
      };
      // A tagged piece's fragments share its whole-text face facts; any
      // other request resolves its own text directly.
      const han = request.faceText !== undefined ? pieceFaceFacts(request.faceText).han : faceHanOf?.[index];
      return {
        ...group,
        font: resolve(resolveRequest, han, complexScripts),
        // The inputs of that resolution, for its line box (lineBoxFaces).
        faceBasis: { request: resolveRequest, han },
      };
    });
    // Whether any §17.3.2.20 language can reach this text. Text without one
    // (all text of a document without languages) takes no language work
    // below: no slot language, tag or admission call per span.
    const pin = request.canvasLanguagePin;
    // (Field reads inline: text without languages calls nothing here.)
    const languageAware = pin !== undefined || request.language !== undefined
      || request.eastAsiaLanguage !== undefined || request.complexScriptLanguage !== undefined
      || request.scriptClassLanguage !== undefined || request.canvasEastAsiaLanguage !== undefined
      || request.languageRanges !== undefined;
    // §17.3.2.20 gives the language of the slot's text; it reaches Canvas
    // only where a named face of the route draws all of it. A generic or
    // last-resort fallback face is chosen per content language (CSS Fonts 4
    // §5.1/§5.4), so a language there would change the face, its advances
    // and weights rather than select forms (locl) within the face. A
    // decision retained for the piece (canvasLanguagePin) stands for text of
    // its slot group on its route.
    type ResolvedGroup = (typeof resolvedGroups)[number]
      & Pick<TextShapeSpan, 'semanticSlotSpans'> & { applied?: Readonly<{ lang: string | undefined }> };
    // Created only for such text: without it every applied language is
    // undefined (`appliedLanguage?.()`), and no closure is allocated.
    //
    // Bounded policy: scoped substitute routes carry no Canvas language
    // (language-parts.ts). Text shaped through a script-scoped visual
    // substitute (group.substituteScript, TextShapeSpan.substituteScope) is
    // one string for Canvas across font slots and routes (the scoped merge
    // below), so the independent §17.3.2.20 axes of its slots, each proved on
    // its own route, could only reach it by splitting that string or by
    // carrying one route's proof over another's text. Its language is always
    // withheld, exactly as for the same text without languages: it shapes,
    // segments, breaks, measures and paints as untagged text (lang inherit).
    // This is the one gate; ordinary routes keep their language decisions.
    const pinCovers = (group: ResolvedGroup): boolean => pin !== undefined
      && pin.group === languageSlotGroup(group.script) && pin.route === group.font.route.fingerprint;
    const requestedLanguage = (group: ResolvedGroup): string | undefined =>
      scriptSlotLanguage(crossing ? crossing.ranges[group.range!]! : request, group.script);
    // The named-family proof of `text` drawn as `group` draws it.
    const provedLanguage = (group: ResolvedGroup, text: string): string | undefined => {
      const slotLang = requestedLanguage(group);
      return slotLang !== undefined && input.measurer.namedFamiliesDraw?.({
        text: request.verticalForms ? withVerticalForms(text) : text,
        fontRoute: group.font.route, weight: group.font.weight, style: group.font.style,
      }) === true ? slotLang : undefined;
    };
    const appliedLanguage = !languageAware ? undefined : (group: ResolvedGroup): string | undefined => {
      if (group.applied) return group.applied.lang;
      let lang: string | undefined;
      if (group.substituteScript) {
        lang = undefined;
      } else if (pinCovers(group)) {
        lang = canvasLanguagePinAt(pin!, context.offset + group.start) ?? undefined;
      } else {
        lang = provedLanguage(group, group.text);
      }
      group.applied = { lang };
      return lang;
    };
    // Text crossing language ranges was grouped range by range, but the
    // coverage proof belongs to the text that requests one Canvas language
    // on one route, not to a raw range: an axis the slot does not read
    // (w:bidi or w:eastAsia on Western text, w:val on complex-script text)
    // must not change which text is proved together. Contiguous groups of
    // one slot, route and face that request the same (canonical) Canvas
    // language are proved once, as one text, and share that decision.
    if (crossing && appliedLanguage) {
      const groups = resolvedGroups as ResolvedGroup[];
      for (let first = 0; first < groups.length;) {
        const head = groups[first]!;
        let last = first;
        if (!head.substituteScript && !pinCovers(head)) {
          const requested = requestedLanguage(head);
          let text = head.text;
          while (last + 1 < groups.length) {
            const next = groups[last + 1]!;
            if (next.substituteScript || next.script !== head.script
              || next.font.route.fingerprint !== head.font.route.fingerprint
              || next.font.weight !== head.font.weight || next.font.style !== head.font.style
              || pinCovers(next) || requestedLanguage(next) !== requested) break;
            text += next.text;
            last += 1;
          }
          if (last > first) {
            const applied = { lang: provedLanguage(head, text) };
            for (let index = first; index <= last; index += 1) groups[index]!.applied = applied;
          }
        }
        first = last + 1;
      }
    }
    // Bounded policy: a cursively joined word that crosses an applied-
    // language seam carries no Canvas language (language-parts.ts). Canvas
    // shapes one string in one `lang`, so two languages on either side of a
    // seam between two joining letters (Unicode Joining_Type) would paint
    // them unjoined. Where the seam is the only thing that would split the
    // string (same slot, scope and route on both sides), the whole word
    // (the run of such groups between whitespace) is withheld, so it is one
    // span again below and shapes, breaks, measures and paints exactly as
    // the same text without languages (lang inherit).
    if (crossing && appliedLanguage) {
      const groups = resolvedGroups as ResolvedGroup[];
      for (let first = 0; first < groups.length;) {
        let last = first;
        let joined = false;
        while (last + 1 < groups.length) {
          const previous = groups[last]!;
          const next = groups[last + 1]!;
          if (next.script !== previous.script || next.substituteScript !== previous.substituteScript
            || next.font.route.fingerprint !== previous.font.route.fingerprint
            || !wordSeamAt(request.text, next.start)) break;
          if (!joined && appliedLanguage(previous) !== appliedLanguage(next)
            && cursiveJoinAt(request.text, next.start)) joined = true;
          last += 1;
        }
        if (joined) {
          const withheld = { lang: undefined };
          for (let index = first; index <= last; index += 1) groups[index]!.applied = withheld;
        }
        first = last + 1;
      }
    }
    // Text crossing language ranges was grouped range by range. Ranges of
    // one slot that select the same faces and apply the same Canvas language
    // (admitted or withheld alike) are one span again: the seam between them
    // changes nothing Canvas shapes, so joining, kerning and ligatures cross
    // it exactly as in text without the seam.
    let ranged: ResolvedGroup[] = resolvedGroups;
    if (crossing) {
      ranged = [];
      for (const group of resolvedGroups as ResolvedGroup[]) {
        const previous = ranged.at(-1);
        if (previous && previous.range !== group.range && previous.script === group.script
          && previous.substituteScript === group.substituteScript
          && previous.font.route.fingerprint === group.font.route.fingerprint
          && appliedLanguage?.(previous) === appliedLanguage?.(group)) {
          ranged[ranged.length - 1] = { ...previous, text: previous.text + group.text, end: group.end, range: group.range };
        } else {
          ranged.push(group);
        }
      }
    }
    // Scoped text that resolves to the same effective face (same registered
    // resource, weight, style and source) is one string for Canvas, whichever
    // family name or slot requested it and whatever CSS fallback list follows.
    // Shaping it apart would break Arabic joining. Only in-scope spans
    // merge; ordinary spans start with per-slot runs, independently of the
    // registered physical-unit admission below. Scoped text carries no
    // Canvas language (appliedLanguage above), so it merges exactly as text
    // without languages does.
    const merged: ResolvedGroup[] = [];
    for (const group of ranged) {
      const previous = merged.at(-1);
      if (previous && previous.substituteScript && group.substituteScript
        && sameEffectiveFace(previous.font, group.font)) {
        merged[merged.length - 1] = {
          ...previous, text: previous.text + group.text, end: group.end,
          ...(crossing ? { range: group.range } : {}),
        };
      } else {
        merged.push(group);
      }
    }

    // Semantic slots select faces per scalar (§17.3.2.26); they need not
    // create a native shaping seam when the exact physical face is proven.
    // Keep the existing scoped Arabic merge above independent of this gate.
    // Uniform ordinary allocation permits one physical shape/paint across a
    // SINGLE word slot seam: width correction with split paint loses GSUB.
    // A builder-owned pure trailing U+0020 span is allowed separately; its
    // full face/cmap/allocation proof is unchanged. Multiple ordinary WORD
    // seams retain baseline partition/placement. Joining
    // alternating slots would turn its cached one-scalar acquisitions into
    // repeated full-tail native shaping during emergency wrapping. This is
    // a structural admission limit, not a text-length or font heuristic.
    // The existing one-grapheme contract remains independent; kerning-off
    // multi-grapheme GSUB is unqualified and retains baseline as well.
    // The slots of the piece as the same text without language seams has
    // them: text crossing language ranges was grouped range by range, so its
    // adjacent groups of one slot and route, which differ in the applied
    // language alone, are one slot here. Every structural admission below
    // reads these, so a language seam neither adds a slot seam nor removes
    // one (text without ranges: the groups themselves).
    const slots: readonly ResolvedGroup[] = !crossing ? merged : (() => {
      const joined: ResolvedGroup[] = [];
      for (const group of merged) {
        const previous = joined.at(-1);
        if (previous && previous.script === group.script && previous.substituteScript === group.substituteScript
          && previous.font.route.fingerprint === group.font.route.fingerprint) {
          joined[joined.length - 1] = { ...previous, text: previous.text + group.text, end: group.end };
        } else {
          joined.push(group);
        }
      }
      return joined;
    })();
    const joinGrapheme = request.joinRegisteredGrapheme === true
      && registeredLatinMarkGraphemeCandidate(request.text) && graphemeBoundaries.length === 2;
    // Emergency slicing can leave only highAnsi body + its ASCII SPACE tail.
    // Retained paint still draws this adopted physical piece as one string;
    // splitting its measurement would lose a native body/separator pair.
    // Only exact slices of a previously adopted piece get this zero-word-seam
    // exception. Fresh words and expanded/generated probes keep the ordinary
    // predicate. The parent's Latin character may have been cut away (e.g.
    // km² SPACE -> ² SPACE); its alphabet bound is still checked on the slice.
    // Every suffix scalar still passes the same face/route/cmap
    // proof below; provenance alone never admits a resource or peer.
    const joinedLatinSlice = request.registeredLatinPieceText === request.text
      && slots.length === 2 && slots[0]!.script === 'highAnsi'
      && slots[0]!.text.length > 0 && /^ +$/u.test(slots[1]!.text);
    const joinLatin = request.joinRegisteredLatinSlots === true && request.kerning === true
      && ((registeredLatinSingleSeamCandidate(slots) && registeredLatinSlotRunCandidate(request.text))
        || (joinedLatinSlice && REGISTERED_LATIN_SLOT_CHARSET.test(request.text)));
    if ((joinGrapheme || joinLatin) && slots.length > 1 && scopeDescriptor === undefined) {
      const first = merged[0]!;
      const face = first.font;
      const metric = face.resourceIdentity ? registeredMetrics.get(metricTupleKey(
        face.resourceIdentity, face.resolvedFamily, face.weight, face.style,
      )) : undefined;
      // Repeated letters/marks do not change cmap admission. Deduplicate
      // coverage work for long pieces and avoid a per-peer filter allocation.
      const scalars = [...new Set(Array.from(request.text, scalar => scalar.codePointAt(0)!))];
      const coveredCount = (ranges: readonly (readonly [number, number])[]) => {
        let count = 0;
        for (const cp of scalars) {
          let low = 0;
          let high = ranges.length;
          while (low < high) {
            const middle = (low + high) >>> 1;
            if (ranges[middle]![1] < cp) low = middle + 1;
            else high = middle;
          }
          if (low < ranges.length && ranges[low]![0] <= cp) count += 1;
        }
        return count;
      };
      const ranges = metric?.unicodeRanges;
      // This join guard is stricter than selected line-metric admission:
      // every snapshot peer must explicitly cover all or none of the
      // physical unit. Unknown or partial cmap coverage declines joining;
      // geometry selection remains the separate line-metric policy.
      const covered = ranges !== undefined && coveredCount(ranges) === scalars.length
        && (metricsByCanvasFace.get(canvasFaceKey(face.resolvedFamily, face.weight, face.style)) ?? [])
          .every(peer => peer === metric || (peer.unicodeRanges !== undefined
            && [0, scalars.length].includes(coveredCount(peer.unicodeRanges))));
      if ((face.source === 'embedded' || face.source === 'local') && face.resourceIdentity
        && covered && merged.every(group => !group.substituteScript
          && (group.script === 'ascii' || group.script === 'highAnsi')
          && group.font.source === face.source && group.font.resourceIdentity === face.resourceIdentity
          && group.font.resolvedFamily === face.resolvedFamily
          && group.font.weight === face.weight && group.font.style === face.style
          && group.font.route.fingerprint === face.route.fingerprint)) {
        const semanticSlotSpans = Object.freeze(slots.map(group => Object.freeze({
          start: group.start, end: group.end, script: group.script, font: group.font,
        })));
        // The joined unit is one physical string on one route across its
        // slots, and Canvas shapes one string in one language, so its
        // language is decided once, for the whole of it.
        //
        // Bounded policy: a registered-slot word that crosses a
        // requested-language seam carries no Canvas language
        // (language-parts.ts). Where its text requests different (canonical)
        // Canvas languages, or retains different decisions, no one language
        // stands for it and per-stretch shaping would split the physical
        // string, so its language is withheld: it shapes, measures, breaks
        // and paints exactly as the same text without languages (one span,
        // lang inherit). Text requesting one language is proved once over
        // the whole unit (a retained decision stands), admitted or withheld
        // as one. Requests are read per original range group
        // (resolvedGroups), before any join of withheld ranges.
        let applied: { lang: string | undefined } | undefined;
        if (crossing && appliedLanguage) {
          const decision = (group: ResolvedGroup): string => pinCovers(group)
            ? `p${canvasLanguagePinAt(pin!, context.offset + group.start) ?? ''}`
            : `r${requestedLanguage(group) ?? ''}`;
          const groups = resolvedGroups as ResolvedGroup[];
          const head = decision(groups[0]!);
          applied = { lang: !groups.every(group => decision(group) === head) ? undefined
            : pinCovers(groups[0]!) ? canvasLanguagePinAt(pin!, context.offset + groups[0]!.start) ?? undefined
              : provedLanguage(first, request.text) };
        }
        merged.splice(0, merged.length, { ...first, text: request.text, end: request.text.length,
          applied, semanticSlotSpans });
      }
    }

    const spans = merged.map((resolved): TextShapeSpan => {
      // An admitted language becomes part of the span's route: the route
      // measures the span here, and every later consumer compares, caches and
      // paints by that route.
      const lang = appliedLanguage?.(resolved);
      const { substituteScript, font, applied: _applied, range: _range, faceBasis, ...group } = resolved;
      const fontRoute = lang === undefined ? font.route : canvasFontRouteWithLanguage(font.route, lang);
      const boxFaces = lineBoxFaces(font, group.text, group.script, faceBasis, complexScripts);
      const glyphRequest = {
        text: group.text,
        fontRoute,
        fontSizePt: request.fontSizePt,
        weight: font.weight,
        style: font.style,
        letterSpacingPt: request.letterSpacingPt ?? 0,
        kerning: wordArabicTextKerned(group.text) ? true : request.kerning,
        ...(request.baseDirection !== undefined ? { baseDirection: request.baseDirection } : {}),
      };
      const measurement = request.measure === false ? {
        advancePt: 0,
        ascentPt: 0,
        descentPt: 0,
      } : measureGlyph(glyphRequest);
      // The font box of the faces that paint the span (lineBoxFaces): one
      // face's, or the union of several. It is the span's line box only:
      // advance, ink and ascentPt/descentPt stay the paint route's. A union
      // lends no line metric (no one face draws the whole span), so the span
      // keeps the paint resolution's, which then declines for want of
      // coverage and leaves this measured box.
      let box: { ascentPt: number; descentPt: number } | undefined;
      if (boxFaces && request.measure !== false) {
        for (const face of boxFaces.union ?? [boxFaces.font!]) {
          const measured = face === font ? measurement : measureGlyph({
            ...glyphRequest,
            fontRoute: lang === undefined ? face.route : canvasFontRouteWithLanguage(face.route, lang),
          });
          box = { ascentPt: Math.max(box?.ascentPt ?? measured.ascentPt, measured.ascentPt),
            descentPt: Math.max(box?.descentPt ?? measured.descentPt, measured.descentPt) };
        }
      }
      return Object.freeze({
        ...group, ...measurement,
        font, fontRoute,
        ...(boxFaces?.font ? { lineBoxFont: boxFaces.font } : {}),
        ...(box ? { lineBox: Object.freeze(box) } : {}),
        // Excluded spans also depend on the full run: a mark attached to a
        // Latin base must not become Arabic proof when measured in isolation.
        ...(scopeDescriptor !== undefined ? { substituteScope: substituteScript } : {}),
      });
    });
    const diagnostics = spans.flatMap(span => span.semanticSlotSpans
      ? span.semanticSlotSpans.flatMap(slot => slot.font.diagnostics) : span.font.diagnostics);
    const inkBounds = spans.length > 0 && spans.every((span) => span.inkBounds !== undefined)
      ? (() => {
          let originPt = 0;
          let xMinPt = Number.POSITIVE_INFINITY;
          let xMaxPt = Number.NEGATIVE_INFINITY;
          let ascentPt = 0;
          let descentPt = 0;
          for (const span of spans) {
            const ink = span.inkBounds as GlyphInkBounds;
            xMinPt = Math.min(xMinPt, originPt + ink.xMinPt);
            xMaxPt = Math.max(xMaxPt, originPt + ink.xMaxPt);
            ascentPt = Math.max(ascentPt, ink.ascentPt);
            descentPt = Math.max(descentPt, ink.descentPt);
            originPt += span.advancePt;
          }
          return Object.freeze({ xMinPt, xMaxPt, ascentPt, descentPt });
        })()
      : undefined;
    // A valid long run can retain one ordinary font slot per scalar. Keep
    // metric aggregation independent of the engine's call-argument limit;
    // spreading those spans into Math.max would throw before layout starts.
    let totalAdvancePt = 0, ascentPt = 0, descentPt = 0;
    let lineBoxAscentPt = 0, lineBoxDescentPt = 0;
    for (const span of spans) {
      totalAdvancePt += span.advancePt;
      ascentPt = Math.max(ascentPt, span.ascentPt);
      descentPt = Math.max(descentPt, span.descentPt);
      const spanLineBox = span.lineBox ?? span;
      lineBoxAscentPt = Math.max(lineBoxAscentPt, spanLineBox.ascentPt);
      lineBoxDescentPt = Math.max(lineBoxDescentPt, spanLineBox.descentPt);
    }
    const lineBox = spans.some(span => span.lineBox !== undefined)
      ? Object.freeze({ ascentPt: lineBoxAscentPt, descentPt: lineBoxDescentPt }) : undefined;
    let nativeVisiblePrefix: NativeVisiblePrefixAuthority | undefined;
    let nativePrefixEnd: number | undefined;
    if (request.baseDirection === 'rtl' && request.measure !== false
      && request.clusterGeometry !== false && spans.length === 1
      && request.text.endsWith(' ')) {
      let end = request.text.length;
      while (end > 0 && request.text.charCodeAt(end - 1) === 32) end--;
      if (end > 0) nativePrefixEnd = end;
    }
    const clusters = request.clusterGeometry === false
      ? undefined
      : (() => {
          const prefixAdvance = contextualPrefixReader(request, spans, totalAdvancePt,
            measureContextualPrefix, nativePrefixEnd === undefined ? undefined : (boundary, span, prefixRequest, measuredPrefix) => {
              // This exact native request already supplied the contextual
              // prefix advance. Retain its actual ink only at the FINAL
              // visible boundary; never retain every prefix measurement.
              if (boundary === nativePrefixEnd && span.start === 0
                && measuredPrefix.nativeBaseDirection === 'rtl'
                && measuredPrefix.horizontalInkBoundsAreTight === true
                && measuredPrefix.inkBounds
                && Number.isFinite(measuredPrefix.advancePt) && measuredPrefix.advancePt >= 0
                && Number.isFinite(measuredPrefix.ascentPt) && Number.isFinite(measuredPrefix.descentPt)
                && Object.values(measuredPrefix.inkBounds).every(Number.isFinite)) {
                nativeVisiblePrefix = Object.freeze({
                  endUTF16: boundary,
                  request: Object.freeze(prefixRequest),
                  measurement: Object.freeze({
                    advancePt: measuredPrefix.advancePt, ascentPt: measuredPrefix.ascentPt,
                    descentPt: measuredPrefix.descentPt,
                    nativeBaseDirection: measuredPrefix.nativeBaseDirection,
                    horizontalInkBoundsAreTight: true as const,
                    inkBounds: Object.freeze({ xMinPt: measuredPrefix.inkBounds.xMinPt,
                      xMaxPt: measuredPrefix.inkBounds.xMaxPt, ascentPt: measuredPrefix.inkBounds.ascentPt,
                      descentPt: measuredPrefix.inkBounds.descentPt }),
                  }),
                });
              }
            });
          const selected: Array<{ start: number; end: number }> = [];
          if (request.clusterGeometry === 'spaces') {
            // Scalar spaces need not start a grapheme (Prepend + SPACE).
            // Acquire their exact contextual prefix difference; gap
            // selection independently rejects cuts inside a grapheme.
            for (let start = request.text.indexOf(' '); start >= 0;
              start = request.text.indexOf(' ', start + 1)) {
              selected.push({ start, end: start + 1 });
            }
          } else {
            for (let index = 0; index < graphemeBoundaries.length - 1; index += 1) {
              selected.push({ start: graphemeBoundaries[index]!, end: graphemeBoundaries[index + 1]! });
            }
          }
          return Object.freeze(selected.map(({ start, end }) => {
            const offsetPt = prefixAdvance(start);
            return Object.freeze({
              range: Object.freeze({ start, end }),
              offsetPt,
              advancePt: prefixAdvance(end) - offsetPt,
            });
          }));
        })();
    const result: TextShapeResult = Object.freeze({
      advancePt: totalAdvancePt,
      // Empty fitting prefixes have no native glyph operation to contradict
      // the requested base; nonempty text still needs every actual span receipt.
      ...(request.baseDirection !== undefined && (request.text.length === 0
        || spans.length > 0 && spans.every(span => span.nativeBaseDirection === request.baseDirection))
        ? { nativeBaseDirection: request.baseDirection } : {}),
      ascentPt,
      descentPt,
      ...(inkBounds ? { inkBounds } : {}),
      ...(inkBounds && spans.every((span) => span.horizontalInkBoundsAreTight === true)
        ? { horizontalInkBoundsAreTight: true }
        : {}),
      spans: Object.freeze(spans),
      ...(lineBox ? { lineBox } : {}),
      graphemeBoundaries,
      ...(clusters ? { clusters } : {}),
      diagnostics: Object.freeze(diagnostics),
    });
    const entry: ShapeEntry = nativeVisiblePrefix
      ? Object.freeze({ shape: result, visiblePrefix: nativeVisiblePrefix }) : result;
    retain(shapeCache, shapeKey, entry, shapeCacheLimit);
    return entry;
  }
  routeOrdinalTableSizes.set(service, () => routeOrdinals.size);
  scopeScanStats.set(service, () => Object.freeze({ scans: scopeScans, utf16Units: scopeUtf16Units }));
  return service;
}

/** Whether the boundary at UTF-16 offset `at` of `text` lies inside a word:
 * neither neighbouring code unit is whitespace. */
function wordSeamAt(text: string, at: number): boolean {
  return at > 0 && at < text.length && !/\s/u.test(text[at - 1]!) && !/\s/u.test(text[at]!);
}

/** Whether the letters on either side of the boundary at UTF-16 offset `at`
 * of `text` join cursively (Unicode Joining_Type): the nearest non-
 * transparent character before it joins to its following side (D, L, or
 * the join-causing C, which includes ZWJ) and the nearest after it joins to
 * its preceding side (D, R, C). A non-joining character between them (U,
 * which includes ZWNJ) breaks the join. */
function cursiveJoinAt(text: string, at: number): boolean {
  let before = at;
  let preceding: number | undefined;
  while (before > 0) {
    const low = text.charCodeAt(before - 1);
    const pair = low >= 0xdc00 && low <= 0xdfff && before > 1 ? 2 : 1;
    const cp = text.codePointAt(before - pair)!;
    before -= pair;
    if (joiningType(cp) !== 'T') { preceding = cp; break; }
  }
  if (preceding === undefined || !joinsToFollowing(preceding)) return false;
  for (let after = at; after < text.length;) {
    const cp = text.codePointAt(after)!;
    if (joiningType(cp) !== 'T') return joinsToPreceding(cp);
    after += cp > 0xffff ? 2 : 1;
  }
  return false;
}
