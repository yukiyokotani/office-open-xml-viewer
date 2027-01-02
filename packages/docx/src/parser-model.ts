import type { ShapeTextBodyAcquisitionFacts, VmlShapeAcquisitionFacts } from './layout/types.js';
import {
  automaticSpacingNeighbourhood,
  paragraphGapFoldOf,
  resolveAutomaticParagraphMarginsPt,
  type AutomaticSpacingNeighbourhood,
} from './layout/paragraph-spacing.js';
import type {
  ReservedNoteSeparatorsInput,
  ReservedNoteSeparatorStoriesInput,
  ReservedNoteSeparatorStoryInput,
  NoteSeparatorMark,
  NoteSeparatorInput,
  NoteNumberingInput,
  SectionNoteNumberingInput,
  SelectedNoteSeparatorParagraphsInput,
} from './layout/body-layout-input.js';
import { wordKerningApplies, wordNoteNumberFormat, wordNoteNumberStartIsValid } from './layout/line-compatibility.js';
import type {
  BodyElement,
  DocParagraph,
  DocRun,
  DocxDocumentModel,
  DocxTextRun,
  FieldRun,
  HeadersFooters,
  NumberingInfo,
  LineNumbering,
  ShapeRun,
  DocTable,
  TextPath,
  TblpPr,
} from './types.js';
import type {
  DeepReadonly,
  SectionFlow,
  NumberingMarkerShapeInput,
  FloatingTablePositionInput,
  SourceRef,
  TableFormatInput,
  TableRowExceptionInput,
  TableRowHeightInput,
  VmlTextPathAcquisitionInput,
} from './layout/types.js';
import type { MathOccurrence } from './layout/resources.js';
import {
  documentPageBackgroundStory,
  documentPageObjects,
  type PageObjectStoryWire,
} from './page-object-wire.js';
import { mathOccurrence, withLineRoom } from './layout/math-drawings.js';
import { computeSectionColumns } from './layout-context.js';
import { anchorOccurrenceKey, chartResourceKey, mathResourceKey, sourceKey } from './layout/source-key.js';
import { mathFallbackText } from './layout/math-fallback-text.js';
import type {
  ComplexFieldBoundaryInput,
  TextFontSlotPresence,
  TextFontSlots,
  UnavailableDrawingAcquisitionRun,
} from './layout/text.js';
import type { ParagraphAcquisitionInput, ParagraphAcquisitionRun, ParagraphLayoutSource, VmlHorizontalRuleInput } from './layout/text.js';
import type { AnchorAcquisitionInput, InternalAnchorRunWire } from './layout/anchor-input.js';
import {
  paragraphTypographyAcquisitionInput,
  runTypographyAcquisitionInput,
  type InternalParagraphTypographyWire,
  type InternalRunTypographyWire,
} from './layout/typography-input.js';
import { deepFreezePlainData, snapshotPlainData } from './layout/plain-data.js';
import type { NoteSeparatorParticipant } from './layout/reserved-note-separators.js';
import {
  normalizeTextBoxInput,
  type TextBoxAcquisitionInput,
} from './layout/textbox-input.js';
import {
  effectiveTableWidthKind,
  projectTableColumnLayoutInput,
  projectEffectiveTablePreferredWidthPt,
  tableDxaPtFromLexical,
  tableWidthConstraintFromLexical,
  type TableAcquisitionInput,
  type TableCellLayoutAcquisitionWire,
  type TableLayoutAcquisitionWire,
  type TableLayoutSource,
  type TableMarginAcquisitionWire,
  type TablePropertyExceptionAcquisitionWire,
  type TableRowHeightAcquisitionWire,
  type TableRowLayoutAcquisitionWire,
  type TableSourceAcquisitionInput,
  type TableSourceSemanticInput,
  type TableWidthAcquisitionWire,
} from './layout/table-source-acquisition.js';
import {
  sectionPageBox,
  type BodySectionIndexInput,
  type BodySectionOccurrence,
  type PageSheetOrientation,
} from './layout/context.js';
import { normalizeAdjacentTables, type AdjacentTableSequenceInput } from './layout/adjacent-tables.js';
import { repeatedFootnoteLastReferenceIndexes } from './layout/note-reference-ownership.js';
import { isWrapFloat } from './float-layout.js';
import type {
  BodyLayoutAcquisitionInput,
  BodyLayoutInput,
  BodyLayoutSequenceEntryFor,
} from './layout/body-layout-input.js';
import { pageObjectStorySource, projectBodyLayoutInput } from './layout/body-layout-input.js';
import { isNoteSeparatorMarkerRun, isNoteSeparatorStoryRuns, noteSeparatorMarkerAdvancePt } from './layout/selected-note-separators.js';
import { buildDocxCompatProfile, type DocxCompatSettingsInput } from './layout/compat-profile.js';
import { pageBackgroundAcquisitionInput, pageBackgroundStorySource } from './layout/page-background.js';
import type { BodyAcquisitionInputProjections } from './layout/acquisition-input-projections.js';
import type { DocumentTypographySettingsInput } from './layout-context.js';
import { isInklessParagraph, isSwallowedHiddenParagraph } from './layout/paragraph-visibility.js';
import { cellParagraphOwnsNoFlow } from './layout/table-cell-blocks.js';
import { collectBodyFrameGroups } from './layout/frame.js';
import {
  WORD_CONTEXTUAL_SPACING_CELL_EDGES,
  WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT,
  wordHiddenParagraphRetainedBreaks,
  wordSectionMarkSpaceAfterFoldPt,
  type WordHiddenParagraphRunFact,
} from './layout/body-pagination-compatibility.js';
import {
  cellOwnedGridFramePosition,
  wordTableCellSpacingValuePt,
  wordTableMarginValuePt,
  wordTableRowHeightRule,
} from './layout/table-compatibility.js';
import {
  mapParseDiagnostics,
  type ParseDiagnosticWire,
} from './layout/diagnostics.js';

export type {
  CellIntrinsicWidths,
  TableAcquisitionInput,
  TableCellLayoutAcquisitionWire,
  TableLayoutAcquisitionWire,
  TableLayoutKindAcquisitionWire,
  TableMarginAcquisitionWire,
  TablePropertyExceptionAcquisitionWire,
  TableRowHeightAcquisitionWire,
  TableRowLayoutAcquisitionWire,
  TableSourceAcquisitionInput,
  TableSourceSemanticInput,
  TableWidthAcquisitionWire,
} from './layout/table-source-acquisition.js';

export interface InternalRunFontSlots {
  readonly direct: TextFontSlots;
  readonly theme: TextFontSlots;
  readonly themePresent: TextFontSlotPresence;
}

/** Parser-emitted metadata intentionally kept outside the stable public model.
 * Ordinary text and field results share these resolved WordprocessingML axes. */
export interface InternalRunSlotMetadata {
  fontFamilyHighAnsi?: string | null;
  fontSlots?: InternalRunFontSlots;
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
  /** The one language of all the text where the source resolved it by its
   * own script classification (ODF 1.3 Part 3 §20.358); empty: none. */
  langScriptClass?: string;
  /** Axes named empty at the deepest level naming them (layout/text.ts canvasLanguageAxes). */
  langEastAsiaAutomatic?: boolean;
  langBidiAutomatic?: boolean;
}

/** Adds the §17.3.2.20 language fields of numbering and paragraph-mark run
 * properties to a shape input being built (layout/text.ts
 * canvasLanguageAxes for the automatic axes; kept local: this module imports
 * only types from there). Properties naming no language beyond the regional
 * w:eastAsia add nothing, and the caller then makes no call. */
function addMarkLanguageFields(
  input: { -readonly [K in keyof NumberingMarkerShapeInput]: NumberingMarkerShapeInput[K] },
  facts: Readonly<InternalRunSlotMetadata>,
): void {
  if (facts.lang !== undefined) input.language = facts.lang;
  const bidi = facts.langBidiAutomatic ? undefined : facts.langBidi;
  if (bidi !== undefined) input.complexScriptLanguage = bidi;
  if (facts.langEastAsiaAutomatic) input.canvasEastAsiaLanguage = null;
  if (facts.langScriptClass !== undefined) input.scriptClassLanguage = facts.langScriptClass;
}

function isListLabel(value: unknown): value is 'start' | 'end' | 'center' {
  return value === 'start' || value === 'end' || value === 'center';
}

interface InternalNoBreakHyphenWire {
  readonly __optionalHyphen?: boolean;
  readonly __rubyBaseContinuation?: boolean;
  readonly __symbolCharacter?: boolean;
  /** Explicit advance (pt) of each U+0020, from producers other than DOCX. */
  readonly __spaceAdvancePt?: number;
  /** The run belongs to a list label emitted as leading runs by producers
   * other than DOCX, with the label's alignment at its start position. */
  readonly __listLabel?: 'start' | 'end' | 'center';
  /** The shown value of a text field, in right-to-left text of producers
   * other than DOCX. */
  readonly __fieldValue?: boolean;
  readonly __noBreakBefore?: boolean;
  readonly __noBreakAfter?: boolean;
  /** UTF-16 offsets immediately after the injected U+002D glyph. */
  readonly __noBreakHyphenOffsets?: readonly number[];
}

/** Effective parser-owned run facts used by non-content glyphs such as list
 * markers and paragraph marks. Kept off the stable public document model. */
export interface InternalRunFontFacts extends InternalRunSlotMetadata {
  /** Numbering-level facts: the level rPr is `w:vanish` (§17.9.6 + §17.3.2.41). */
  vanish?: boolean;
  /** Numbering-level facts: the author ("" if omitted) of the tracked insertion
   * of the paragraph mark (§17.13.5.18). */
  insertedBy?: string;
  fontFamily?: string | null;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  kerning?: number;
  /** Paragraph-mark and numbering facts: w:position (§17.3.2.24, pt, positive raises). */
  position?: number;
}

export interface InternalNumberingInfo extends NumberingInfo {
  fontFacts?: InternalRunFontFacts;
  /** What the number switches of STYLEREF show (reference-fields.ts). */
  __referenceNumbers?: readonly string[];
}

export interface InternalDocParagraph extends DocParagraph {
  numbering: InternalNumberingInfo | null;
  paragraphMarkFontFacts?: InternalRunFontFacts;
  readonly __complexFieldBoundaries?: readonly InternalComplexFieldBoundaryWire[];
  __runRevisions?: readonly (DocRun['revision'] | null)[];
  /** Parser-private: the paragraph follows a break paragraph and is of
   * measured text source (WORD_PAGE_BREAK_LINE_OCCUPANCY). */
  readonly __measuredText?: true;
  /** topLinePunct is on and the source paragraph of this piece (which may
   *  be split at a page or column break) holds a positional tab or field
   *  result text,
   *  which the topLinePunct layout scope leaves out. A parser fact, not
   *  part of the public paragraph. */
  readonly __topLinePunctSourceExcluded?: boolean;
  /** Note shapes the paragraph carries (withNoteShapeHostParagraph), numbered
   * after its runs. */
  __carriedAnchorRuns?: readonly DocRun[];
  /** Names of the bookmarks between the block before and this paragraph. */
  readonly __bookmarksBefore?: readonly string[];
}

type UnavailableDrawingRunWire = Omit<
  UnavailableDrawingAcquisitionRun,
  'anchorAcquisitionInput'
> & InternalAnchorRunWire;

interface UnavailableDrawingSidecarEntry {
  /** Insertion point in the stable public `runs` array. Equal insertion points
   * retain parser order. */
  readonly publicRunIndex: number;
  readonly run: Readonly<UnavailableDrawingRunWire>;
}

/** Parser-only flow occurrences removed from the stable public document model.
 * The normalized paragraph identity is the ownership boundary: acquisition can
 * reconstruct the authored run order, while callers observing/serializing
 * `DocxDocumentModel` see only the declared `DocRun` union. */
/** ECMA-376 §17.3.2.24 position (pt) of the run hosting an inline object,
 * keyed by the normalized public run. The parser wire carries it as a private
 * field; normalization moves it here so the public model never exposes it. */
const inlineObjectPositions = new WeakMap<object, number>();

/** WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT and
 * WORD_SECTION_MARK_DRAWINGS_JOIN_NEXT: normalized paragraphs that join
 * their next sibling, decided again by every normalization of their story
 * (never a field of the public model). */
const joinsNextParagraphs = new WeakSet<object>();

/** WORD_CONTINUOUS_SECTION_MARK_SPACING: the part of its space before that a
 * paragraph opening a continuous section shares with the space after of the
 * section mark above it (never a change of the public model). */
const sectionMarkFoldsPt = new WeakMap<object, number>();

/** Body paragraphs after a break paragraph, of measured text source, from the parser's private
 * `__measuredText` (WORD_PAGE_BREAK_LINE_OCCUPANCY). */
const measuredTextParagraphs = new WeakSet<object>();

/** WORD_PAGE_BREAK_LINE_OCCUPANCY: the parser's fact that the paragraph
 * follows a break paragraph and its raw source holds only measured text runs
 * (no break, no section properties), with no field open around it (parser break_line_source,
 * decided before any Markup Compatibility processing). The one source of
 * truth: nothing here re-derives it from the projected runs. */
function isMeasuredTextParagraph(paragraph: DocParagraph): boolean {
  return measuredTextParagraphs.has(paragraph)
    || (paragraph as InternalDocParagraph).__measuredText === true;
}
const unavailableDrawingSidecars = new WeakMap<
  DocParagraph,
  readonly UnavailableDrawingSidecarEntry[]
>();

function unavailableDrawingEntries(
  paragraph: Readonly<DocParagraph>,
): readonly UnavailableDrawingSidecarEntry[] {
  return unavailableDrawingSidecars.get(paragraph as DocParagraph) ?? [];
}

function paragraphRunsWithUnavailableDrawings(
  paragraph: Readonly<DocParagraph>,
): readonly Readonly<DocRun | UnavailableDrawingRunWire>[] {
  const entries = unavailableDrawingEntries(paragraph);
  if (entries.length === 0) {
    return paragraph.runs as readonly Readonly<DocRun>[];
  }
  const runs: Readonly<DocRun | UnavailableDrawingRunWire>[] = [];
  let entryIndex = 0;
  for (let publicRunIndex = 0; publicRunIndex <= paragraph.runs.length; publicRunIndex += 1) {
    while (entries[entryIndex]?.publicRunIndex === publicRunIndex) {
      runs.push(entries[entryIndex]!.run);
      entryIndex += 1;
    }
    if (publicRunIndex < paragraph.runs.length) {
      runs.push(paragraph.runs[publicRunIndex]!);
    }
  }
  return runs;
}

function paragraphHasUnavailableDrawing(paragraph: Readonly<DocParagraph>): boolean {
  return unavailableDrawingEntries(paragraph).length > 0;
}

export interface InternalComplexFieldBoundaryWire {
  readonly occurrenceId: number;
  readonly boundary: 'start' | 'end';
  readonly runIndex: number;
  readonly fieldType: 'ref' | 'pageRef' | 'other';
  readonly instruction: string;
  readonly hyperlinkAnchor?: string;
  readonly locked?: true;
}

type TextOnlyMetadata = Pick<
  DocxTextRun,
  | 'ruby' | 'revision' | 'hyperlink' | 'hyperlinkAnchor'
  | 'underlineStyle' | 'underlineColor' | 'colorAuto' | 'border'
  | 'snapToGrid' | 'charSpacing' | 'charScale' | 'fitTextVal' | 'fitTextId'
  | 'position' | 'kerning' | 'eastAsianVert' | 'eastAsianVertCompress'
>;

export type InternalTextRun = DocxTextRun & InternalRunSlotMetadata;
export type InternalFieldRun = FieldRun & Partial<TextOnlyMetadata> & InternalRunSlotMetadata;
export type InternalTextBearingRun = InternalTextRun | InternalFieldRun;
export type InternalMathRun = Extract<DocRun, { type: 'math' }> & {
  readonly source: SourceRef;
  readonly resourceKey: string;
};

export { documentPageBackgroundStory, documentPageObjects, type PageObjectStoryWire };

/** Private producer settings (never authored by OOXML, and not part of the
 * public `DocumentSettings`): a model source sets them on the settings it
 * hands over. */
export interface ProducerDocumentSettings {
  /** Every column of a multi-column section owns its footnote band, as
   *  LibreOffice lays out footnotes. */
  readonly __footnoteColumnBands?: boolean;
  /** Header and footer stories are shown whole, without Word's displayed
   *  extent (word-header-footer-displayed-extent), as LibreOffice does. */
  readonly __wholeHeaderFooterStories?: boolean;
  readonly __physicalSectionParity?: boolean;
  /** Lines snapped to an active line grid count cells from each face's own
   *  line box, without Word's Far East 1.3 x usWin rule, as LibreOffice
   *  does, and take their whole cells at the page edge (no grid-leading
   *  overhang). */
  readonly __plainFontLineBoxes?: boolean;
  /** Unsnapped lines take each face's own normal line with its line gap
   *  below the baseline, and a proportional line's extra space may hang
   *  below a page's bottom, as LibreOffice lays lines out
   *  (LIBREOFFICE_FONT_LINE_BOX, LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT);
   *  its runs name no direction (LIBREOFFICE_PARAGRAPH_BIDI). */
  readonly __libreOfficeLineBoxes?: boolean;
  /** With `__libreOfficeLineBoxes`: lines in a Far East face keep Word's
   *  projection (LibreOffice's MsWordCompGridMetrics). */
  readonly __libreOfficeMsWordGridMetrics?: boolean;
  /** With `__libreOfficeLineBoxes`: AddExternalLeading off (no line gap). */
  readonly __libreOfficeNoExternalLeading?: boolean;
  /** Part 4 §14.8.3.29 `w:noLeading` (WORD_NO_LEADING_LINE). */
  readonly __noLeading?: boolean;
  /** A cantSplit row no band holds keeps the band-end clip, and header rows
   *  repeat wherever they fit, those of nested tables included, without
   *  word-over-page-cant-split-clip, word-repeated-header-row-admission,
   *  word-nested-table-header-rows-once, word-over-band-exact-row and
   *  word-over-band-cell-unit. */
  readonly __plainTableRowPagination?: boolean;
  /** With it: a table placed from the page may pass the bottom margin
   *  (LIBREOFFICE_BREAKING_FRAME). */
  readonly __pageTablesPassMargin?: boolean;
}

/** The producer settings of a model; none is set for a DOCX document. */
export function producerDocumentSettings(doc: DocxDocumentModel): ProducerDocumentSettings {
  return (doc.settings ?? {}) as ProducerDocumentSettings;
}

export interface InternalDocxDocumentModel extends DocxDocumentModel {
  fontFamilyCharsets?: Record<string, string>;
  /** ST_Panose by family from w:panose1 or the theme font scheme. */
  fontFamilyPanoses?: Record<string, string>;
  /** §17.8.3.20 `<w:sig w:csb0>` per font-table name (OS/2 ulCodePageRange1, hex). */
  fontFamilyCodePages?: Record<string, string>;
  /** §17.8.3.1 `<w:altName>` names per primary font-table name, in authored order. */
  fontFamilyAltNames?: Record<string, readonly string[]>;
  __pageObjects?: PageObjectStoryWire[];
  readonly diagnostics?: readonly ParseDiagnosticWire[];
  /** Styles that STYLEREF fields of headers and footers can name. */
  readonly __styleReferences?: readonly string[];
  readonly __pageLayoutSettings?: Readonly<{
    mirrorMargins?: boolean;
    gutterAtTop?: boolean;
    bookFoldPrinting?: boolean;
    bookFoldRevPrinting?: boolean;
    printTwoOnOne?: boolean;
  }>;
  readonly __noteLayoutSettings?: Readonly<{
    footnotePosition?: string;
    endnotePosition?: string;
    footnoteNumberFormat?: string;
    footnoteNumberStart?: number;
    endnoteNumberFormat?: string;
    endnoteNumberStart?: number;
    footnoteNumberRestart?: string;
    endnoteNumberRestart?: string;
    footnoteNumberCustomFormat?: string;
    endnoteNumberCustomFormat?: string;
    /** §17.11.5/.11 section-wide overrides, one entry per body section. */
    sectionNoteNumbering?: readonly Readonly<{
      footnote?: InternalNoteNumberingWire;
      endnote?: InternalNoteNumberingWire;
      /** §17.11.21 w:pos of the section's own footnotePr (§17.11.11). */
      footnotePosition?: string;
      /** The section's w15:footnoteColumns w:val ('' without one). */
      footnoteColumns?: string;
    }>[];
    footnoteSeparator?: NoteSeparatorMark;
    endnoteSeparator?: NoteSeparatorMark;
    endnoteContinuationSeparator?: NoteSeparatorMark;
    footnoteContinuationSeparator?: NoteSeparatorMark;
    /** word-note-vml-host-paragraph: the empty Normal paragraph appended to
     * the main story with the VML shapes taken out of the notes. */
    noteShapeHostParagraph?: DocParagraph;
    /** The shapes each note gives up to that paragraph, by note. */
    noteShapes?: readonly Readonly<{
      kind: 'footnote' | 'endnote'; id: string; runs: readonly DocRun[];
      /** Each moved run's revision, aligned with runs. */
      __runRevisions?: readonly unknown[];
    }>[];
    footnoteContinuationUsesSeparator?: boolean;
    /** Ordinary DOCX producer only: effective paragraphs of separator
     * stories; see SelectedNoteSeparatorParagraphsInput. */
    footnoteSeparatorStory?: DocParagraph[];
    footnoteContinuationSeparatorStory?: DocParagraph[];
    endnoteSeparatorStory?: DocParagraph[];
    endnoteContinuationSeparatorStory?: DocParagraph[];
    /** Ordinary DOCX producer only: the footnote continuationNotice story's
     * paragraphs (§17.18.33). */
    footnoteContinuationNoticeStory?: DocParagraph[];
    /** Earlier parser wire supplied a single effective paragraph per role. */
    footnoteSeparatorParagraph?: DocParagraph;
    footnoteContinuationSeparatorParagraph?: DocParagraph;
    endnoteSeparatorParagraph?: DocParagraph;
    endnoteContinuationSeparatorParagraph?: DocParagraph;
    /** Producer extension only (not WordprocessingML); see
     * ReservedNoteSeparatorsInput. */
    reservedSeparators?: ReservedNoteSeparatorsInput;
  }>;
  readonly __documentTypographySettings?: Readonly<{
    normalStyleFontSizePt?: number;
    defaultParagraphStyleId?: string;
  }>;
  /** ECMA-376 §17.2.1 background, present only while §17.15.1.26
   * displayBackgroundShape is on; see layout/page-background.ts. */
  readonly __pageBackground?: unknown;
}

export function documentTypographySettingsInput(
  doc: DocxDocumentModel,
): DocumentTypographySettingsInput {
  const authored = (doc as InternalDocxDocumentModel)
    .__documentTypographySettings?.normalStyleFontSizePt;
  return snapshotPlainData({
    normalStyleFontSizePt:
      typeof authored === 'number' && Number.isFinite(authored) && authored > 0
        ? authored
        : 10,
  }, 'DOCX document typography settings input');
}

export interface DocumentPageLayoutSettingsInput {
  readonly physicalSectionParity?: boolean;
  readonly mirrorMargins: boolean;
  readonly gutterAtTop: boolean;
  readonly bookFoldPrinting: boolean;
  readonly bookFoldRevPrinting: boolean;
  readonly printTwoOnOne: boolean;
}

function documentPageLayoutSettingsInput(
  doc: DocxDocumentModel,
): DocumentPageLayoutSettingsInput {
  const settings = (doc as InternalDocxDocumentModel).__pageLayoutSettings;
  return snapshotPlainData({
    ...(producerDocumentSettings(doc).__physicalSectionParity ? { physicalSectionParity: true } : {}),
    mirrorMargins: settings?.mirrorMargins === true,
    gutterAtTop: settings?.gutterAtTop === true,
    bookFoldPrinting: settings?.bookFoldPrinting === true,
    bookFoldRevPrinting: settings?.bookFoldRevPrinting === true,
    printTwoOnOne: settings?.printTwoOnOne === true,
  }, 'DOCX page layout settings input');
}

/** Parser wire of one note properties element's numbering facts. */
interface InternalNoteNumberingWire {
  readonly format?: string;
  readonly customFormat?: string;
  readonly start?: number;
  readonly restart?: string;
}

export interface DocumentNoteLayoutSettingsInput {
  readonly footnotePosition: string;
  readonly sectionFootnotePositions?: readonly string[];
  readonly endnotePosition: string;
  readonly footnoteNumbering: NoteNumberingInput;
  readonly endnoteNumbering: NoteNumberingInput;
  readonly sectionNoteNumbering?: readonly SectionNoteNumberingInput[];
  readonly footnoteSeparator: NoteSeparatorInput;
  readonly endnoteSeparator: NoteSeparatorInput;
  readonly endnoteContinuationSeparator: NoteSeparatorInput;
  readonly footnoteContinuationSeparator: NoteSeparatorInput;
  readonly footnoteContinuationUsesSeparator?: true;
  readonly footnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput;
  readonly endnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput;
  readonly footnoteContinuationNoticeParagraphs?: readonly DeepReadonly<DocParagraph>[];
  readonly reservedSeparators?: ReservedNoteSeparatorsInput;
}

function noteSeparatorInput(value: unknown): NoteSeparatorInput {
  if (value === undefined) return 'default';
  if (value === 'short' || value === 'full' || value === 'none') return value;
  // A producer cannot silently admit an unsupported authored story by
  // emitting a misspelled/custom mode that is then replaced with a default.
  throw new Error('Unsupported note separator');
}

/** Check only the closed tags of retained reserved separator facts. The
 * paragraph/run payloads keep the producer's shared schema and are copied,
 * private keys included, by the single snapshot of the settings input; full
 * validation happens once at normalization (layout/reserved-note-separators). */
function isWireRecord(value: unknown): value is Readonly<Record<string, unknown>> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function reservedNoteSeparatorStoryInput(story: ReservedNoteSeparatorStoryInput): void {
  // Only records reach the spacing pass; the closed record shape is
  // validated at normalization.
  if (!isWireRecord(story) || (story.rule !== undefined && !isWireRecord(story.rule))) {
    throw new Error('Unsupported reserved note separator story');
  }
  const mark = story.rule?.mark;
  if (mark !== undefined && mark !== 'short' && mark !== 'full') {
    throw new Error('Unsupported reserved note separator story');
  }
}

function reservedNoteSeparatorsInput(
  value: ReservedNoteSeparatorsInput | undefined,
  fixedParagraphAutoSpacing: boolean,
): Readonly<{ reservedSeparators?: ReservedNoteSeparatorsInput }> {
  if (value === undefined) return {};
  if (!isWireRecord(value as unknown)) throw new Error('Unsupported reserved note separator story');
  // Reserved stories are not ordinary numbered-note bodies and do not enter
  // normalizeBody. Resolve their effective automatic spacing flags here with
  // the same document setting and amount as other stories (a standalone
  // paragraph: no box edge or list neighbour), before canonical acquisition.
  // At most two kinds × three roles are visited; clone only changed
  // ancestry, then use the enclosing single frozen snapshot.
  const normalizeStory = (story: ReservedNoteSeparatorStoryInput): ReservedNoteSeparatorStoryInput => {
    reservedNoteSeparatorStoryInput(story);
    const authored = story.paragraph;
    if (!isWireRecord(authored) || !isWireRecord(authored.paragraph)) return story;
    const paragraph = authored.paragraph;
    if (paragraph.beforeAutospacing !== true && paragraph.afterAutospacing !== true) return story;
    const spacing = resolveAutomaticParagraphMarginsPt(paragraph, fixedParagraphAutoSpacing);
    if (spacing.spaceBefore === paragraph.spaceBefore && spacing.spaceAfter === paragraph.spaceAfter) return story;
    return { ...story, paragraph: { ...authored, paragraph: { ...paragraph, ...spacing } } };
  };
  const normalizeKind = (kind: ReservedNoteSeparatorStoriesInput | undefined): ReservedNoteSeparatorStoriesInput | undefined => {
    if (kind === undefined) return kind;
    if (!isWireRecord(kind)) throw new Error('Unsupported reserved note separator story');
    const separator = normalizeStory(kind.separator);
    const continuationSeparator = normalizeStory(kind.continuationSeparator);
    const continuationNotice = normalizeStory(kind.continuationNotice);
    return separator === kind.separator && continuationSeparator === kind.continuationSeparator && continuationNotice === kind.continuationNotice
      ? kind : { ...kind, separator, continuationSeparator, continuationNotice };
  };
  const footnote = normalizeKind(value.footnote);
  const endnote = normalizeKind(value.endnote);
  return { reservedSeparators: footnote === value.footnote && endnote === value.endnote
    ? value : { ...value, footnote, endnote } };
}

/** The footnote continuation notice (§17.18.33) is laid out as a shared
 * separator-like story: paragraphs of text, fields, line breaks and inline
 * pictures without numbering or frames (the shape a selected separator story
 * holds, isNoteSeparatorStoryRuns). A story in another shape is not printed,
 * as before the notice was supported. A story whose every paragraph is an
 * inkless paragraph with a vanished mark owns no flow (the reserved notice's
 * `hidden`), so it reserves nothing. */
function representableContinuationNotice(story: readonly DocParagraph[] | undefined): boolean {
  if (!story?.length) return false;
  if (story.every((paragraph) => paragraph.markVanish === true && isInklessParagraph(paragraph))) return false;
  return story.every((paragraph) => paragraph.numbering == null && paragraph.framePr == null
    && !paragraphHasUnavailableDrawing(paragraph)
    && isNoteSeparatorStoryRuns(paragraph.runs ?? []));
}

/** Read one separator role from either parser wire representation. */
export function selectedNoteSeparatorStory(
  settings: InternalDocxDocumentModel['__noteLayoutSettings'],
  kind: 'footnote' | 'endnote',
  role: 'separator' | 'continuationSeparator',
): readonly DocParagraph[] | undefined {
  const key = role === 'separator' ? `${kind}Separator` as const : `${kind}ContinuationSeparator` as const;
  const story = settings?.[`${key}Story`];
  const paragraph = settings?.[`${key}Paragraph`];
  return story ?? (paragraph === undefined ? undefined : [paragraph]);
}

/** Ordinary DOCX effective separator paragraphs (both note kinds). Each enters
 * only beside its own Short/Full/None mark; the closed shape is validated once at
 * normalization (layout/selected-note-separators). Automatic paragraph spacing
 * resolves here with the same document setting as every other story. */
function selectedNoteSeparatorParagraphsInput(
  settings: InternalDocxDocumentModel['__noteLayoutSettings'],
  fixedParagraphAutoSpacing: boolean,
): Readonly<{ footnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput;
  endnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput }> {
  const resolve = (story: readonly DocParagraph[] | undefined, mark: unknown): readonly DocParagraph[] | undefined => {
    if (story === undefined) return undefined;
    if (mark !== 'short' && mark !== 'full' && mark !== 'none') throw new Error('Unsupported note separator story paragraph');
    return story.map((paragraph) => paragraph.beforeAutospacing !== true && paragraph.afterAutospacing !== true
      ? paragraph
      : { ...paragraph, ...resolveAutomaticParagraphMarginsPt(paragraph, fixedParagraphAutoSpacing) });
  };
  const separator = resolve(selectedNoteSeparatorStory(settings, 'footnote', 'separator'), settings?.footnoteSeparator);
  const continuationSeparator = resolve(
    selectedNoteSeparatorStory(settings, 'footnote', 'continuationSeparator'), settings?.footnoteContinuationSeparator,
  );
  const endnoteSeparator = resolve(selectedNoteSeparatorStory(settings, 'endnote', 'separator'), settings?.endnoteSeparator);
  const endnoteContinuationSeparator = resolve(
    selectedNoteSeparatorStory(settings, 'endnote', 'continuationSeparator'), settings?.endnoteContinuationSeparator,
  );
  return {
    ...(endnoteSeparator || endnoteContinuationSeparator ? { endnoteSeparatorParagraphs: {
      ...(endnoteSeparator ? { separator: endnoteSeparator } : {}),
      ...(endnoteContinuationSeparator ? { continuationSeparator: endnoteContinuationSeparator } : {}),
    } } : {}),
    ...(separator || continuationSeparator ? { footnoteSeparatorParagraphs: {
      ...(separator ? { separator } : {}),
      ...(continuationSeparator ? { continuationSeparator } : {}),
    } } : {}),
  };
}

/** Effective note numbering of one note kind: the §17.11.17/.18 numFmt
 * (`custom:<pattern>` for a custom numFmt/@format) under Word's defaults,
 * the §17.11.20 numStart and the §17.11.19 numRestart
 * (WORD_NOTE_NUMBER_FORMAT_DEFAULTS). Word reads numStart as an
 * unsignedShort; another producer keeps any safe integer. */
function noteNumberingInput(
  kind: 'footnote' | 'endnote',
  wire: InternalNoteNumberingWire,
  word: boolean,
): NoteNumberingInput {
  const start = wire.start;
  const restart = wire.restart === 'eachSect' || (wire.restart === 'eachPage' && kind === 'footnote')
    ? wire.restart
    : 'continuous';
  return {
    format: wire.format === 'custom' && typeof wire.customFormat === 'string' && wire.customFormat.length > 0
      ? `custom:${wire.customFormat}`
      : wordNoteNumberFormat(kind, wire.format),
    start: typeof start === 'number' && Number.isSafeInteger(start)
      && (!word || wordNoteNumberStartIsValid(start)) ? start : 1,
    restart,
  };
}

/** Field-wise §17.11.5/.11 override of document-wide numbering facts. */
function mergedNoteNumberingWire(
  document: InternalNoteNumberingWire,
  section: InternalNoteNumberingWire | undefined,
): InternalNoteNumberingWire {
  if (!section) return document;
  const format = section.format ?? document.format;
  return {
    ...(format === undefined ? {} : { format }),
    ...(section.format !== undefined
      ? (section.customFormat === undefined ? {} : { customFormat: section.customFormat })
      : (document.customFormat === undefined ? {} : { customFormat: document.customFormat })),
    ...((section.start ?? document.start) === undefined ? {} : { start: section.start ?? document.start }),
    ...((section.restart ?? document.restart) === undefined ? {} : { restart: section.restart ?? document.restart }),
  };
}

function documentNoteLayoutSettingsInput(
  doc: DocxDocumentModel,
): DocumentNoteLayoutSettingsInput {
  const settings = (doc as InternalDocxDocumentModel).__noteLayoutSettings;
  const word = (doc.settings as Readonly<{ __libreOfficeLineBoxes?: boolean }> | undefined)
    ?.__libreOfficeLineBoxes !== true;
  const documentWire = (kind: 'footnote' | 'endnote'): InternalNoteNumberingWire => {
    const format = kind === 'footnote' ? settings?.footnoteNumberFormat : settings?.endnoteNumberFormat;
    const customFormat = kind === 'footnote'
      ? settings?.footnoteNumberCustomFormat : settings?.endnoteNumberCustomFormat;
    const start = kind === 'footnote' ? settings?.footnoteNumberStart : settings?.endnoteNumberStart;
    const restart = kind === 'footnote' ? settings?.footnoteNumberRestart : settings?.endnoteNumberRestart;
    return {
      ...(format === undefined ? {} : { format }),
      ...(customFormat === undefined ? {} : { customFormat }),
      ...(start === undefined ? {} : { start }),
      ...(restart === undefined ? {} : { restart }),
    };
  };
  const footnoteWire = documentWire('footnote');
  const endnoteWire = documentWire('endnote');
  const sectionNoteNumbering = settings?.sectionNoteNumbering?.length
    ? settings.sectionNoteNumbering.map((section) => ({
      footnote: noteNumberingInput('footnote', mergedNoteNumberingWire(footnoteWire, section.footnote), word),
      endnote: noteNumberingInput('endnote', mergedNoteNumberingWire(endnoteWire, section.endnote), word),
    }))
    : undefined;
  return snapshotPlainData({
    // §17.11.21/.22 defaults when w:pos is absent. A section's own footnotePr
    // position (§17.11.11) places its footnotes; the DOCX parser keeps no
    // settings.xml position (WORD_FOOTNOTE_BENEATH_TEXT). The document
    // reports the first section position other than pageBottom.
    // The DOCX parser states section positions only; a model from another
    // source may state one document position instead.
    footnotePosition: settings?.footnotePosition ?? (settings?.sectionNoteNumbering ?? [])
      .map((section) => section.footnotePosition ?? 'pageBottom')
      .find((position) => position !== 'pageBottom') ?? 'pageBottom',
    ...(settings?.sectionNoteNumbering?.some((section) => section.footnotePosition !== undefined) ? {
      sectionFootnotePositions: settings.sectionNoteNumbering.map((section) => section.footnotePosition ?? 'pageBottom'),
    } : {}),
    endnotePosition: settings?.endnotePosition ?? 'docEnd',
    footnoteNumbering: noteNumberingInput('footnote', footnoteWire, word),
    endnoteNumbering: noteNumberingInput('endnote', endnoteWire, word),
    ...(sectionNoteNumbering ? { sectionNoteNumbering } : {}),
    footnoteSeparator: noteSeparatorInput(settings?.footnoteSeparator),
    endnoteSeparator: noteSeparatorInput(settings?.endnoteSeparator),
    endnoteContinuationSeparator: noteSeparatorInput(settings?.endnoteContinuationSeparator),
    footnoteContinuationSeparator: noteSeparatorInput(settings?.footnoteContinuationSeparator),
    ...(settings?.footnoteContinuationUsesSeparator === true ? { footnoteContinuationUsesSeparator: true as const } : {}),
    ...selectedNoteSeparatorParagraphsInput(settings, doc.settings?.doNotUseHtmlParagraphAutoSpacing === true),
    ...(representableContinuationNotice(settings?.footnoteContinuationNoticeStory) ? {
      // A standalone story: automatic spacing resolves as for any paragraph.
      footnoteContinuationNoticeParagraphs: settings!.footnoteContinuationNoticeStory!.map((paragraph) =>
        paragraph.beforeAutospacing !== true && paragraph.afterAutospacing !== true ? paragraph
          : { ...paragraph, ...resolveAutomaticParagraphMarginsPt(paragraph, doc.settings?.doNotUseHtmlParagraphAutoSpacing === true) }),
    } : {}),
    // Closed tags only here; the source-model adapter validates the complete
    // shape and normalizes these facts into canonical reserved stories.
    ...reservedNoteSeparatorsInput(settings?.reservedSeparators, doc.settings?.doNotUseHtmlParagraphAutoSpacing === true),
  }, 'DOCX note layout settings input');
}

interface InternalSectionPlacementWire {
  readonly sectionId: string;
  readonly sectionBidi?: boolean;
  readonly vAlign?: string | null;
  readonly lineNumbering?: LineNumbering | null;
  readonly docGridType?: string | null;
  readonly docGridLinePitch?: number | null;
  readonly docGridCharSpace?: number | null;
  readonly gutterPt?: number | null;
  readonly rtlGutter?: boolean | null;
  /** Producer extension only (never WordprocessingML): the canonical
   * counter-clockwise page frame no Transitional token selects. */
  readonly sectionFlow?: SectionFlow | null;
  readonly pageBordersAuthored?: boolean;
  readonly pageBorders?: import('./types.js').PageBorders | null;
  readonly pageGeometry?: Readonly<{
    pageWidth?: number | null;
    pageHeight?: number | null;
    marginTop?: number | null;
    marginRight?: number | null;
    marginBottom?: number | null;
    marginLeft?: number | null;
    headerDistance?: number | null;
    footerDistance?: number | null;
  }> | null;
  /** §17.6.13 pgSz/@orient; present whenever the sectPr authors pgSz. */
  readonly pageOrient?: string | null;
  /** The section ends in a mark that would stand alone on its page. */
  readonly endingMarkAlone?: boolean;
}

type InternalSectionBreak = Extract<BodyElement, { type: 'sectionBreak' }> & {
  readonly __sectionPlacement?: InternalSectionPlacementWire;
};

type InternalSectionProps = DocxDocumentModel['section'] & {
  readonly __sectionPlacement?: InternalSectionPlacementWire;
};

/** Immutable parser-private section placement input. It is intentionally kept
 * outside BodyElement/DocxDocumentModel's stable declaration surface. */
export interface SectionPlacementInput {
  readonly sectionId: string;
  readonly sectionBidi: boolean;
  readonly vAlign: string | null;
  readonly lineNumbering: Readonly<LineNumbering> | null;
  readonly docGridType: string | null;
  readonly docGridLinePitch: number | null;
  readonly docGridCharSpace: number | null;
  readonly gutterPt: number | null;
  readonly rtlGutter: boolean | null;
  readonly pageBordersAuthored: boolean;
  readonly pageBorders: Readonly<import('./types.js').PageBorders> | null;
  readonly pageGeometry: InternalSectionPlacementWire['pageGeometry'];
  /** §17.6.13 sheet orientation of an authored pgSz; null when pgSz is absent. */
  readonly pageOrient: PageSheetOrientation | null;
  /** Canonical counter-clockwise page frame; absent for OOXML sections. */
  readonly sectionFlow?: SectionFlow;
}

/** Admit a producer's section frame once, before any layout input exists.
 * It refines only the nominal `btLr` token, so it must agree with it. */
function sectionFlowFacts(
  wire: InternalSectionPlacementWire | undefined,
  textDirection: string | null | undefined,
): Readonly<{ sectionFlow?: SectionFlow }> {
  const flow = wire?.sectionFlow;
  if (flow === undefined || flow === null) return {};
  if (flow !== 'bottomToTop') throw new TypeError(`Invalid section flow ${String(flow)}`);
  if (textDirection !== 'btLr') {
    throw new TypeError(
      `Section flow ${flow} contradicts text direction ${JSON.stringify(textDirection ?? null)}`,
    );
  }
  return { sectionFlow: flow };
}

interface DocumentSectionPlacementInputs {
  readonly endingSections: ReadonlyMap<number, SectionPlacementInput>;
  readonly finalSection: SectionPlacementInput;
}

function normalizeSectionGeometryWire(
  geometry: InternalSectionPlacementWire['pageGeometry'],
): Readonly<Partial<import('./types.js').SectionGeom>> {
  if (!geometry) return Object.freeze({});
  return Object.freeze(Object.fromEntries(Object.entries(geometry).filter(
    (entry): entry is [string, number] => typeof entry[1] === 'number',
  )) as Partial<import('./types.js').SectionGeom>);
}

function sectionPlacementFacts(input: SectionPlacementInput): import('./layout/context.js').SectionPlacementFacts {
  return Object.freeze({
    ...input,
    pageGeometry: normalizeSectionGeometryWire(input.pageGeometry),
  });
}

const sectionPlacementInputsByDocument = new WeakMap<object, DocumentSectionPlacementInputs>();
// The paginator seam receives two independent identity inputs. Nest the cache so
// reusing one body with a different final SectionProps cannot inherit stale final
// placement facts. Each entry remains an acquisition-time snapshot: subsequent
// caller mutation of the same SectionProps object does not rewrite retained data.
const sectionPlacementInputsByBody = new WeakMap<
  object,
  WeakMap<object, DocumentSectionPlacementInputs>
>();

interface InternalTable extends DocTable {
  readonly __tableLayout?: TableLayoutAcquisitionWire;
}

type InternalTableRow = DocTable['rows'][number] & {
  readonly __tableRowLayout?: TableRowLayoutAcquisitionWire;
};

type InternalTableCell = DocTable['rows'][number]['cells'][number] & {
  readonly __tableCellLayout?: TableCellLayoutAcquisitionWire;
};

const tableAcquisitionInputs = new WeakMap<object, TableAcquisitionInput>();
const tableFormatInputs = new WeakMap<object, TableFormatInput>();
const tableSourceAcquisitionInputs = new WeakMap<object, TableSourceAcquisitionInput>();
/** Tables of a cell that no regular paragraph of the cell follows.
 *
 * ECMA-376 §17.4.57 positions a table from "the next regular paragraph". A
 * cell that ends with the table, or with framed paragraphs alone after it, has
 * none, so there is nothing to position the table from and it takes its place
 * in the flow of the cell, as it does without tblpPr. Word's place for such a
 * table has not been measured. */
const unanchoredCellTables = new WeakSet<object>();

/** Snapshot serde-only table facts once at the parser/model boundary. Layout
 * receives only clone-safe immutable data, while hand-built public `DocTable`
 * values remain supported through aligned null entries and their public fields. */
export function tableAcquisitionInput(table: TableLayoutSource): TableAcquisitionInput {
  const cached = tableAcquisitionInputs.get(table);
  if (cached) return cached;
  const internal = table as Readonly<InternalTable>;
  const input = snapshotPlainData({
    table: internal.__tableLayout ?? null,
    rows: table.rows.map((row) => {
      const internalRow = row as Readonly<InternalTableRow>;
      return {
        row: internalRow.__tableRowLayout ?? null,
        cells: row.cells.map(
          (cell) => (cell as Readonly<InternalTableCell>).__tableCellLayout ?? null,
        ),
      };
    }),
  }, 'DOCX table acquisition input') as TableAcquisitionInput;
  tableAcquisitionInputs.set(table, input);
  return input;
}

const finiteOrNull = (value: number | null | undefined): number | null => (
  value != null && Number.isFinite(value) ? value : null
);

/** Detach only public semantics consumed by the column algorithm. Content and
 * nested tables remain owned by the document repository, preventing a table
 * fact per nesting level from retaining the same subtree repeatedly. */
function tableColumnSemanticInput(
  table: TableLayoutSource,
): TableSourceSemanticInput {
  return snapshotPlainData({
    // The stable TypeScript shape requires colWidths, but historical rich
    // textbox fixtures and JS callers may omit it. The pre-extraction column
    // path treated an absent parser grid as an empty compatibility grid.
    colWidths: (table.colWidths ?? []).map((width) => (
      Number.isFinite(width) && width >= 0 ? width : 0
    )),
    layout: table.layout ?? null,
    widthPt: finiteOrNull(table.widthPt),
    widthPct: finiteOrNull(table.widthPct),
    rows: table.rows.map((row) => ({
      gridBefore: finiteOrNull(row.gridBefore) ?? 0,
      gridAfter: finiteOrNull(row.gridAfter) ?? 0,
      cells: row.cells.map((cell) => ({
        colSpan: finiteOrNull(cell.colSpan) ?? 1,
        widthPt: finiteOrNull(cell.widthPt),
        widthPct: finiteOrNull(cell.widthPct),
        ...(cell.noWrap === true ? { noWrap: true } : {}),
      })),
    })),
  }, 'DOCX table column semantic input') as TableSourceSemanticInput;
}

/** Complete immutable table source fact. Layout can retain and replay this
 * value without a parser-model object, WeakMap, or acquisition callback. */
export function tableSourceAcquisitionInput(
  table: TableLayoutSource,
): TableSourceAcquisitionInput {
  const cached = tableSourceAcquisitionInputs.get(table);
  if (cached) return cached;
  const input = deepFreezePlainData({
    semantic: tableColumnSemanticInput(table),
    lexical: tableAcquisitionInput(table),
    format: tableFormatInput(table),
  }) as TableSourceAcquisitionInput;
  tableSourceAcquisitionInputs.set(table, input);
  return input;
}

/** Effective flow classification acquired before tblpPr defaults erase the
 * distinction governed by `word-effective-floating-table-positioning`. */
export function tableParticipatesInOrdinaryFlow(table: TableLayoutSource): boolean {
  return tableSourceAcquisitionInput(table).format.ordinaryFlow;
}

/** Positioning payload only when `word-effective-floating-table-positioning`
 * treats the authored tblpPr as effective. */
export function effectiveTablePositioning(table: TableLayoutSource): TblpPr | null {
  return tableSourceAcquisitionInput(table).format.positioning === null
    ? null
    : (table.tblpPr ?? null);
}

function floatingTablePositionInput(positioning: TblpPr): FloatingTablePositionInput {
  return {
    leftFromTextPt: positioning.leftFromText,
    rightFromTextPt: positioning.rightFromText,
    topFromTextPt: positioning.topFromText,
    bottomFromTextPt: positioning.bottomFromText,
    horzAnchor: positioning.horzAnchor,
    horzSpecified: positioning.horzSpecified,
    vertAnchor: positioning.vertAnchor,
    xPt: positioning.tblpX,
    yPt: positioning.tblpY,
    ...(positioning.tblpXSpec == null ? {} : { xAlign: positioning.tblpXSpec }),
    ...(positioning.tblpYSpec == null ? {} : { yAlign: positioning.tblpYSpec }),
  };
}

function finiteTableLexicalNumber(value: string | null, allowPercent: boolean): number | null {
  if (value === null) return null;
  const lexical = value.trim();
  const numeric = allowPercent && lexical.endsWith('%') ? lexical.slice(0, -1) : lexical;
  if (numeric.length === 0) return null;
  const parsed = Number(numeric);
  return Number.isFinite(parsed) ? parsed : null;
}

function tableTwipsValuePt(value: string | null | undefined): number | null {
  const parsed = finiteTableLexicalNumber(value ?? null, false);
  return parsed === null ? null : parsed / 20;
}

function normalizedTableHeightRule(rule: string): TableRowHeightInput['rule'] {
  if (rule === 'exact' || rule === 'atLeast') return rule;
  return 'auto';
}

function privateTableRowHeight(height: TableRowHeightAcquisitionWire): TableRowHeightInput {
  // `word-omitted-row-height-rule-at-least`: authored presence is semantic
  // input, not a parser implementation detail.
  return {
    rule: wordTableRowHeightRule(
      normalizedTableHeightRule(height.rule),
      height.ruleAuthored,
    ),
    valuePt: tableTwipsValuePt(height.value),
  };
}

function publicTableRowHeight(row: TableLayoutSource['rows'][number]): TableRowHeightInput | null {
  if (row.rowHeight === null || !Number.isFinite(row.rowHeight)) return null;
  // The public model writes an omitted hRule as its "auto" default and keeps
  // no authored-presence fact, so a public-only "auto" row with a height is
  // the omitted case (`word-omitted-row-height-rule-at-least`). Documents
  // parsed here carry the acquisition wire, where an explicit auto has no
  // minimum (ECMA-376 §17.4.80).
  const normalized = normalizedTableHeightRule(row.rowHeightRule);
  return {
    rule: normalized === 'auto' ? 'atLeast' : normalized,
    valuePt: row.rowHeight,
  };
}

function wordTableCellSpacingPt(
  ...widths: readonly (TableWidthAcquisitionWire | null | undefined)[]
): number | null {
  for (const width of widths) {
    if (!width) continue;
    // `word-table-cell-spacing-scope-shadow` resolves authored pct/auto/nil at
    // this precedence scope instead of exposing a lower scope.
    const kind = effectiveTableWidthKind(width);
    const valuePt = tableDxaPtFromLexical(width);
    const resolved = wordTableCellSpacingValuePt(kind, valuePt);
    if (resolved !== null) return resolved;
  }
  return null;
}

type TableMarginScope = 'cell' | 'exception' | 'table' | 'style';
type TableMarginEdge = 'top' | 'bottom' | 'start' | 'end';

function wordTableMarginPt(
  width: TableWidthAcquisitionWire | null | undefined,
  scope: TableMarginScope,
  edge: TableMarginEdge,
): number | null {
  if (!width) return null;
  const kind = effectiveTableWidthKind(width);
  // `word-table-margin-scope-shadow`
  return wordTableMarginValuePt({
    kind,
    dxaValuePt: kind === 'dxa' ? tableTwipsValuePt(width.value ?? '0') : null,
    scope,
    edge,
  });
}

function effectiveTableCellMargins(
  table: TableLayoutSource,
  cell: TableLayoutSource['rows'][number]['cells'][number],
  hasPrivateCellWire: boolean,
  cellMargins: TableMarginAcquisitionWire | null | undefined,
  exceptionMargins: TableMarginAcquisitionWire | null | undefined,
  tableMargins: TableMarginAcquisitionWire | null | undefined,
  styleMargins: TableMarginAcquisitionWire | null | undefined,
): TableFormatInput['rows'][number]['cells'][number] {
  const physical = (
    margins: TableMarginAcquisitionWire | null | undefined,
    edge: 'left' | 'right',
  ): Readonly<{ width: TableWidthAcquisitionWire | null | undefined; edge: 'start' | 'end'; physicalLeftAuthored: boolean }> => {
    // WORD_TABLE_MARGIN_HANG_SCOPE: start is the left margin and end the right
    // one, also under bidiVisual, and they win over left and right.
    const logicalEdge = edge === 'left' ? 'start' : 'end';
    const width = margins?.[logicalEdge] ?? margins?.[edge];
    return { width, edge: logicalEdge, physicalLeftAuthored: edge === 'left' && width != null };
  };
  const selectMargin = (
    edge: TableMarginEdge,
    ...candidates: readonly Readonly<{
      width: TableWidthAcquisitionWire | null | undefined;
      scope: TableMarginScope;
      edge?: TableMarginEdge;
      physicalLeftAuthored?: boolean;
    }>[]
  ): { value: number; originLeftMarginPt: number | null } | null => {
    for (const candidate of candidates) {
      const value = wordTableMarginPt(candidate.width, candidate.scope, candidate.edge ?? edge);
      if (value !== null) return { value, originLeftMarginPt: candidate.physicalLeftAuthored ? value : null };
    }
    return null;
  };
  const firstMargin = (...args: Parameters<typeof selectMargin>): number | null =>
    selectMargin(...args)?.value ?? null;
  const cellLeft = physical(cellMargins, 'left');
  const exceptionLeft = physical(exceptionMargins, 'left');
  const tableLeft = physical(tableMargins, 'left');
  const styleLeft = physical(styleMargins, 'left');
  const cellRight = physical(cellMargins, 'right');
  const exceptionRight = physical(exceptionMargins, 'right');
  const tableRight = physical(tableMargins, 'right');
  const styleRight = physical(styleMargins, 'right');
  const publicCellMargin = (value: number | null | undefined): number | null => (
    !hasPrivateCellWire && value != null && Number.isFinite(value) ? value : null
  );
  const publicLeft = publicCellMargin(cell.marginLeft);
  // Preserve provenance at the same cascade decision as the value.
  const left = selectMargin(cellLeft.edge, { ...cellLeft, scope: 'cell' })
    ?? (publicLeft === null ? null : { value: publicLeft, originLeftMarginPt: null })
    ?? selectMargin(exceptionLeft.edge,
      { ...exceptionLeft, scope: 'exception' },
      { ...tableLeft, scope: 'table' },
      { ...styleLeft, scope: 'style' },
    );
  const right = firstMargin(cellRight.edge,
    { ...cellRight, scope: 'cell' },
  ) ?? publicCellMargin(cell.marginRight) ?? firstMargin(exceptionRight.edge,
    { ...exceptionRight, scope: 'exception' },
    { ...tableRight, scope: 'table' },
    { ...styleRight, scope: 'style' },
  );
  return {
    originLeftMarginPt: left?.originLeftMarginPt ?? null,
    // Lexical presence, not resolution: an authored nil/auto/pct or logical
    // start/end element at any layer (cell, exception, table, style) counts.
    horizontalMarginsOmitted: hasPrivateCellWire
      && [cellMargins, exceptionMargins, tableMargins, styleMargins].every((margins) =>
        margins?.left == null && margins?.right == null && margins?.start == null && margins?.end == null),
    // Lexical: every layer authors horizontal margins only as dxa legacy
    // left/right elements, if at all (WORD_TABLE_NONLEADING_INDENT_SCOPE).
    dxaHorizontalMarginsOnly: hasPrivateCellWire
      && [cellMargins, exceptionMargins, tableMargins, styleMargins].every((margins) =>
        margins?.start == null && margins?.end == null
        && [margins?.left, margins?.right].every((width) => width == null || effectiveTableWidthKind(width) === 'dxa')),
    marginsPt: {
      top: firstMargin('top',
        { width: cellMargins?.top, scope: 'cell' },
      ) ?? publicCellMargin(cell.marginTop) ?? firstMargin('top',
        { width: exceptionMargins?.top, scope: 'exception' },
        { width: tableMargins?.top, scope: 'table' },
        { width: styleMargins?.top, scope: 'style' },
      ) ?? table.cellMarginTop,
      bottom: firstMargin('bottom',
        { width: cellMargins?.bottom, scope: 'cell' },
      ) ?? publicCellMargin(cell.marginBottom) ?? firstMargin('bottom',
        { width: exceptionMargins?.bottom, scope: 'exception' },
        { width: tableMargins?.bottom, scope: 'table' },
        { width: styleMargins?.bottom, scope: 'style' },
      ) ?? table.cellMarginBottom,
      left: left?.value ?? table.cellMarginLeft,
      right: right ?? table.cellMarginRight,
    },
  };
}

function normalizedTableRowException(
  exception: TablePropertyExceptionAcquisitionWire | null | undefined,
): TableRowExceptionInput | null {
  if (!exception) return null;
  const indentKind = exception.indent ? effectiveTableWidthKind(exception.indent) : null;
  return {
    preferredWidthAuthored: exception.preferredWidth != null,
    preferredWidth: tableWidthConstraintFromLexical(exception.preferredWidth),
    layout: exception.layout?.kind === 'fixed' || exception.layout?.kind === 'autofit'
      ? exception.layout.kind
      : null,
    justification: exception.justification,
    indentAuthored: exception.indent != null && (indentKind === 'dxa' || indentKind === 'nil'),
    indentPt: indentKind === 'nil'
      ? 0
      : tableDxaPtFromLexical(exception.indent),
    borders: exception.borders,
  };
}

/** Resolve parser-private and public-compatibility table formatting once. */
export function tableFormatInput(table: TableLayoutSource): TableFormatInput {
  const cached = tableFormatInputs.get(table);
  if (cached) return cached;
  const acquisition = tableAcquisitionInput(table);
  const ordinaryFlow = unanchoredCellTables.has(table)
    || (acquisition.table?.ordinaryFlow ?? table.tblpPr == null);
  const cellFrame = acquisition.table?.cellFrame;
  const rows = table.rows.map((row, rowIndex) => {
    const rowWire = acquisition.rows[rowIndex]?.row ?? null;
    const exception = rowWire?.exception ?? null;
    return {
      height: rowWire?.height ? privateTableRowHeight(rowWire.height) : publicTableRowHeight(row),
      cantSplit: row.cantSplit === true,
      ...((row as { __cutsInPlace?: boolean }).__cutsInPlace === true
        ? { cutsInPlace: true as const } : {}),
      repeatedHeader: row.isHeader === true,
      cellSpacingPt: wordTableCellSpacingPt(
        rowWire?.cellSpacing,
        exception?.cellSpacing,
        acquisition.table?.cellSpacing,
        rowWire?.styleCellSpacing,
      ) ?? 0,
      justification: rowWire?.justification ?? exception?.justification ?? null,
      exception: normalizedTableRowException(exception),
      cells: row.cells.map((cell, cellIndex) => {
        const wire = acquisition.rows[rowIndex]?.cells[cellIndex];
        return effectiveTableCellMargins(
          table, cell, wire != null, wire?.margins,
          exception?.cellMargins, acquisition.table?.cellMargins, rowWire?.styleCellMargins,
        );
      }),
    };
  });
  const input = snapshotPlainData({
    effectiveStyleId: acquisition.table?.effectiveStyleId ?? null,
    ordinaryFlow,
    ...(acquisition.table?.outerEdgeIndent === true ? { outerEdgeIndent: true } : {}),
    // §17.4.37 membership is decided by the parser; carry its facts verbatim.
    logicalSequenceId: acquisition.table?.logicalSequenceId ?? null,
    logicalRowOffset: acquisition.table?.logicalRowOffset ?? 0,
    logicalTotalRows: acquisition.table?.logicalTotalRows ?? 0,
    // Only the producer elects a grid owner; individual paragraph frame facts
    // never elect a nested OOXML table. Preserve authored TAP presence and
    // acquire bounded grid-frame policy at the table compatibility boundary.
    // `word-cell-owned-grid-frame`: a cell-owned TAP frame positions the table.
    positioning: ordinaryFlow ? null : cellFrame ? cellOwnedGridFramePosition(cellFrame)
      : table.tblpPr == null ? null : floatingTablePositionInput(table.tblpPr),
    rows,
    // `word-first-row-table-exception-scope` applies these selected facts
    // table-wide.
    firstRowException: rows[0]?.exception ?? null,
  }, 'DOCX table format input') as TableFormatInput;
  tableFormatInputs.set(table, input);
  return input;
}

export function adjacentTableSequenceInput(
  body: readonly BodyElement[],
): readonly import('./layout/adjacent-tables.js').AdjacentTableSequenceInput[] {
  return Object.freeze([...adjacentTableSequenceEntries(body)]);
}

/** Yield one source fact at a time so body acquisition never retains a second
 * body-sized array of these transient grouping inputs. */
function* adjacentTableSequenceEntries(
  body: readonly BodyElement[],
): Generator<AdjacentTableSequenceInput> {
  for (const element of body) {
    if (element.type !== 'table') {
      yield Object.freeze({ element, table: null });
      continue;
    }
    const format = tableFormatInput(element);
    // A hand-built public table has no acquisition wire and therefore no
    // parser-owned logical identity; it can never join a logical sequence.
    if (format.logicalSequenceId == null) {
      yield Object.freeze({ element, table: null });
      continue;
    }
    yield Object.freeze({
      element,
      table: Object.freeze({
        logicalSequenceId: format.logicalSequenceId,
        logicalRowOffset: format.logicalRowOffset ?? 0,
        logicalTotalRows: format.logicalTotalRows ?? 0,
        rowCount: element.rows.length,
      }),
    });
  }
}

type AcquiredBodySectionReference = Readonly<{
  sectionOccurrenceId: string;
  startType: string;
}>;

const bodySourceAt = (bodyIndex: number): SourceRef => Object.freeze({
  story: 'body', storyInstance: 'body', path: Object.freeze([bodyIndex]),
});

export interface PublicAnchorBridge {
  readonly occurrenceId: string;
  readonly pageOwned: boolean;
}

const PUBLIC_HOST_RELATIVE_ANCHOR_FRAMES = new Set(['paragraph', 'line', 'character']);

/** Compatibility projection for hand-built public anchor runs. Parser-owned
 * DrawingML facts always win and therefore never enter this fallback bridge. */
export function publicAnchorBridge(
  run: Readonly<DocRun>,
  source: SourceRef,
  runIndex: number,
): PublicAnchorBridge | null {
  if (
    (run.type !== 'shape' && run.type !== 'image' && run.type !== 'chart')
    || anchorAcquisitionInput(run) !== undefined
    || !isWrapFloat(run.wrapMode)
    || (run.type !== 'shape' && !run.anchor)
    || run.widthPt <= 0
    || run.heightPt <= 0
  ) return null;
  const horizontalReference = run.anchorXRelativeFrom
    ?? (run.anchorXFromMargin ? 'margin' : 'page');
  const verticalReference = run.anchorYRelativeFrom
    ?? (run.anchorYFromPara ? 'paragraph' : 'page');
  const paragraphId = `${source.story}:${source.storyInstance}:${source.path.join('.')}`;
  return Object.freeze({
    occurrenceId: run.type === 'shape'
      ? `public-shape:${paragraphId}:${runIndex}`
      : `public-anchor:${paragraphId}:${runIndex}`,
    pageOwned: !PUBLIC_HOST_RELATIVE_ANCHOR_FRAMES.has(horizontalReference)
      && !PUBLIC_HOST_RELATIVE_ANCHOR_FRAMES.has(verticalReference),
  });
}

function acquiredBodyParagraph(paragraph: DocParagraph, source: SourceRef, ownsPageBreak = true) {
  const joinsNext = joinsNextParagraphs.has(paragraph);
  const carriesAnchorRuns = ((paragraph as Readonly<{ __carriedAnchorRuns?: readonly DocRun[] }>)
    .__carriedAnchorRuns?.length ?? 0) > 0;
  const hostRelative = new Set(['paragraph', 'line', 'character']);
  const pageOwnedAnchorOccurrenceIds = Object.freeze([...new Set(
    paragraphRunsWithUnavailableDrawings(paragraph).flatMap((run, runIndex) => {
      const internalRun = run as Readonly<DocRun | UnavailableDrawingRunWire>;
      if (
        run.type !== 'shape'
        && run.type !== 'image'
        && run.type !== 'chart'
        && internalRun.type !== 'unavailableDrawing'
      ) return [];
      const acquisition = anchorAcquisitionInput(internalRun);
      if (!acquisition) {
        const bridge = internalRun.type === 'unavailableDrawing'
          ? null
          : publicAnchorBridge(internalRun as Readonly<DocRun>, source, runIndex);
        return bridge?.pageOwned ? [bridge.occurrenceId] : [];
      }
      if (acquisition.horizontal.relativeFromStatus !== 'valid'
        || acquisition.vertical.relativeFromStatus !== 'valid'
        || acquisition.horizontal.relativeFrom === null
        || acquisition.vertical.relativeFrom === null
        || acquisition.wrap.kind === 'none'
        || hostRelative.has(acquisition.horizontal.relativeFrom)
        || hostRelative.has(acquisition.vertical.relativeFrom)) return [];
      return [anchorOccurrenceKey(source, acquisition.occurrenceId)];
    }),
  )]);
  const inkless = !paragraphHasUnavailableDrawing(paragraph) && isInklessParagraph(paragraph);
  return Object.freeze({
    kind: 'paragraph' as const,
    source,
    // WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT: a joining paragraph takes the
    // next paragraph's properties (its own break is lost) and stays with it.
    pageBreakBefore: ownsPageBreak && paragraph.pageBreakBefore === true && !joinsNext,
    keepLines: paragraph.keepLines === true,
    keepNext: paragraph.keepNext === true || joinsNext,
    ...(joinsNext ? { joinsNext: Object.freeze({
      spaceAfterPt: paragraph.spaceAfter ?? 0,
      movesWithNext: paragraph.markVanish === true || paragraph.runs.some((run) => {
        const wrap = (run as Readonly<InternalAnchorRunWire>).__anchorAcquisition?.wrap.kind;
        return wrap !== undefined && wrap !== 'none';
      }),
    }) } : {}),
    widowControl: paragraph.widowControl !== false,
    ...(paragraph.framePr?.vAnchor === 'text' && paragraph.framePr.dropCap === 'none'
      ? { textFrameMember: true as const } : {}),
    ...paragraphFrameFact(paragraph),
    spaceBeforePt: joinsNext ? 0 : paragraph.spaceBefore ?? 0,
    spaceAfterPt: joinsNext ? 0 : paragraph.spaceAfter ?? 0,
    contextualSpacing: paragraph.contextualSpacing === true,
    styleId: paragraph.styleId ?? null,
    inkless,
    ...(inkless && paragraph.bookmarks?.length ? { bookmarks: paragraph.bookmarks } : {}),
    onlyTextualContent: !paragraphHasUnavailableDrawing(paragraph)
      && paragraph.runs.every((run) => run.type === 'text'
        || (run.type === 'break' && run.breakType === 'line')),
    ...(paragraph.runs.some((run) => run.type === 'image')
      && paragraph.runs.every((run) => run.type === 'text' || (run.type === 'image' && run.anchor !== true))
      ? { onlyTextAndPictures: true as const } : {}),
    // WORD_PAGE_BREAK_LINE_OCCUPANCY facts.
    // A picture-bullet marker (§17.9.9/§17.9.20) is not text: unmeasured.
    ...(isMeasuredTextParagraph(paragraph) && paragraph.numbering?.picBulletImagePath === undefined
      ? { measuredText: true as const } : {}),
    // Note shapes the paragraph carries (withNoteShapeHostParagraph), placed
    // after its own content: drawings and anchors, never text.
    ...(carriesAnchorRuns ? { carriedAnchorRuns: true as const } : {}),
    // A paragraph that is only its mark: no content (carried note shapes
    // included), nothing that anchors (bookmarks §17.13.6.2, comment ranges
    // §17.13.4) and nothing a mark paints by itself (numbering, borders,
    // shading).
    ...(paragraph.runs.length === 0
      && !carriesAnchorRuns
      && !paragraphHasUnavailableDrawing(paragraph)
      && (paragraph.bookmarks?.length ?? 0) === 0
      && (paragraph.commentMarks?.length ?? 0) === 0
      && paragraph.numbering == null
      && !paragraph.borders
      && !paragraph.shading
      ? { markOnly: true as const }
      : {}),
    ...(pageOwnedAnchorOccurrenceIds.length === 0 ? {} : { pageOwnedAnchorOccurrenceIds }),
  });
}

function acquiredBodyTable(source: SourceRef, table: TableLayoutSource) {
  const positioning = effectiveTablePositioning(table);
  return Object.freeze({
    kind: 'table' as const,
    source,
    ...(positioning?.vertAnchor === 'page' || positioning?.vertAnchor === 'margin'
      ? { pageOwnedFloatingTable: true }
      : positioning ? { textAnchoredFloatingTable: true } : {}),
    ...(positioning?.horzSpecified && positioning.horzAnchor !== 'text' ? {
      pagePlacedFloatingTable: Object.freeze({
        leftPt: positioning.leftFromText, rightPt: positioning.rightFromText,
        topPt: positioning.topFromText, bottomPt: positioning.bottomFromText,
      }),
    } : {}),
  });
}

/** Each repeated footnote id with the sequence entry holding its last
 * reference. Entries map one-to-one onto body elements except adjacent table
 * groups, which hold several (`bodyLayoutSequenceInput`). */
function repeatedFootnoteLastEntries(
  body: readonly BodyElement[],
  sequence: readonly BodyLayoutSequenceEntryFor<AcquiredBodySectionReference>[],
): readonly Readonly<{ id: string; entryIndex: number }>[] {
  const lastBodyIndex = repeatedFootnoteLastReferenceIndexes(body);
  if (lastBodyIndex.size === 0) return Object.freeze([]);
  const entryByBodyIndex: number[] = [];
  sequence.forEach((entry, entryIndex) => {
    const count = entry.kind === 'adjacent-table-group' ? entry.tables.length : 1;
    for (let index = 0; index < count; index += 1) entryByBodyIndex.push(entryIndex);
  });
  return Object.freeze([...lastBodyIndex].map(([id, bodyIndex]) => Object.freeze({
    id,
    entryIndex: entryByBodyIndex[bodyIndex] ?? sequence.length,
  })));
}

/** §17.3.1.11 frame presence as a parse fact; dropCap other than none
 * (§17.18.20) marks a drop-cap frame. */
function paragraphFrameFact(
  paragraph: Pick<DocParagraph, 'framePr'>,
): Readonly<{ framed?: 'frame' | 'drop-cap' }> {
  if (!paragraph.framePr) return {};
  const dropCap = paragraph.framePr.dropCap;
  return { framed: dropCap === 'drop' || dropCap === 'margin' ? 'drop-cap' : 'frame' };
}

/** A vanished, inkless body paragraph acquires no block: body flow consumes
 * its source (WORD_HIDDEN_PARAGRAPH_UNJOINABLE_PAGE_BREAK owns its break).
 * Model paragraphs keep unavailable drawings in a sidecar, so they are checked
 * here beside layout's isSwallowedHiddenParagraph. */
function isSwallowedHiddenBodyParagraph(paragraph: Readonly<DocParagraph>): boolean {
  return !paragraphHasUnavailableDrawing(paragraph) && isSwallowedHiddenParagraph(paragraph);
}

/**
 * WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT: a paragraph whose mark is vanished
 * (§17.3.2.41) joins the next paragraph. When its only content is floating
 * drawings (§20.4.2.3 anchors) and the next block is a paragraph it can join,
 * it keeps its drawings but owns no line, no spacing and no page of its own:
 * its extent collapses to its top, so its drawings stand at the top of the
 * paragraph it joins and move to the next page with it. It cannot join a
 * table, a framed paragraph (WORD_HIDDEN_PARAGRAPH_UNJOINABLE_PAGE_BREAK), an
 * explicit page or column break, or a paragraph that starts on a new page
 * (§17.3.1.23): there it stays its own paragraph. Swallowed hidden empty
 * paragraphs in between join along. Numbered, framed, bordered and shaded
 * hidden paragraphs keep their own layout.
 */
function hiddenAnchorParagraphJoinsNext(
  paragraph: Readonly<DocParagraph>,
  siblings: readonly BodyElement[],
  index: number,
): boolean {
  void WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT;
  if (paragraph.markVanish !== true || !holdsOnlyFloatingDrawings(paragraph)) return false;
  // The block it joins: swallowed hidden paragraphs in between join it too.
  let nextIndex = index + 1;
  while (nextIndex < siblings.length) {
    const element = siblings[nextIndex]!;
    if (element.type !== 'paragraph' || !isSwallowedHiddenBodyParagraph(element)) break;
    nextIndex += 1;
  }
  const next = siblings[nextIndex];
  return next?.type === 'paragraph' && next.pageBreakBefore !== true
    && paragraphFrameFact(next).framed !== 'frame';
}

/** An undecorated paragraph whose only content is floating drawings (§20.4.2.3 anchors). */
function holdsOnlyFloatingDrawings(paragraph: Readonly<DocParagraph>): boolean {
  if (paragraph.framePr || paragraph.numbering || paragraph.shading
    || Object.values(paragraph.borders ?? {}).some((edge) => edge != null)
    || paragraphHasUnavailableDrawing(paragraph)) return false;
  const anchored = (run: Readonly<DocRun>) => (run as Readonly<InternalAnchorRunWire>).__anchorAcquisition !== undefined;
  const runs = paragraph.runs ?? [];
  return runs.some(anchored)
    && runs.every((run) => anchored(run) || (run as Readonly<{ type: string }>).type === 'anchorHost'
      || (run.type === 'text' && run.text.length === 0));
}

/** WORD_SECTION_MARK_DRAWINGS_JOIN_NEXT: whether the body paragraph at `index`
 * ends a section with nothing but floating drawings before a continuous start. */
function sectionMarkDrawingsJoinNext(
  body: readonly BodyElement[], index: number, lastSectionStart: string | null | undefined,
): boolean {
  const paragraph = body[index]!;
  const before = body[index - 1]?.type;
  if (paragraph.type !== 'paragraph' || body[index + 1]?.type !== 'sectionBreak'
    || (before !== 'paragraph' && before !== 'table')
    || paragraph.pageBreakBefore === true || !holdsOnlyFloatingDrawings(paragraph)) return false;
  // A section break states the start of the section it ends.
  const end = body.find((element, at): element is Extract<BodyElement, { type: 'sectionBreak' }> => (
    at > index + 1 && element.type === 'sectionBreak'));
  return (end ? end.kind : lastSectionStart) === 'continuous';
}

type InternalColumnBreak = Extract<BodyElement, { type: 'columnBreak' }> & {
  __leadingLine?: DocParagraph;
};
const leadingColumnBreakLines = new WeakMap<InternalColumnBreak, DocParagraph>();

export function leadingColumnBreakLine(element: InternalColumnBreak): DocParagraph | undefined {
  return leadingColumnBreakLines.get(element) ?? element.__leadingLine;
}

/** Parser-private wire of word-page-break-line-occupancy: the line a page
 * break shares with its own paragraph mark (on the page break, or on the
 * section start that stands for it). Normalization moves it into a side table
 * so the public BodyElement carries no private field. */
type InternalBreakLineCarrier = Extract<BodyElement, { type: 'pageBreak' | 'sectionBreak' }> & {
  __breakLine?: DocParagraph;
  /** The next element is a split mark that layout drops where it places the line. */
  __breakLineSplitMark?: boolean;
};
type PageBreakLineFacts = Readonly<{ line: DocParagraph; splitMark: boolean }>;
const pageBreakLines = new WeakMap<BodyElement, PageBreakLineFacts>();

function pageBreakLine(element: InternalBreakLineCarrier): PageBreakLineFacts | undefined {
  return pageBreakLines.get(element)
    ?? (element.__breakLine
      ? { line: element.__breakLine, splitMark: element.__breakLineSplitMark === true }
      : undefined);
}

/** Layout input of a break line: the line to measure, and whether the
 * paragraph's pageBreakBefore (§17.3.1.23) starts a page before it. Layout
 * applies both together or neither, so a context that keeps the earlier path
 * also keeps the earlier single transition. */
function breakLineEntryFields(facts: PageBreakLineFacts | undefined, source: SourceRef) {
  if (!facts) return {};
  const { __breakLineSpaces, ...line } = facts.line as DocParagraph & { __breakLineSpaces?: true };
  const startsPage = line.pageBreakBefore;
  line.pageBreakBefore = false;
  return {
    ...(__breakLineSpaces ? { breakLineSpaces: true as const } : {}),
    breakLine: {
      ...paragraphAcquisitionInput(line, source),
      type: 'paragraph' as const,
    },
    ...(startsPage === true ? { breakLineStartsPage: true as const } : {}),
    ...(facts.splitMark ? { breakLineSplitMark: true as const } : {}),
    breakLineFamilies: breakLineFamilies(line),
  };
}

/** The authored families the break line is measured with: the empty
 * paragraph's own families and its mark's font slots (a slot left to the
 * theme names none: the theme faces are always demanded). Break lines take
 * no part in font demand, so layout places a line only where every one of
 * these is a family visible text already demands (body-paginator.ts). */
function breakLineFamilies(line: DocParagraph): readonly string[] {
  const fonts = paragraphMarkShapeInput(line)?.fonts;
  const names = [
    line.defaultFontFamily, line.defaultFontFamilyEastAsia,
    fonts?.ascii, fonts?.highAnsi, fonts?.eastAsia, fonts?.complexScript,
  ].map((name) => name?.trim()).filter((name): name is string => !!name);
  return Object.freeze([...new Set(names)]);
}

/** Detach the private break line of `element`, returning the element
 * without it (the same object when owned) and the line. The caller attaches
 * the line to the final element object it returns, so a later copy (a section
 * marker whose headers change) does not lose it. */
function detachPageBreakLine<T extends InternalBreakLineCarrier>(
  element: T,
  consumeOwned: boolean,
  fixed: boolean,
  neighbourhood?: AutomaticSpacingNeighbourhood,
): [T, PageBreakLineFacts | undefined] {
  const raw = element.__breakLine;
  const line = raw?.beforeAutospacing
    ? { ...raw, ...resolveAutomaticParagraphMarginsPt(raw, fixed, neighbourhood) }
    : raw;
  if (!line && element.__breakLineSplitMark === undefined) return [element, undefined];
  const facts = line ? { line, splitMark: element.__breakLineSplitMark === true } : undefined;
  if (consumeOwned) {
    delete element.__breakLine;
    delete element.__breakLineSplitMark;
    return [element, facts];
  }
  const { __breakLine: _privateLine, __breakLineSplitMark: _privateSplitMark, ...rest } = element;
  return [rest as T, facts];
}

function attachPageBreakLine<T extends BodyElement>(element: T, facts: PageBreakLineFacts | undefined): T {
  if (facts) pageBreakLines.set(element, facts);
  return element;
}

function bodyLayoutSequenceInput(
  body: readonly BodyElement[],
  sectionAtMarker: (bodyIndex: number) => AcquiredBodySectionReference,
): readonly BodyLayoutSequenceEntryFor<AcquiredBodySectionReference>[] {
  let bodyIndex = 0;
  let frameGroups: ReturnType<typeof collectBodyFrameGroups<DocParagraph>> | undefined;
  return Object.freeze(Array.from(normalizeAdjacentTables(adjacentTableSequenceEntries(body)), (entry) => {
    if (entry.kind === 'adjacent-table-group') {
      const firstIndex = bodyIndex;
      bodyIndex += entry.tables.length;
      return Object.freeze({
        kind: 'adjacent-table-group' as const,
        logicalSequenceId: entry.logicalSequenceId,
        source: bodySourceAt(firstIndex),
        tables: Object.freeze(entry.tables.map((table, tableIndex) => Object.freeze({
          ...acquiredBodyTable(bodySourceAt(firstIndex + tableIndex), table),
          rowCount: table.rows.length,
        }))),
      });
    }
    const element = entry.element;
    const entryBodyIndex = bodyIndex;
    const source = bodySourceAt(entryBodyIndex);
    bodyIndex += 1;
    if (element.type === 'paragraph') {
      if (!isSwallowedHiddenBodyParagraph(element)) {
        // Only the first laid-out member can start a shared frame on a new
        // page; a later member's break splits a text-anchored frame and owns
        // its own group (WORD_FRAME_MEMBER_PAGE_BREAK_SPLITS_FRAME).
        const group = element.framePr && element.pageBreakBefore
          ? (frameGroups ??= collectBodyFrameGroups<DocParagraph>(
              body, (paragraph) => !isSwallowedHiddenBodyParagraph(paragraph), true,
            )).get(element)
          : undefined;
        return Object.freeze({
          kind: 'body-block' as const,
          block: acquiredBodyParagraph(element, source, !group || element === group.owner),
        });
      }
      // Facts only: whether the hidden paragraph's pageBreakBefore
      // (§17.3.1.23) still applies is decided by
      // wordHiddenParagraphPageBreakEntries in projectBodyLayoutInput.
      return Object.freeze({
        kind: 'consume-source' as const,
        source,
        reason: 'hidden-paragraph' as const,
        ...(element.pageBreakBefore === true ? { pageBreakBefore: true as const } : {}),
        ...paragraphFrameFact(element),
      });
    }
    if (element.type === 'table') {
      return Object.freeze({
        kind: 'body-block' as const,
        block: acquiredBodyTable(source, element),
      });
    }
    if (element.type === 'pageBreak'
      && (element as { readonly __pageBreakBefore?: boolean }).__pageBreakBefore === true) {
      // §17.3.1.23 of a paragraph whose first content is a column break: the
      // paragraph property, satisfied by an empty page start.
      return Object.freeze({ kind: 'authored-break' as const, source, break: 'pageBreakBefore' as const });
    }
    if (element.type === 'pageBreak' || element.type === 'columnBreak') {
      const line = element.type === 'columnBreak' ? leadingColumnBreakLine(element) : undefined;
      const breakLine = element.type === 'pageBreak' ? pageBreakLine(element) : undefined;
      return Object.freeze({
        kind: 'authored-break' as const,
        source,
        break: element.type === 'pageBreak' ? 'page' as const : 'column' as const,
        ...(line
          ? { leadingLine: { ...paragraphAcquisitionInput(line, source), type: 'paragraph' as const } }
          : {}),
        ...breakLineEntryFields(breakLine, source),
        ...(element.type === 'pageBreak' && element.origin !== undefined
          ? { origin: element.origin }
          : {}),
        ...(element.type === 'pageBreak' && element.parity !== undefined
          ? { parity: element.parity }
          : {}),
        ...(element.type === 'pageBreak' && element.sameParagraphAsPrevious === true
          ? { sameSourceParagraphAsPrevious: true }
          : {}),
      });
    }
    if (element.type === 'sectionBreak') {
      const breakLine = pageBreakLine(element);
      return Object.freeze({
        kind: 'begin-section' as const,
        source,
        section: sectionAtMarker(entryBodyIndex),
        ...((element as InternalSectionBreak).__sectionPlacement?.endingMarkAlone
          ? { endingMarkAlone: true as const } : {}),
        ...breakLineEntryFields(breakLine, source),
      });
    }
    throw new Error(`Unsupported body layout source at ${entryBodyIndex}`);
  }));
}

/** Resolve the shared whole-table preference without acquiring cell contents. */
export function effectiveTablePreferredWidthPt(
  table: TableLayoutSource,
  availableWidthPt: number,
): number | null {
  return projectEffectiveTablePreferredWidthPt(tableSourceAcquisitionInput(table), availableWidthPt);
}

/** Project normalized parser/model facts into the pure §17.18.87 solver contract. */
export function tableColumnLayoutInput(
  table: TableLayoutSource,
  availableWidthPt: number,
  intrinsicWidths: Parameters<BodyAcquisitionInputProjections['tableColumnLayoutInput']>[2],
  maximumWidthPt: number | null = availableWidthPt,
): import('./layout/types.js').TableColumnLayoutInput {
  const source = tableSourceAcquisitionInput(table);
  return projectTableColumnLayoutInput(
    source,
    availableWidthPt,
    (rowIndex, cellIndex, preferredWidth) => intrinsicWidths(table.rows[rowIndex]!.cells[cellIndex]!, preferredWidth),
    maximumWidthPt,
  );
}

function setBodySectionPlacementInputs(
  body: readonly BodyElement[],
  finalSection: DocxDocumentModel['section'] | undefined,
  inputs: DocumentSectionPlacementInputs,
): void {
  if (!finalSection || typeof finalSection !== 'object') return;
  let byFinalSection = sectionPlacementInputsByBody.get(body);
  if (!byFinalSection) {
    byFinalSection = new WeakMap<object, DocumentSectionPlacementInputs>();
    sectionPlacementInputsByBody.set(body, byFinalSection);
  }
  byFinalSection.set(finalSection, inputs);
}

/** ECMA-376 §17.18.65 ST_PageOrientation; an authored pgSz defaults to portrait. */
function sheetOrientation(value: string | null | undefined): PageSheetOrientation | null {
  if (value == null) return null;
  return value === 'landscape' ? 'landscape' : 'portrait';
}

function projectSectionPlacementInputs(doc: InternalDocxDocumentModel): DocumentSectionPlacementInputs {
  const endingSections = new Map<number, SectionPlacementInput>();
  let ordinal = 0;
  doc.body.forEach((element, bodyIndex) => {
    if (element.type !== 'sectionBreak') return;
    const wire = (element as InternalSectionBreak).__sectionPlacement;
    endingSections.set(bodyIndex, snapshotPlainData({
      sectionId: wire?.sectionId ?? `section:${ordinal}`,
      sectionBidi: wire?.sectionBidi === true,
      vAlign: wire?.vAlign ?? null,
      lineNumbering: wire?.lineNumbering ?? null,
      docGridType: wire?.docGridType ?? null,
      docGridLinePitch: wire?.docGridLinePitch ?? null,
      docGridCharSpace: wire?.docGridCharSpace ?? null,
      gutterPt: wire?.gutterPt ?? null,
      rtlGutter: wire?.rtlGutter ?? null,
      pageBordersAuthored: wire?.pageBordersAuthored ?? false,
      pageBorders: wire?.pageBorders ?? null,
      pageGeometry: wire?.pageGeometry ?? element.geom ?? {},
      pageOrient: sheetOrientation(wire?.pageOrient),
      ...sectionFlowFacts(wire, element.textDirection),
    }, 'DOCX ending-section placement input'));
    ordinal += 1;
  });
  const finalWire = (doc.section as InternalSectionProps | undefined)?.__sectionPlacement;
  return Object.freeze({
    endingSections,
    finalSection: snapshotPlainData({
      sectionId: finalWire?.sectionId ?? `section:${ordinal}`,
      sectionBidi: finalWire?.sectionBidi === true,
      // Resource-only entry points (for example image preloading) historically
      // accept a partial document projection with no section. Section placement
      // is irrelevant there, so preserve that compatibility with neutral facts.
      vAlign: finalWire?.vAlign ?? doc.section?.vAlign ?? null,
      lineNumbering: finalWire?.lineNumbering ?? doc.section?.lineNumbering ?? null,
      docGridType: finalWire?.docGridType ?? doc.section?.docGridType ?? null,
      docGridLinePitch: finalWire?.docGridLinePitch ?? doc.section?.docGridLinePitch ?? null,
      docGridCharSpace: finalWire?.docGridCharSpace ?? doc.section?.docGridCharSpace ?? null,
      gutterPt: finalWire?.gutterPt ?? null,
      rtlGutter: finalWire?.rtlGutter ?? null,
      pageBordersAuthored: finalWire?.pageBordersAuthored ?? doc.section?.pageBorders != null,
      pageBorders: finalWire?.pageBorders ?? doc.section?.pageBorders ?? null,
      pageGeometry: finalWire?.pageGeometry
        ?? (doc.section ? sectionPageBox(doc.section) : {}),
      pageOrient: sheetOrientation(finalWire?.pageOrient),
      ...sectionFlowFacts(finalWire, doc.section?.textDirection),
    }, 'DOCX final-section placement input'),
  });
}

/** Resolve the section which owns body content beginning at `startIndex`.
 * Non-final section facts come from the next terminating SectionBreak; the
 * body-level sectPr owns the final section. */
export function sectionPlacementInputFrom(
  doc: InternalDocxDocumentModel,
  startIndex: number,
): SectionPlacementInput {
  let inputs = sectionPlacementInputsByDocument.get(doc);
  if (!inputs) {
    inputs = projectSectionPlacementInputs(doc);
    sectionPlacementInputsByDocument.set(doc, inputs);
  }
  for (let index = startIndex; index < doc.body.length; index += 1) {
    if (doc.body[index]?.type !== 'sectionBreak') continue;
    return inputs.endingSections.get(index) ?? inputs.finalSection;
  }
  return inputs.finalSection;
}

/** Body-array keyed twin used by the paginator, whose stable public signature
 * receives body + final SectionProps rather than the document wrapper. */
export function sectionPlacementInputFromBody(
  body: readonly BodyElement[],
  finalSection: DocxDocumentModel['section'],
  startIndex: number,
): SectionPlacementInput {
  let inputs = sectionPlacementInputsByBody.get(body)?.get(finalSection);
  if (!inputs) {
    const synthetic = { body, section: finalSection } as InternalDocxDocumentModel;
    inputs = projectSectionPlacementInputs(synthetic);
    setBodySectionPlacementInputs(body, finalSection, inputs);
  }
  for (let index = startIndex; index < body.length; index += 1) {
    if (body[index]?.type !== 'sectionBreak') continue;
    return inputs.endingSections.get(index) ?? inputs.finalSection;
  }
  return inputs.finalSection;
}

const EMPTY_SECTION_HEADERS_FOOTERS: HeadersFooters = Object.freeze({
  default: null,
  first: null,
  even: null,
});

/**
 * Acquire every §17.6.18 paragraph-owned occurrence and the final §17.6.17
 * occurrence before layout. Equal-looking sections remain distinct entries;
 * layout receives no document-model scanning capability or parser-private wire.
 */
export function bodySectionIndexInput(doc: DocxDocumentModel): BodySectionIndexInput {
  type PendingOccurrence = Omit<BodySectionOccurrence, 'geometry' | 'gutterPt' | 'sheetOrientation'> & {
    readonly authoredGeometry: Readonly<Partial<import('./types.js').SectionGeom>>;
    readonly authoredGutterPt: number | null;
    readonly authoredSheetOrientation: PageSheetOrientation | null;
  };
  const pending: PendingOccurrence[] = [];
  const placements = projectSectionPlacementInputs(doc as InternalDocxDocumentModel);
  let startBodyIndex = 0;

  doc.body.forEach((element, bodyIndex) => {
    if (element.type !== 'sectionBreak') return;
    const placement = placements.endingSections.get(bodyIndex) ?? placements.finalSection;
    const ordinal = pending.length;
    pending.push({
      sectionOccurrenceId: placement.sectionId,
      ordinal,
      startBodyIndex,
      endBodyIndex: bodyIndex,
      markerBodyIndex: bodyIndex,
      final: false,
      startType: element.kind ?? 'nextPage',
      columns: element.columns ?? null,
      authoredGeometry: normalizeSectionGeometryWire(placement.pageGeometry),
      textDirection: element.textDirection ?? null,
      ...(placement.sectionFlow ? { sectionFlow: placement.sectionFlow } : {}),
      pageNumType: element.pageNumType ?? null,
      headers: element.headers ?? EMPTY_SECTION_HEADERS_FOOTERS,
      footers: element.footers ?? EMPTY_SECTION_HEADERS_FOOTERS,
      titlePage: element.titlePage ?? false,
      sectionBidi: placement.sectionBidi,
      vAlign: placement.vAlign,
      lineNumbering: placement.lineNumbering,
      docGridType: placement.docGridType,
      docGridLinePitch: placement.docGridLinePitch,
      docGridCharSpace: placement.docGridCharSpace,
      authoredGutterPt: placement.gutterPt,
      authoredSheetOrientation: placement.pageOrient,
      rtlGutter: placement.rtlGutter === true,
      pageBordersAuthored: placement.pageBordersAuthored,
      pageBorders: placement.pageBorders,
      placement: sectionPlacementFacts(placement),
    });
    startBodyIndex = bodyIndex + 1;
  });

  const placement = placements.finalSection;
  pending.push({
    sectionOccurrenceId: placement.sectionId,
    ordinal: pending.length,
    startBodyIndex,
    endBodyIndex: doc.body.length - 1,
    markerBodyIndex: null,
    final: true,
    startType: doc.section.sectionStart ?? 'nextPage',
    columns: doc.section.columns ?? null,
    authoredGeometry: placement.pageGeometry == null
      ? sectionPageBox(doc.section)
      : normalizeSectionGeometryWire(placement.pageGeometry),
    textDirection: doc.section.textDirection ?? null,
    ...(placement.sectionFlow ? { sectionFlow: placement.sectionFlow } : {}),
    pageNumType: doc.section.pageNumType ?? null,
    headers: doc.headers ?? EMPTY_SECTION_HEADERS_FOOTERS,
    footers: doc.footers ?? EMPTY_SECTION_HEADERS_FOOTERS,
    titlePage: doc.section.titlePage,
    sectionBidi: placement.sectionBidi,
    vAlign: placement.vAlign,
    lineNumbering: placement.lineNumbering,
    docGridType: placement.docGridType,
    docGridLinePitch: placement.docGridLinePitch,
    docGridCharSpace: placement.docGridCharSpace,
    authoredGutterPt: placement.gutterPt,
    authoredSheetOrientation: placement.pageOrient,
    rtlGutter: placement.rtlGutter === true,
    pageBordersAuthored: placement.pageBordersAuthored,
    pageBorders: placement.pageBorders,
    placement: sectionPlacementFacts(placement),
  });

  const occurrences = new Array<BodySectionOccurrence>(pending.length);
  const documentGeometry = sectionPageBox(doc.section);
  let followingGeometry: import('./types.js').SectionGeom | null = null;
  let followingGutterPt: number | null = null;
  // The orientation belongs to pgSz, so it falls back exactly as the page box.
  const documentSheetOrientation = placements.finalSection.pageOrient ?? 'portrait';
  let followingSheetOrientation: PageSheetOrientation | null = null;
  for (let index = pending.length - 1; index >= 0; index -= 1) {
    const occurrence = pending[index]!;
    // pgSz/pgMar are optional children and ECMA-376 does not define a Letter /
    // one-inch default for an omitted page box. Preserve the renderer's
    // established document-level fallback for non-continuous sections. Per
    // §17.18.77, a continuous section instead inherits omitted page-level facts
    // from the following section. Authored fields remain occurrence-local.
    const fallback: import('./types.js').SectionGeom =
      occurrence.startType === 'continuous' && followingGeometry !== null
        ? followingGeometry
        : documentGeometry;
    const authored = occurrence.authoredGeometry;
    const geometry: import('./types.js').SectionGeom = {
      pageWidth: authored.pageWidth ?? fallback.pageWidth,
      pageHeight: authored.pageHeight ?? fallback.pageHeight,
      marginTop: authored.marginTop ?? fallback.marginTop,
      marginRight: authored.marginRight ?? fallback.marginRight,
      marginBottom: authored.marginBottom ?? fallback.marginBottom,
      marginLeft: authored.marginLeft ?? fallback.marginLeft,
      headerDistance: authored.headerDistance ?? fallback.headerDistance,
      footerDistance: authored.footerDistance ?? fallback.footerDistance,
    };
    const gutterPt: number = occurrence.authoredGutterPt
      ?? (occurrence.startType === 'continuous' ? followingGutterPt : null)
      ?? 0;
    const sheetOrientation: PageSheetOrientation = occurrence.authoredSheetOrientation
      ?? (occurrence.startType === 'continuous' ? followingSheetOrientation : null)
      ?? documentSheetOrientation;
    const {
      authoredGeometry: _authoredGeometry,
      authoredGutterPt: _authoredGutterPt,
      authoredSheetOrientation: _authoredSheetOrientation,
      ...facts
    } = occurrence;
    occurrences[index] = { ...facts, geometry, gutterPt, sheetOrientation };
    followingGeometry = geometry;
    followingGutterPt = gutterPt;
    followingSheetOrientation = sheetOrientation;
  }

  // Section placement is also consumed independently by public-model callers.
  // Keep this immutable boundary; body acquisition reuses it by reference.
  return snapshotPlainData({
    bodyLength: doc.body.length,
    occurrences,
  }, 'DOCX body section index input') as BodySectionIndexInput;
}

/** Acquire parser facts into a transient value. The following layout projection
 * validates and snapshots its retained fields once, after section resolution. */
export function bodyLayoutAcquisitionInput(doc: DocxDocumentModel): BodyLayoutAcquisitionInput {
  const sectionIndex = bodySectionIndexInput(doc);
  const incomingByMarker = new Map<number, BodySectionOccurrence>();
  for (const occurrence of sectionIndex.occurrences) {
    if (occurrence.startBodyIndex === 0) continue;
    incomingByMarker.set(occurrence.startBodyIndex - 1, occurrence);
  }
  const authoredSequence = bodyLayoutSequenceInput(doc.body, (markerBodyIndex) => {
    const occurrence = incomingByMarker.get(markerBodyIndex);
    if (!occurrence) throw new Error(`Missing incoming body section at ${markerBodyIndex}`);
    return Object.freeze({
      sectionOccurrenceId: occurrence.sectionOccurrenceId,
      startType: occurrence.startType,
    });
  });
  const compat = buildDocxCompatProfile(doc.settings as DocxCompatSettingsInput | undefined);
  const foldsMark = !compat.sectionEndKeepsEmptyParagraph && paragraphGapFoldOf(compat) === 'maximum';
  const sequence = authoredSequence.map((entry, index) => {
    if (authoredSequence[index - 1]?.kind !== 'begin-section'
      || entry.kind !== 'body-block' || entry.block.kind !== 'paragraph') return entry;
    const foldPt = foldsMark ? wordSectionMarkSpaceAfterFoldPt(authoredSequence, index - 2) : 0;
    const paragraph = doc.body[entry.block.source.path[0]!]!;
    if (foldPt === 0) {
      sectionMarkFoldsPt.delete(paragraph);
      return entry;
    }
    sectionMarkFoldsPt.set(paragraph, foldPt);
    return Object.freeze({
      ...entry, block: Object.freeze({ ...entry.block, spaceBeforePt: entry.block.spaceBeforePt - foldPt }),
    });
  });
  // Producer page objects: each page's story and its wrapping drawings
  // (page-owned on both axes, as `acquiredBodyParagraph` selects them).
  const pageObjects = documentPageObjects(doc).map((object, ordinal) => {
    const source = pageObjectStorySource(ordinal);
    const wrapAnchors = object.body.flatMap((element, index) => {
      if (element.type !== 'paragraph') return [];
      const paragraphSource: SourceRef = Object.freeze({ ...source, path: Object.freeze([index]) as unknown as number[] });
      return (acquiredBodyParagraph(element, paragraphSource).pageOwnedAnchorOccurrenceIds ?? [])
        .map((occurrenceId) => Object.freeze({ occurrenceId, paragraphSource }));
    });
    return Object.freeze({ pageIndex: object.page - 1, source, wrapAnchors: Object.freeze(wrapAnchors) });
  });
  return {
    ...(pageObjects.length > 0 ? { pageObjects: Object.freeze(pageObjects) } : {}),
    sectionIndex,
    // Producer settings (__footnoteColumnBands) ride on the same settings object.
    compat,
    evenAndOddHeaders: doc.section.evenAndOddHeaders,
    endnoteIds: (doc.endnotes ?? []).map((note) => note.id),
    repeatedFootnoteLastEntries: repeatedFootnoteLastEntries(doc.body, sequence),
    noteLayoutSettings: documentNoteLayoutSettingsInput(doc),
    pageLayoutSettings: documentPageLayoutSettingsInput(doc),
    pageBackground: pageBackgroundAcquisitionInput(
      (doc as InternalDocxDocumentModel).__pageBackground,
    ),
    parserDiagnostics: mapParseDiagnostics(
      (doc as InternalDocxDocumentModel).diagnostics,
      doc.body.length,
    ),
    sequence,
  };
}

/** Resolved transitional VML facts emitted by the parser in addition to the
 * stable public `TextPath` surface. CT_Path owns `textPathOk`; CT_TextPath owns
 * the remaining switches. They stay private because they are acquisition
 * policy, not consumer-facing document content. */
export interface InternalVmlTextPath extends TextPath {
  textPathOk?: boolean;
  on?: boolean;
  fitShape?: boolean;
  fitPath?: boolean;
  trim?: boolean;
  xScale?: boolean;
  fontSizePt?: number;
}

export interface InternalUnsupportedTextBoxBlock {
  readonly type: 'unsupportedTextBoxBlock';
  readonly qName: string;
  readonly sourcePath: readonly number[];
}

export type InternalTextBoxBlock =
  | Extract<BodyElement, { type: 'paragraph' | 'table' }>
  | InternalUnsupportedTextBoxBlock;

export interface InternalShapeRun extends ShapeRun, VmlShapeAcquisitionFacts, ShapeTextBodyAcquisitionFacts {
  textPath?: InternalVmlTextPath | null;
  textBoxContent?: InternalTextBoxBlock[];
}

export interface NormalizedDocumentInput {
  readonly document: InternalDocxDocumentModel;
  readonly mathOccurrences: readonly MathOccurrence[];
  readonly fontFamilyCharsets: Readonly<Record<string, string>>;
  readonly bodyLayoutInput: BodyLayoutInput;
  readonly bodyModelGateway: Readonly<{
    acquisitionInputs: BodyAcquisitionInputProjections;
    bodySectionIndex: BodySectionIndexInput;
    effectiveTablePositioning: typeof effectiveTablePositioning;
    publicAnchorBridge: typeof publicAnchorBridge;
  }>;
}

/** Snapshot VML WordArt semantics at the parser/model boundary. The retained
 * acquisition layer consumes this clone-safe value and never needs to inspect
 * parser-only extensions on the public ShapeRun object. */
export function vmlTextPathAcquisitionInput(
  shape: Readonly<ShapeRun>,
): Readonly<VmlTextPathAcquisitionInput> | undefined {
  const textPath = (shape as Readonly<InternalShapeRun>).textPath;
  if (!textPath) return undefined;
  return snapshotPlainData({
    string: textPath.string,
    ...(textPath.fontFamily !== undefined ? { fontFamily: textPath.fontFamily } : {}),
    bold: textPath.bold ?? false,
    italic: textPath.italic ?? false,
    ...(textPath.textPathOk !== undefined ? { textPathOk: textPath.textPathOk } : {}),
    ...(textPath.on !== undefined ? { on: textPath.on } : {}),
    ...(textPath.fitShape !== undefined ? { fitShape: textPath.fitShape } : {}),
    ...(textPath.fitPath !== undefined ? { fitPath: textPath.fitPath } : {}),
    ...(textPath.trim !== undefined ? { trim: textPath.trim } : {}),
    ...(textPath.xScale !== undefined ? { xScale: textPath.xScale } : {}),
    ...(textPath.fontSizePt !== undefined ? { fontSizePt: textPath.fontSizePt } : {}),
  }, 'DOCX VML text path acquisition input');
}

/** Snapshot the parser's complete CT_TxbxContent block sequence without
 * widening the stable public ShapeRun contract. Layout migration consumes this
 * plain-data boundary; unsupported schema-permitted children stay ordered and
 * diagnostic instead of disappearing. */
export function textBoxContentAcquisitionInput(
  shape: Readonly<ShapeRun>,
): readonly InternalTextBoxBlock[] | undefined {
  const content = (shape as Readonly<InternalShapeRun>).textBoxContent;
  if (content === undefined) return undefined;
  return snapshotPlainData(
    content,
    'DOCX text box content acquisition input',
  ) as readonly InternalTextBoxBlock[];
}

/** Project parser-only anchor facts without widening the public run contract.
 * Parser-produced malformed input remains distinguishable from a hand-built
 * public run because required-but-missing values are explicit nulls. */
export function anchorAcquisitionInput(
  run: Readonly<object>,
): Readonly<AnchorAcquisitionInput> | undefined {
  const wire = (run as Readonly<InternalAnchorRunWire>).__anchorAcquisition;
  if (wire === undefined) return undefined;
  return snapshotPlainData(wire, 'DOCX anchor acquisition input');
}

/** Snapshot the parser's effective numbering-level rPr into the plain retained
 * layout contract. This is the parser-model/layout boundary: layout code never
 * dereferences the private parser extension itself. */
export function numberingMarkerShapeInput(
  num: NumberingInfo,
  fallbackFontSizePt: number,
): NumberingMarkerShapeInput {
  const facts = internalNumberingInfo(num).fontFacts;
  const complexScript = facts?.rtl === true || facts?.cs === true;
  const fontSizePt = complexScript
    ? (facts?.fontSizeCs ?? facts?.fontSize ?? fallbackFontSizePt)
    : (facts?.fontSize ?? fallbackFontSizePt);
  const ascii = facts?.fontFamily ?? num.fontFamily ?? null;
  const fallbackFonts: TextFontSlots = {
    ascii,
    highAnsi: facts?.fontFamilyHighAnsi ?? ascii,
    eastAsia: facts?.fontFamilyEastAsia ?? num.fontFamilyEastAsia ?? ascii,
    complexScript: facts?.fontFamilyCs ?? ascii,
  };
  const slots = facts?.fontSlots;
  const input: { -readonly [K in keyof NumberingMarkerShapeInput]: NumberingMarkerShapeInput[K] } = {
    fontSizePt,
    fonts: Object.freeze({ ...(slots?.direct ?? fallbackFonts) }),
    themeFonts: slots?.theme ? Object.freeze({ ...slots.theme }) : undefined,
    themeFontPresence: slots?.themePresent
      ? Object.freeze({ ...slots.themePresent })
      : undefined,
    weight: (complexScript ? (facts?.boldCs ?? false) : (facts?.bold ?? false)) ? 700 : 400,
    style: (complexScript ? (facts?.italicCs ?? false) : (facts?.italic ?? false))
      ? 'italic'
      : 'normal',
    complexScript,
    fontHint: facts?.fontHint,
    eastAsiaLanguage: facts?.langEastAsia,
    // Marker-specific zero-threshold observations are absent. Preserve its
    // previous size comparison; the content-run zero-disables extension is
    // not evidence for generated numbering glyphs.
    kerning: wordKerningApplies(fontSizePt, facts?.kerning, 'size-comparison'),
    // §17.9.6 + §17.3.2.41: the label is hidden, its suffix is not.
    ...(facts?.vanish === true ? { hidden: true as const } : {}),
    ...(facts?.insertedBy === undefined ? {} : { insertedBy: facts.insertedBy }),
    ...(facts?.position ? { positionPt: facts.position } : {}),
  };
  // (Inline field reads: properties naming no language beyond w:eastAsia call nothing.)
  if (facts && (facts.lang !== undefined || facts.langBidi !== undefined
    || facts.langEastAsiaAutomatic === true || facts.langScriptClass !== undefined)) {
    addMarkLanguageFields(input, facts);
  }
  return Object.freeze(input);
}

/** Project effective numbering-level run properties before a shape crosses the
 * parser/layout boundary. Public hand-built ShapeRun values use the normalizer's
 * compatibility fallback; parser-created shapes retain the full resolved slot
 * and theme facts without exposing their private wire object to layout. */
export function textBoxAcquisitionInput(
  shape: Readonly<ShapeRun>,
  source: SourceRef,
): TextBoxAcquisitionInput {
  const content = (shape as InternalShapeRun).textBoxContent;
  return content === undefined
      ? snapshotPlainData({
        kind: 'compatibility',
        source,
        paragraphs: normalizeTextBoxInput(shape, source, numberingMarkerShapeInput),
      }, 'DOCX public text box acquisition input')
    : snapshotPlainData({
        kind: 'complete',
        source,
        blockCount: content.length,
      }, 'DOCX complete text box acquisition input');
}

/** Snapshot private paragraph-mark rPr facts at the parser boundary. Retained
 * line layout receives only this plain immutable service input. */
export function paragraphMarkShapeInput(
  paragraph: ParagraphLayoutSource,
): NumberingMarkerShapeInput | undefined {
  const facts = internalParagraph(paragraph).paragraphMarkFontFacts;
  if (!facts) return undefined;
  const input = nonContentRunShapeInput(facts, paragraph);
  return facts.position ? Object.freeze({ ...input, positionPt: facts.position }) : input;
}

/** Part 4 §19.1.2 `o:hr` of an inline VML shape (parser-private
 * `__vmlHorizontalRule`): layout sizes the rule from its line width. */
function horizontalRuleInput(raw: unknown): { horizontalRule?: VmlHorizontalRuleInput } {
  if (typeof raw !== 'object' || raw === null) return {};
  const { widthFraction, align, noShade } = raw as Readonly<{ widthFraction?: unknown; align?: unknown; noShade?: unknown }>;
  const fraction = typeof widthFraction === 'number' && Number.isFinite(widthFraction)
    && widthFraction > 0 && widthFraction <= 1 ? widthFraction : null;
  return { horizontalRule: Object.freeze({
    widthFraction: fraction,
    noShade: noShade === true,
    align: align === 'center' || align === 'right' ? align : 'left',
  }) };
}

/** Project the effective outer drawing-run font once; text-box text is a
 * separate story and must not replace its object's automatic-leading face. */
/** ECMA-376 §17.3.2.24: the raise/lower (pt) of the run hosting an inline
 * object; the object moves with its run like text. */
export function inlineObjectPositionPt(run: Readonly<{ type: string }>): number | undefined {
  if (run.type !== 'image' && run.type !== 'shape' && run.type !== 'chart') return undefined;
  return inlineObjectPositions.get(run);
}

export function inlineObjectShapeInput(run: Readonly<{ type: string }>): NumberingMarkerShapeInput | undefined {
  if (run.type !== 'image' && run.type !== 'shape') return undefined;
  const facts = (run as { readonly __inlineObjectFontFacts?: InternalRunFontFacts }).__inlineObjectFontFacts;
  return facts ? nonContentRunShapeInput(facts) : undefined;
}

function nonContentRunShapeInput(
  facts: InternalRunFontFacts,
  paragraph?: ParagraphLayoutSource,
): NumberingMarkerShapeInput {
  const complexScript = facts.rtl === true || facts.cs === true;
  const fallbackFontSizePt = paragraph?.runs.find(
    (run): run is Extract<DocRun, { type: 'text' | 'field' }> => run.type === 'text' || run.type === 'field',
  )?.fontSize ?? paragraph?.defaultFontSize ?? 10;
  const fontSizePt = complexScript
    ? (facts.fontSizeCs ?? facts.fontSize ?? fallbackFontSizePt)
    : (facts.fontSize ?? fallbackFontSizePt);
  const ascii = facts.fontFamily ?? paragraph?.defaultFontFamily ?? null;
  const fallbackFonts: TextFontSlots = {
    ascii,
    highAnsi: facts.fontFamilyHighAnsi ?? ascii,
    eastAsia: facts.fontFamilyEastAsia ?? paragraph?.defaultFontFamilyEastAsia ?? ascii,
    complexScript: facts.fontFamilyCs ?? ascii,
  };
  const input: { -readonly [K in keyof NumberingMarkerShapeInput]: NumberingMarkerShapeInput[K] } = {
    fontSizePt,
    fonts: Object.freeze({ ...(facts.fontSlots?.direct ?? fallbackFonts) }),
    themeFonts: facts.fontSlots?.theme ? Object.freeze({ ...facts.fontSlots.theme }) : undefined,
    themeFontPresence: facts.fontSlots?.themePresent
      ? Object.freeze({ ...facts.fontSlots.themePresent }) : undefined,
    weight: (complexScript ? (facts.boldCs ?? false) : (facts.bold ?? false)) ? 700 : 400,
    style: (complexScript ? (facts.italicCs ?? false) : (facts.italic ?? false)) ? 'italic' : 'normal',
    complexScript,
    fontHint: facts.fontHint,
    eastAsiaLanguage: facts.langEastAsia,
    // Paragraph marks likewise have no measured zero-threshold evidence.
    kerning: wordKerningApplies(fontSizePt, facts.kerning, 'size-comparison'),
  };
  if (facts.lang !== undefined || facts.langBidi !== undefined
    || facts.langEastAsiaAutomatic === true || facts.langScriptClass !== undefined) {
    addMarkLanguageFields(input, facts);
  }
  return Object.freeze(input);
}

/** Immutable all-run snapshot for the retained paragraph acquisition kernel. */
export function paragraphAcquisitionInput(
  paragraph: ParagraphLayoutSource,
  source: SourceRef,
): ParagraphAcquisitionInput {
  const parserParagraph = paragraph as unknown as DocParagraph;
  // Table pagination may have attached legacy cache stamps containing live font
  // resolver functions. They are renderer state, not parser/model facts, and must
  // never cross the retained acquisition boundary.
  const {
    layoutLines: _layoutLines,
    lineSlice: _lineSlice,
    runs: _runs,
    paragraphMarkFontFacts: _privateParagraphMarkFontFacts,
    __paragraphTypographyAcquisition: _privateParagraphTypography,
    __complexFieldBoundaries: _privateComplexFieldBoundaries,
    __runRevisions: _privateRunRevisions,
    __measuredText: _privateMeasuredText,
    __carriedAnchorRuns: carriedRuns,
    ...semanticParagraph
  } = paragraph as DocParagraph & Record<string, unknown> & {
    __paragraphTypographyAcquisition?: InternalParagraphTypographyWire;
    __complexFieldBoundaries?: readonly InternalComplexFieldBoundaryWire[];
    __runRevisions?: readonly (DocRun['revision'] | null)[];
    __measuredText?: true;
    __carriedAnchorRuns?: readonly DocRun[];
  };
  const typographyInput = paragraphTypographyAcquisitionInput(parserParagraph);
  const complexFieldBoundaries = (
    paragraph as InternalDocParagraph
  ).__complexFieldBoundaries?.map((boundary): ComplexFieldBoundaryInput => ({
    occurrenceKey: [
      'complex-field',
      source.story,
      source.storyInstance,
      source.path.slice(0, -1).join('.'),
      String(boundary.occurrenceId),
    ].join(':'),
    boundary: boundary.boundary,
    runIndex: boundary.runIndex,
    fieldType: boundary.fieldType,
    instruction: boundary.instruction,
    ...(boundary.hyperlinkAnchor === undefined
      ? {}
      : { hyperlinkAnchor: boundary.hyperlinkAnchor }),
    ...(boundary.locked === true ? { locked: true } : {}),
  }));
  const numbering = semanticParagraph.numbering as (InternalNumberingInfo) | null;
  const canonicalNumbering = numbering == null ? null : (({
    fontFacts: _privateNumberingFontFacts,
    ...retainedNumbering
  }) => retainedNumbering)(numbering);
  const snapshot = structuredClone({
    ...semanticParagraph,
    numbering: canonicalNumbering,
  }) as Omit<DocParagraph, 'runs'>;
  const sidecarEntries = unavailableDrawingEntries(parserParagraph);
  const runPairs: Array<Readonly<{
    run: DocRun | UnavailableDrawingRunWire;
    originalRun: DocRun | UnavailableDrawingRunWire;
  }>> = [];
  if (sidecarEntries.length === 0) {
    parserParagraph.runs.forEach((run, runIndex) => {
      runPairs.push({ run, originalRun: parserParagraph.runs[runIndex]! });
    });
  } else {
    let entryIndex = 0;
    for (let publicRunIndex = 0; publicRunIndex <= parserParagraph.runs.length; publicRunIndex += 1) {
      while (sidecarEntries[entryIndex]?.publicRunIndex === publicRunIndex) {
        const originalRun = sidecarEntries[entryIndex]!.run;
        runPairs.push({
          run: originalRun,
          originalRun,
        });
        entryIndex += 1;
      }
      if (publicRunIndex < parserParagraph.runs.length) {
        runPairs.push({
          run: parserParagraph.runs[publicRunIndex]!,
          originalRun: parserParagraph.runs[publicRunIndex]!,
        });
      }
    }
  }
  const projectRun = (
    run: DocRun | UnavailableDrawingRunWire,
    originalRun: DocRun | UnavailableDrawingRunWire,
    runIndex: number,
  ): ParagraphAcquisitionRun => {
    const internalRun = run as UnavailableDrawingRunWire;
    if (internalRun.type === 'unavailableDrawing') {
      const localAnchorInput = anchorAcquisitionInput(originalRun);
      const anchorInput = localAnchorInput === undefined
        ? undefined
        : snapshotPlainData({
            ...localAnchorInput,
            occurrenceId: anchorOccurrenceKey(source, localAnchorInput.occurrenceId),
          }, 'DOCX scoped unavailable drawing anchor acquisition input');
      const {
        __anchorAcquisition: _privateAnchor,
        __inlinePosition: inlinePosition,
        __inlineObjectFontFacts: inlineFontFacts,
        ...retainedRun
      } = internalRun as typeof internalRun & {
        __inlinePosition?: number;
        __inlineObjectFontFacts?: InternalRunFontFacts;
      };
      // An inline picture placeholder takes its picture's acquisition facts:
      // the hosting run's font (automatic leading) and the DrawingML origin.
      const placeholderPicture = internalRun.resourceKind === 'image' && anchorInput === undefined;
      return Object.freeze({
        ...retainedRun,
        ...(placeholderPicture ? { inlineObjectOrigin: 'drawingml' as const } : {}),
        ...(placeholderPicture && inlineFontFacts
          ? { inlineObjectShapeInput: nonContentRunShapeInput(inlineFontFacts) } : {}),
        ...(typeof inlinePosition === 'number' && Number.isFinite(inlinePosition) && inlinePosition !== 0
          ? { inlinePositionPt: inlinePosition } : {}),
        ...(anchorInput === undefined ? {} : { anchorAcquisitionInput: anchorInput }),
      });
    }
    if (run.type === 'math') {
      const runRef: SourceRef = Object.freeze({ ...source, path: Object.freeze([...source.path, runIndex]) });
      const internal = run as Partial<InternalMathRun>;
      return Object.freeze({
        type: 'math',
        // §17.13.5 revision containers also wrap OMML. Resource acquisition
        // must preserve omission/markup ownership independently of math content.
        ...(run.revision ? { revision: Object.freeze({ ...run.revision }) } : {}),
        display: run.display,
        fontSize: run.fontSize,
        ...(run.jc === undefined ? {} : { jc: run.jc }),
        source: internal.source ?? runRef,
        resourceKey: internal.resourceKey ?? mathResourceKey(runRef, run.display ? 'display' : 'inline'),
        fallbackText: mathFallbackText(run.nodes),
      });
    }
    if (run.type === 'anchorHost') {
      const internal = run as typeof run & {
        __anchorOccurrenceId?: string;
        __listLabel?: InternalNoBreakHyphenWire['__listLabel'];
      };
      const { __anchorOccurrenceId, __listLabel: listLabel, ...host } = internal;
      return Object.freeze({
        ...host,
        ...(__anchorOccurrenceId === undefined
          ? {}
          : { anchorOccurrenceId: anchorOccurrenceKey(source, __anchorOccurrenceId) }),
        ...(isListLabel(listLabel) ? { listLabel } : {}),
      }) as ParagraphAcquisitionRun;
    }
    if (run.type === 'shape' || run.type === 'image' || run.type === 'chart') {
      const localAnchorInput = anchorAcquisitionInput(originalRun);
      const anchorInput = localAnchorInput === undefined
        ? undefined
        : snapshotPlainData({
            ...localAnchorInput,
            occurrenceId: anchorOccurrenceKey(source, localAnchorInput.occurrenceId),
          }, 'DOCX scoped anchor acquisition input');
      const {
        __anchorAcquisition: _privateAnchor,
        __listLabel: listLabel,
        __inlineObjectFontFacts: _privateInlineFont,
        __inlineObjectOrigin: privateInlineOrigin,
        __inlineGroupRotation: privateGroupRotation,
        __vmlHorizontalRule: privateHorizontalRule,
        __outline: _privateOutline,
        __geometry: _privateGeometry,
        ...publicRun
      } = run as typeof run & InternalAnchorRunWire & Pick<InternalNoBreakHyphenWire, '__listLabel'>
        & { __inlineObjectFontFacts?: InternalRunFontFacts; __inlineObjectOrigin?: string; __inlineGroupRotation?: number;
          __vmlHorizontalRule?: unknown; __outline?: unknown; __geometry?: unknown };
      const inlineFont = inlineObjectShapeInput(originalRun);
      const inlinePositionPt = inlineObjectPositionPt(originalRun);
      const inlineOrigin = privateInlineOrigin === 'drawingml' || privateInlineOrigin === 'vmlStaticTextbox'
        ? privateInlineOrigin : undefined;
      if (run.type !== 'shape') {
        const retainedRun = run.type === 'chart'
          ? (({ chart: _chartPayload, ...marker }) => ({
              ...marker,
              resourceKey: chartResourceKey({ ...source, path: [...source.path, runIndex] }),
            }))(publicRun as Extract<DocRun, { type: 'chart' }>)
          : publicRun;
        return Object.freeze({
          ...structuredClone(retainedRun),
          ...(inlineFont ? { inlineObjectShapeInput: inlineFont } : {}),
          ...(inlinePositionPt === undefined ? {} : { inlinePositionPt }),
          ...(inlineOrigin ? { inlineObjectOrigin: inlineOrigin } : {}),
          ...(anchorInput === undefined ? {} : { anchorAcquisitionInput: anchorInput }),
          ...(run.type === 'image' && isListLabel(listLabel) ? { listLabel } : {}),
        }) as ParagraphAcquisitionRun;
      }
      const originalShape = originalRun as ShapeRun;
      const vmlTextPathInput = vmlTextPathAcquisitionInput(originalShape);
      const shapeSource: SourceRef = Object.freeze({
        ...source,
        path: Object.freeze([...source.path, runIndex]),
      });
      const textBoxInput = textBoxAcquisitionInput(originalShape, {
        story: 'textbox',
        storyInstance: `${shapeSource.story}:${shapeSource.storyInstance}:${shapeSource.path.join('.')}`,
        path: [],
      });
      const {
        textBoxContent: _privateTextBoxContent,
        textBlocks: _publicCompatibilityTextBlocks,
        textPath: _privateVmlTextPath,
        ...retainedShape
      } = publicRun as InternalShapeRun;
      return Object.freeze({
        type: 'shape' as const,
        ...structuredClone(retainedShape),
        ...(inlineFont ? { inlineObjectShapeInput: inlineFont } : {}),
        ...(inlinePositionPt === undefined ? {} : { inlinePositionPt }),
        ...(inlineOrigin ? { inlineObjectOrigin: inlineOrigin } : {}),
        ...(typeof privateGroupRotation === 'number' && Number.isFinite(privateGroupRotation)
          ? { inlineGroupRotation: privateGroupRotation } : {}),
        ...((publicRun as ShapeRun).inline === true ? horizontalRuleInput(privateHorizontalRule) : {}),
        ...(vmlTextPathInput === undefined ? {} : { vmlTextPathInput }),
        ...((textBoxInput.kind === 'complete'
          ? textBoxInput.blockCount
          : textBoxInput.paragraphs.length) === 0 ? {} : { textBoxInput }),
        ...(anchorInput === undefined ? {} : { anchorAcquisitionInput: anchorInput }),
      }) as ParagraphAcquisitionRun;
    }
    if (run.type === 'text' || run.type === 'field') {
      const originalTextRun = originalRun as Extract<DocRun, { type: 'text' | 'field' }>;
      const runTypographyInput = runTypographyAcquisitionInput(originalTextRun);
      const {
        __typographyAcquisition: _privateRunTypography,
        __noBreakBefore: noBreakBefore,
        __noBreakAfter: noBreakAfter,
        __noBreakHyphenOffsets: noBreakHyphenOffsets,
        __optionalHyphen: optionalHyphen,
        __rubyBaseContinuation: rubyBaseContinuation,
        __symbolCharacter: symbolCharacter,
        __spaceAdvancePt: spaceAdvancePt,
        __listLabel: listLabel,
        __fieldValue: fieldValue,
        __fieldLock: fieldLock,
        ...publicRun
      } = run as typeof run & InternalNoBreakHyphenWire & {
        __typographyAcquisition?: InternalRunTypographyWire;
        __fieldLock?: true;
      };
      const noBreakRanges = run.type === 'text'
        ? noBreakHyphenOffsets
          ?.filter((end) => Number.isInteger(end) && end > 0 && end <= run.text.length)
          .map((end) => Object.freeze({ start: end - 1, end }))
        : undefined;
      return Object.freeze({
        ...structuredClone(publicRun),
        ...(optionalHyphen === true && run.type === 'text' ? { optionalHyphen: true } : {}),
        ...(rubyBaseContinuation === true && run.type === 'text' ? { rubyBaseContinuation: true } : {}),
        ...(symbolCharacter === true && run.type === 'text' ? { symbolCharacter: true } : {}),
        ...(run.type === 'text' && typeof spaceAdvancePt === 'number'
          && Number.isFinite(spaceAdvancePt) && spaceAdvancePt >= 0 ? { spaceAdvancePt } : {}),
        ...(run.type === 'text' && isListLabel(listLabel) ? { listLabel } : {}),
        ...(run.type === 'text' && fieldValue === true ? { fieldValue: true } : {}),
        ...(fieldLock === true && run.type === 'field' ? { locked: true } : {}),
        ...(noBreakBefore === true ? { noBreakBefore: true } : {}),
        ...(noBreakAfter === true ? { noBreakAfter: true } : {}),
        ...(noBreakRanges?.length ? { noBreakRanges: Object.freeze(noBreakRanges) } : {}),
        ...(runTypographyInput === undefined ? {} : { typographyInput: runTypographyInput }),
      }) as ParagraphAcquisitionRun;
    }
    return Object.freeze(structuredClone(run)) as ParagraphAcquisitionRun;
  };
  const runs = runPairs.map(({ run, originalRun }, runIndex) => projectRun(run, originalRun, runIndex));
  // Note shapes carried by this paragraph (withNoteShapeHostParagraph):
  // projected like its runs, numbered after them, but never part of them,
  // so no rule that reads the paragraph's runs sees them.
  const carriedAnchorRuns = (carriedRuns ?? []).map((run, index) => projectRun(run, run, runPairs.length + index));
  return deepFreezePlainData({
    ...snapshot,
    runs: runs as readonly ParagraphAcquisitionRun[],
    ...(carriedAnchorRuns.length > 0 ? { carriedAnchorRuns } : {}),
    ...(joinsNextParagraphs.has(paragraph) ? { joinsNextParagraph: true as const } : {}),
    ...(sectionMarkFoldsPt.has(paragraph)
      ? { spaceBefore: paragraph.spaceBefore - sectionMarkFoldsPt.get(paragraph)! } : {}),
    ...(complexFieldBoundaries?.length
      ? { complexFieldBoundaries }
      : {}),
    numberingMarkerShapeInput: paragraph.numbering
      ? numberingMarkerShapeInput(
          paragraph.numbering,
          parserParagraph.runs.find(
            (run): run is Extract<DocRun, { type: 'text' | 'field' }> =>
              run.type === 'text' || run.type === 'field',
          )?.fontSize ?? paragraph.defaultFontSize ?? 10,
        )
      : undefined,
    paragraphMarkShapeInput: paragraphMarkShapeInput(paragraph),
    ...(typographyInput === undefined ? {} : { typographyInput }),
  }) as unknown as ParagraphAcquisitionInput;
}

/** Immutable acquisition input of a reserved separator paragraph. Each
 * participant enters as a text-free run with its own effective character
 * properties, projected by the same text-run boundary as any other run
 * (private typography sidecars included), then tagged with its separator
 * role. The paragraph keeps its own paragraph and paragraph-mark facts. */
export function reservedNoteSeparatorParagraphAcquisitionInput(
  paragraph: DeepReadonly<DocParagraph>,
  participants: readonly NoteSeparatorParticipant[],
  source: SourceRef,
): ParagraphAcquisitionInput {
  const parserParagraph = {
    ...(paragraph as unknown as DocParagraph),
    type: 'paragraph',
    runs: participants.map(({ run }) => ({ ...(run as unknown as DocxTextRun), type: 'text', text: '' })),
  } as unknown as ParagraphLayoutSource;
  const input = paragraphAcquisitionInput(parserParagraph, source);
  if (input.runs.length !== participants.length) {
    throw new Error('Reserved note separator participants were not projected one-to-one');
  }
  return deepFreezePlainData({
    ...input,
    runs: input.runs.map((run, index) => ({
      ...run,
      noteSeparatorCharacter: participants[index]!.role,
    })),
  }) as unknown as ParagraphAcquisitionInput;
}

/** The zero-width metrics run of a separator marker: the marker's font and
 * size, unraised (§17.3.2.24 w:position does not lift the rule's line). */
function separatorMarkerMetricsRun(run: DocRun): DocRun {
  const typography = (run as Readonly<{ __typographyAcquisition?: Record<string, unknown> }>).__typographyAcquisition;
  return {
    ...run,
    text: '\u200b',
    noBreakBefore: true,
    position: undefined,
    ...(typography ? { __typographyAcquisition: { ...typography, positionPt: { status: 'valid', raw: '0', value: 0 } } } : {}),
  } as unknown as DocRun;
}

/** Immutable acquisition input of an ordinary DOCX formatted separator
 * paragraph. A run-free paragraph (no marker) reserves the paragraph-mark line
 * box with the paragraph's spacing and line rule; a marker run is laid out in
 * place, so the paragraph's indents and alignment position its rule. */
export function selectedNoteSeparatorParagraphAcquisitionInput(
  paragraph: DeepReadonly<DocParagraph>,
  source: SourceRef,
  mark: 'short' | 'full' | 'none' = 'short',
): ParagraphAcquisitionInput {
  // The run-free shape, or text runs around the marker: the marker run keeps
  // its properties as a zero-width text run (its line metrics) followed by
  // one empty inline object of the marker's advance, where layout draws the
  // rule; a continuation marker owns its whole line
  // (WORD_NOTE_SEPARATOR_GEOMETRY).
  const authored = (paragraph.runs ?? []) as readonly DocRun[];
  const markerIndex = authored.findIndex(isNoteSeparatorMarkerRun);
  const lineBreak = { type: 'break', breakType: 'line' } as DocRun;
  const runs = markerIndex < 0 ? authored : authored.flatMap((run, index) => {
    if (index !== markerIndex) return [run];
    const fillsLine = mark === 'full';
    return [
      ...(fillsLine && index > 0 && authored[index - 1]?.type !== 'break' ? [lineBreak] : []),
      {
        type: 'shape', inline: true, widthPt: noteSeparatorMarkerAdvancePt(mark), heightPt: 0,
        subpaths: [], fill: null, stroke: null, wrapMode: null,
      } as unknown as DocRun,
      // Glued to the marker object so it shares the object's line. It lends
      // the line its font metrics, not a w:position raise: a marker formatted
      // like its paragraph mark keeps the mark's line.
      separatorMarkerMetricsRun(run),
      ...(fillsLine && index < authored.length - 1 && authored[index + 1]?.type !== 'break' ? [lineBreak] : []),
    ];
  });
  return paragraphAcquisitionInput({
    ...(paragraph as unknown as DocParagraph),
    type: 'paragraph',
    runs,
  } as unknown as ParagraphLayoutSource, source);
}

/** Pure structural normalization for stable math addressing and parser-only
 * acquisition sidecars. Only affected ancestry is shallow-cloned; the caller's
 * parser model is untouched and the returned public model contains only the
 * declared `DocRun` union. */
export function normalizeInternalDocumentModel(doc: DocxDocumentModel): NormalizedDocumentInput {
  return normalizeInternalDocumentModelWithOwnership(doc, false);
}

/** Destructive equivalent for an exclusively builder-owned parser graph. It
 * preserves the same normalized contract while replacing changed ancestry in
 * place, avoiding another complete body-index graph at the stream terminal. */
export function normalizeOwnedInternalDocumentModel(
  doc: DocxDocumentModel,
  retainedInput?: RetainedParagraphInput,
): NormalizedDocumentInput {
  return normalizeInternalDocumentModelWithOwnership(doc, true, retainedInput);
}

type AutomaticSpacingEdges = Parameters<typeof automaticSpacingNeighbourhood>[2];
/** Box edges that drop automatic paragraph margins (WORD_HTML_PARAGRAPH_AUTO_SPACING):
 * both edges of a table cell, and the start of the document body, a header
 * and a text box. Footer and note starts and every other end keep them. */
const CELL_AUTO_SPACING_EDGES: AutomaticSpacingEdges = Object.freeze({ start: true, end: true });
const STORY_START_AUTO_SPACING_EDGES: AutomaticSpacingEdges = Object.freeze({ start: true, end: false });
const NO_AUTO_SPACING_EDGES: AutomaticSpacingEdges = Object.freeze({ start: false, end: false });
/** Which automatic-spacing edges a sibling sequence has; `body` also takes its
 * neighbours from the body flow participants. */
type AutomaticSpacingFlow = 'body' | 'cell' | 'header' | 'story';
/** Stands for a hidden paragraph whose page break still applies. */
const RETAINED_HIDDEN_BREAK = Object.freeze({ type: 'pageBreak' });

/**
 * Automatic-spacing neighbourhoods of the document body's flow participants,
 * in one linear pass. Body flow swallows vanished inkless paragraphs
 * (isSwallowedHiddenBodyParagraph), so they neither open the body nor
 * separate or join list items; one whose pageBreakBefore still applies
 * (WORD_HIDDEN_PARAGRAPH_UNJOINABLE_PAGE_BREAK) remains a break. Swallowed
 * paragraphs get no neighbourhood: they lay out no block.
 */
function bodyFlowAutoSpacingNeighbourhoods(
  body: readonly BodyElement[],
): readonly (AutomaticSpacingNeighbourhood | undefined)[] {
  const swallowed = (element: BodyElement): boolean =>
    element.type === 'paragraph' && isSwallowedHiddenBodyParagraph(element);
  const retainedBreaks = wordHiddenParagraphRetainedBreaks(body, (element): WordHiddenParagraphRunFact => (
    swallowed(element)
      ? {
          hidden: true,
          framed: element.type === 'paragraph' && paragraphFrameFact(element).framed !== undefined,
          pageBreakBefore: element.type === 'paragraph' && element.pageBreakBefore === true,
        }
      : {
          hidden: false,
          blocksJoin: element.type === 'table'
            || (element.type === 'paragraph' && paragraphFrameFact(element).framed === 'frame'),
        }));
  const participants: Parameters<typeof automaticSpacingNeighbourhood>[0][number][] = [];
  const positions = body.map((element, index) => {
    if (!swallowed(element)) return participants.push(element) - 1;
    if (retainedBreaks.has(index)) participants.push(RETAINED_HIDDEN_BREAK);
    return -1;
  });
  return positions.map((position) => (position < 0
    ? undefined
    : automaticSpacingNeighbourhood(participants, position, STORY_START_AUTO_SPACING_EDGES)));
}

/**
 * Automatic-spacing neighbourhoods of a table cell's flow participants. A cell
 * swallows a vanished inkless paragraph other than its last one
 * (WORD_HIDDEN_CELL_PARAGRAPH_JOINS_NEXT, the layout side is
 * isSwallowedHiddenCellParagraph), so it neither opens nor closes the cell
 * and separates no neighbours; it gets no neighbourhood.
 */
function cellFlowAutoSpacingNeighbourhoods(
  content: readonly BodyElement[],
): readonly (AutomaticSpacingNeighbourhood | undefined)[] {
  const participants: BodyElement[] = [];
  const positions = content.map((element, index) => (
    index < content.length - 1 && element.type === 'paragraph' && isSwallowedHiddenBodyParagraph(element)
      ? -1 : participants.push(element) - 1));
  return positions.map((position) => (position < 0
    ? undefined
    : automaticSpacingNeighbourhood(participants, position, CELL_AUTO_SPACING_EDGES)));
}

type SpacingSide = 'spaceBefore' | 'spaceAfter';

/**
 * Records the spaces that contextualSpacing takes away at the cell edges of a
 * story (WORD_CONTEXTUAL_SPACING_CELL_EDGES), in one pass over its paragraphs
 * in document order. Two paragraphs are neighbours across the start of a table
 * and across the edge between two cells of a row, at any table depth. The end
 * of a row stands between the last cell and what follows, like a paragraph in
 * the default style. Neighbours in the same container keep both spaces here:
 * their gap is folded where they are stacked (paragraphGapPt).
 */
function collectContextualCellEdges(
  blocks: readonly Readonly<{ type: string }>[],
  defaultStyleId: string | undefined,
  dropped: Map<DocParagraph, Set<SpacingSide>>,
): void {
  void WORD_CONTEXTUAL_SPACING_CELL_EDGES;
  type Neighbour = Pick<DocParagraph, 'styleId' | 'contextualSpacing'>;
  const rowEnd: Neighbour = { styleId: defaultStyleId };
  const meet = (above: Neighbour, below: Neighbour): void => {
    if (!above.styleId || above.styleId !== below.styleId) return;
    if (above.contextualSpacing === true) dropSpace(above as DocParagraph, 'spaceAfter');
    if (below.contextualSpacing === true) dropSpace(below as DocParagraph, 'spaceBefore');
  };
  const dropSpace = (paragraph: DocParagraph, side: SpacingSide): void => {
    dropped.set(paragraph, (dropped.get(paragraph) ?? new Set()).add(side));
  };
  let previous: Neighbour | undefined;
  const visit = (elements: readonly Readonly<{ type: string }>[]): void => {
    elements.forEach((element, index) => {
      if (element.type === 'paragraph') {
        const paragraph = element as DocParagraph & Readonly<{ type: string }>;
        if (previous && (index === 0 || previous === rowEnd)) meet(previous, paragraph);
        previous = paragraph;
      } else if (element.type === 'table') {
        for (const row of (element as unknown as DocTable).rows) {
          for (const cell of row.cells) visit(cell.content);
          if (previous) meet(previous, rowEnd);
          previous = rowEnd;
        }
      } else {
        previous = undefined;
      }
    });
  };
  visit(blocks);
}

const noteName = ({ kind, id }: Readonly<{ kind: string; id: string }>) => `${kind}:${id}`;

/** Each referenced note's references in the body, with the revision of each:
 * a reference deleted or moved away is gone from the final view. */
function noteReferences(doc: DocxDocumentModel): Map<string, unknown[]> {
  const references = new Map<string, unknown[]>();
  const visitReferences = (blocks: readonly BodyElement[] | readonly unknown[]) => {
    for (const element of blocks as readonly BodyElement[]) {
      if (element.type === 'paragraph') {
        const revisions = (element as InternalDocParagraph).__runRevisions ?? [];
        element.runs.forEach((run, index) => {
          if (run.type !== 'text' || !run.noteRef || run.noteRef.id.length === 0) return;
          const key = `${run.noteRef.kind}:${run.noteRef.id}`;
          const list = references.get(key);
          if (list) list.push(revisions[index] ?? null);
          else references.set(key, [revisions[index] ?? null]);
        });
      } else if (element.type === 'table') {
        for (const row of element.rows) for (const cell of row.cells) visitReferences(cell.content);
      }
    }
  };
  visitReferences(doc.body);
  return references;
}

/** The notes whose shapes withNoteShapeHostParagraph gives to the paragraph
 * after the body of a parsed model, each with the index of its first run. */
export function noteShapeHostRuns(doc: DocxDocumentModel): readonly Readonly<{ note: string; first: number; count: number }>[] {
  const noteShapes = (doc as InternalDocxDocumentModel).__noteLayoutSettings?.noteShapes;
  if (!noteShapes) return [];
  const references = noteReferences(doc);
  let first = 0;
  return noteShapes.filter((group) => references.has(noteName(group))).map((group) => {
    first += group.runs.length;
    return { note: noteName(group), first: first - group.runs.length, count: group.runs.length };
  });
}

/** word-note-vml-host-paragraph: append the parser's host paragraph of the
 * notes' absolutely positioned VML shapes to the end of the main story, once
 * (the settings no longer carry it afterwards). */
/** word-note-vml-host-paragraph: the absolutely positioned VML shapes of the
 * notes the main story references move to one empty Normal paragraph appended
 * to the body. An unreferenced note is not laid out, so it gives none. */
function withNoteShapeHostParagraph(doc: DocxDocumentModel): DocxDocumentModel {
  const settings = (doc as InternalDocxDocumentModel).__noteLayoutSettings;
  const host = settings?.noteShapeHostParagraph;
  if (!settings || (!host && settings.noteShapes === undefined)) return doc;
  const { noteShapeHostParagraph: _host, noteShapes, ...retained } = settings;
  const references = noteReferences(doc);
  const omitted = (revision: unknown) => {
    const kind = (revision as Readonly<{ kind?: string }> | null)?.kind;
    return kind === 'deletion' || kind === 'moveFrom';
  };
  const groups = (noteShapes ?? []).filter((group) => references.has(noteName(group)));
  // Each shape's effective revision: a note whose every reference is deleted
  // gives up its shapes with that deletion (whatever their own revision), so
  // the final view omits them as it omits the note; otherwise the shape keeps
  // its own revision.
  const runs = groups.flatMap((group) => group.runs);
  const revisions = groups.flatMap((group) => {
    const own = references.get(`${group.kind}:${group.id}`)!;
    const deletion = own.every(omitted) ? own[0] : undefined;
    return group.runs.map((_, index) => deletion ?? group.__runRevisions?.[index] ?? null);
  });
  // The host paragraph is appended only when some shape survives in the
  // final view; otherwise the shapes ride the last body paragraph, so no
  // view gains an empty host line or page.
  const visible = revisions.some((revision) => !omitted(revision));
  const withRevisions = (paragraph: BodyElement, before: number, existing: readonly unknown[] = []) =>
    revisions.some((revision) => revision !== null)
      ? { __runRevisions: [...Array.from({ length: before }, (_, index) => existing[index] ?? null), ...revisions] }
      : existing.length > 0 ? { __runRevisions: existing } : {};
  if (!host || runs.length === 0) return { ...doc, __noteLayoutSettings: retained } as DocxDocumentModel;
  if (!visible) {
    // Every shape is deleted (or its note's references are): the markup view
    // shows them marked deleted and the final view omits them. They are
    // carried by the story's last paragraph in document order that takes part
    // in the retained flow (inside a table cell when the body ends with a
    // table) in a private list beside its runs (`__carriedAnchorRuns`), which
    // layout places only after that paragraph is laid out
    // (layout/paragraph.ts): no rule that reads the carrier's runs sees them,
    // so its lines, mark and pagination are those of the paragraph alone.
    // Each carried run keeps its own revision (the carrier's __runRevisions
    // never see them).
    const carriedRuns = runs.map((run, index) => {
      const revision = revisions[index];
      return (revision ? { ...run, revision } : run) as DocRun;
    });
    const carry = (paragraph: DocParagraph): BodyElement => {
      const existing = (paragraph as Readonly<{ __carriedAnchorRuns?: readonly DocRun[] }>).__carriedAnchorRuns ?? [];
      return { ...paragraph, __carriedAnchorRuns: [...existing, ...carriedRuns] } as unknown as BodyElement;
    };
    // The last paragraph that takes part in the retained flow: a swallowed
    // hidden paragraph, a cell's structural trailing paragraph and a
    // vertical-merge continuation lay out no content of their own.
    const appendToLast = (blocks: readonly unknown[], inCell?: Readonly<{ hideMark: boolean }>): unknown[] | undefined => {
      for (let index = blocks.length - 1; index >= 0; index -= 1) {
        const element = blocks[index] as BodyElement;
        if (element.type === 'paragraph') {
          const ownsNoFlow = inCell
            ? cellParagraphOwnsNoFlow(blocks as Parameters<typeof cellParagraphOwnsNoFlow>[0], index, inCell.hideMark)
            : index < blocks.length - 1 && isSwallowedHiddenBodyParagraph(element);
          if (ownsNoFlow) continue;
          const next = [...blocks];
          next[index] = carry(element);
          return next;
        }
        if (element.type === 'table') {
          for (let row = element.rows.length - 1; row >= 0; row -= 1) {
            // A §17.4.49 header row repeats on every page of the table: its
            // paragraphs would publish the shape once per page.
            if (element.rows[row]!.isHeader) continue;
            const cells = element.rows[row]!.cells;
            for (let cell = cells.length - 1; cell >= 0; cell -= 1) {
              // A §17.4.85 vertical-merge continuation lays out none of its
              // content.
              if (cells[cell]!.vMerge === false) continue;
              const content = appendToLast(cells[cell]!.content, {
                hideMark: (cells[cell] as Readonly<{ hideMark?: boolean }>).hideMark === true,
              });
              if (!content) continue;
              const rows = [...element.rows];
              const nextCells = [...cells];
              nextCells[cell] = { ...cells[cell]!, content: content as typeof cells[number]['content'] };
              rows[row] = { ...rows[row]!, cells: nextCells };
              const next = [...blocks];
              next[index] = { ...element, rows };
              return next;
            }
          }
        }
      }
      return undefined;
    };
    const body = appendToLast(doc.body) as BodyElement[] | undefined;
    return { ...doc, ...(body ? { body } : {}), __noteLayoutSettings: retained } as DocxDocumentModel;
  }
  return {
    ...doc,
    body: [...doc.body, {
      ...host, type: 'paragraph', runs, ...withRevisions(host as unknown as BodyElement, 0),
    } as BodyElement],
    __noteLayoutSettings: retained,
  } as DocxDocumentModel;
}

/** Whether anything in the model can narrow the lines beside it. */
function hasWrappedObject(value: unknown): boolean {
  if (value === null || typeof value !== 'object') return false;
  const { wrapMode, framePr, tblpPr } = value as { wrapMode?: string; framePr?: unknown; tblpPr?: unknown };
  return isWrapFloat(wrapMode) || framePr != null || tblpPr != null
    || (Array.isArray(value) ? value : Object.values(value)).some(hasWrappedObject);
}

/** Paragraphs that the final view does not have as they are: there one can join
 * another and take its indents and number. */
export const paragraphsOfMarkupOnly = new WeakSet<BodyElement>();

/** Each conversion takes the math engine long, so an equation with manual
 * breaks states the room that it has in any section (MathOccurrence.broken).
 * It is known in the body where the equation is alone in a paragraph without a
 * number, in both views, and nothing wraps text. */
function withEquationRoom(
  occurrences: readonly MathOccurrence[], doc: InternalDocxDocumentModel, sections: () => BodySectionIndexInput,
): readonly MathOccurrence[] {
  if (!occurrences.some(({ broken }) => broken)) return occurrences;
  if ([doc.body, doc.headers, doc.footers, sections().occurrences.map(({ headers, footers }) => [headers, footers]), doc.__pageObjects]
    .some(hasWrappedObject)) return occurrences;
  const columnPt = Math.min(...sections().occurrences.map(({ geometry, columns, gutterPt, textDirection, sectionFlow }) => (
    sectionFlow || (textDirection ?? 'lrTb') !== 'lrTb' ? 0
      : Math.min(...computeSectionColumns({ ...doc.section, ...geometry, columns }).map(({ wPt }) => wPt)) - gutterPt)));
  return occurrences.map((occurrence) => {
    const { source: { story, path }, broken } = occurrence;
    const paragraph = story === 'body' && path.length === 2 ? doc.body[path[0]!] : undefined;
    if (!broken || paragraph?.type !== 'paragraph' || paragraph.numbering || paragraphsOfMarkupOnly.has(paragraph)
      || !paragraph.runs.every(({ type }) => type === 'math' || type === 'break')) return occurrence;
    const run = paragraph.runs.find((candidate) => (candidate as InternalMathRun).resourceKey === occurrence.resourceKey);
    if (run?.type !== 'math') return occurrence;
    const roomPt = columnPt - paragraph.indentLeft - paragraph.indentRight - Math.max(0, paragraph.indentFirst);
    // Less one em: a document grid can shorten a line by a character.
    return Object.freeze(withLineRoom(occurrence, roomPt / run.fontSize - 1));
  });
}

function normalizeInternalDocumentModelWithOwnership(
  doc: DocxDocumentModel,
  consumeOwned: boolean,
  retainedInput?: RetainedParagraphInput,
): NormalizedDocumentInput {
  doc = withNoteShapeHostParagraph(doc);
  const notes = new Set([
    ...(doc.footnotes ?? []).map(({ id }) => noteName({ kind: 'footnote', id })),
    ...(doc.endnotes ?? []).map(({ id }) => noteName({ kind: 'endnote', id })),
  ]);
  const occurrences: MathOccurrence[] = [];
  const producer = producerDocumentSettings(doc);
  const wordCellEdges = producer.__plainFontLineBoxes !== true && producer.__libreOfficeLineBoxes !== true;
  const markDrawingsJoin = buildDocxCompatProfile(doc.settings as DocxCompatSettingsInput | undefined)
    .sectionMarkDrawingsJoinNext;
  const defaultStyleId = (doc as InternalDocxDocumentModel)
    .__documentTypographySettings?.defaultParagraphStyleId;
  const contextualCellEdges = new Map<DocParagraph, Set<SpacingSide>>();
  const normalizeElement = (
    element: BodyElement,
    story: SourceRef['story'],
    storyInstance: string,
    path: number[],
    autoSpacing?: AutomaticSpacingNeighbourhood,
  ): BodyElement => {
    if (element.type === 'paragraph') {
      const internalParagraph = element as InternalDocParagraph;
      const runRevisions = internalParagraph.__runRevisions ?? [];
      let runsChanged = internalParagraph.__runRevisions !== undefined;
      const runs: DocRun[] = [];
      const unavailableDrawings: UnavailableDrawingSidecarEntry[] = [];
      const authoredRuns = paragraphRunsWithUnavailableDrawings(element);
      const hasEmbeddedUnavailableDrawing = (
        element.runs as unknown as readonly Readonly<{ type: string }>[]
      ).some((run) => run.type === 'unavailableDrawing');
      authoredRuns.forEach((wireRun, runIndex) => {
        // Parser-private object position: keep it off the public run and in
        // the run-identity side table (inlineObjectPositionPt).
        // An unavailable drawing stays in the parser-private sidecar, which
        // keeps the fact as authored.
        const wirePosition = wireRun.type === 'unavailableDrawing'
          ? undefined : (wireRun as { readonly __inlinePosition?: unknown }).__inlinePosition;
        let rawRun = wireRun;
        if (wirePosition !== undefined) {
          const { __inlinePosition: _privatePosition, ...publicRun } = wireRun as typeof wireRun & { __inlinePosition?: unknown };
          rawRun = publicRun as typeof wireRun;
          runsChanged = true;
        }
        // A reference to a note that the file does not hold is only its mark:
        // the layout gives every reference with an id room for a note. Inside a
        // note none is given, and a mark without an id is the note's own.
        if (rawRun.type === 'text' && story !== 'footnote' && story !== 'endnote' && rawRun.noteRef?.id && !notes.has(noteName(rawRun.noteRef))) {
          rawRun = { ...rawRun, noteRef: { ...rawRun.noteRef, id: '' } };
          runsChanged = true;
        }
        // A run normalized before carries its fact in the side table; any
        // replacement identity (a cloned shape whose text box changed) must
        // keep it.
        const position = typeof wirePosition === 'number'
          ? wirePosition : inlineObjectPositions.get(wireRun);
        const firstRunIndex = runs.length;
        normalizeParagraphRun(rawRun, runIndex);
        if (position !== undefined && Number.isFinite(position) && position !== 0
          && runs.length === firstRunIndex + 1) {
          inlineObjectPositions.set(runs[firstRunIndex]!, position);
        }
      });
      let carriedRuns = internalParagraph.__carriedAnchorRuns;
      if (carriedRuns) {
        const ownRunCount = runs.length;
        carriedRuns.forEach((run, index) => normalizeParagraphRun(run, authoredRuns.length + index));
        carriedRuns = runs.splice(ownRunCount);
      }
      function normalizeParagraphRun(rawRun: Readonly<DocRun | UnavailableDrawingRunWire>, runIndex: number): void {
        const revision = runRevisions[runIndex] ?? undefined;
        const rawRevision = (rawRun as Readonly<{ revision?: DocRun['revision'] }>).revision;
        const run = revision === undefined || rawRevision !== undefined
          ? rawRun
          : { ...rawRun, revision };
        if (run !== rawRun) runsChanged = true;
        if (run.type === 'unavailableDrawing') {
          unavailableDrawings.push(Object.freeze({
            publicRunIndex: runs.length,
            run: snapshotPlainData(
              run,
              'DOCX unavailable drawing parser sidecar',
            ) as Readonly<UnavailableDrawingRunWire>,
          }));
          if (hasEmbeddedUnavailableDrawing) runsChanged = true;
          return;
        }
        if (run.type === 'math') {
          runsChanged = true;
          const source: SourceRef = Object.freeze({
            story,
            storyInstance,
            path: Object.freeze([...path, runIndex]),
          });
          const resourceKey = mathResourceKey(source, run.display ? 'display' : 'inline');
          occurrences.push(Object.freeze(mathOccurrence(run, source, resourceKey)));
          runs.push(Object.freeze({ ...run, source, resourceKey }) as InternalMathRun);
          return;
        }
        if (run.type !== 'shape') {
          runs.push(run);
          return;
        }
        let shape = run as Extract<DocRun, { type: 'shape' }> & InternalShapeRun;
        if (shape.textBlocks?.some(block => block.beforeAutospacing === true || block.afterAutospacing === true)) {
          const textBlocks = shape.textBlocks.map((block, blockIndex, blocks) => {
            const spacing = resolveAutomaticParagraphMarginsPt(
              block, doc.settings?.doNotUseHtmlParagraphAutoSpacing === true,
              automaticSpacingNeighbourhood(blocks, blockIndex, STORY_START_AUTO_SPACING_EDGES),
            );
            return spacing.spaceBefore === block.spaceBefore && spacing.spaceAfter === block.spaceAfter
              ? block : { ...block, ...spacing };
          });
          if (textBlocks.some((block, index) => block !== shape.textBlocks?.[index])) {
            shape = { ...shape, textBlocks };
            runsChanged = true;
          }
        }
        const content = shape.textBoxContent;
        if (content === undefined) {
          runs.push(shape as DocRun);
          return;
        }
        const shapeSource: SourceRef = {
          story,
          storyInstance,
          path: [...path, runIndex],
        };
        const textBoxStoryInstance = `${shapeSource.story}:${shapeSource.storyInstance}:${shapeSource.path.join('.')}`;
        let contentChanged = false;
        if (wordCellEdges) collectContextualCellEdges(content, defaultStyleId, contextualCellEdges);
        const textBoxContent = (consumeOwned ? content : new Array<InternalTextBoxBlock>(content.length));
        content.forEach((block, blockIndex): void => {
          if (block.type === 'unsupportedTextBoxBlock') {
            textBoxContent[blockIndex] = block;
            return;
          }
          const normalized = normalizeElement(
            block,
            'textbox',
            textBoxStoryInstance,
            [blockIndex],
            automaticSpacingNeighbourhood(content, blockIndex, STORY_START_AUTO_SPACING_EDGES),
          ) as Extract<BodyElement, { type: 'paragraph' | 'table' }>;
          if (normalized !== block) contentChanged = true;
          textBoxContent[blockIndex] = normalized;
        });
        if (!contentChanged) {
          runs.push(shape as DocRun);
          return;
        }
        runsChanged = true;
        if (consumeOwned) {
          shape.textBoxContent = textBoxContent;
          runs.push(shape as DocRun);
        } else {
          runs.push({ ...shape, textBoxContent } as DocRun);
        }
      }
      const margins = resolveAutomaticParagraphMarginsPt(
        element, doc.settings?.doNotUseHtmlParagraphAutoSpacing === true, autoSpacing,
      );
      const droppedSides = contextualCellEdges.get(element);
      // WORD_INLINE_BREAK_CONTINUATION: the space before and the number stay
      // with the first piece of the source paragraph.
      const continuation = element.continuesParagraph === true;
      const spacing = {
        spaceBefore: continuation || droppedSides?.has('spaceBefore') ? 0 : margins.spaceBefore,
        spaceAfter: droppedSides?.has('spaceAfter') ? 0 : margins.spaceAfter,
        ...(continuation ? { numbering: null } : {}),
      };
      const spacingChanged = spacing.spaceBefore !== element.spaceBefore
        || spacing.spaceAfter !== element.spaceAfter
        || (continuation && element.numbering != null);
      const measuredText = internalParagraph.__measuredText === true;
      let paragraph: Extract<BodyElement, { type: 'paragraph' }>;
      if (consumeOwned) {
        if (runsChanged) Object.assign(element, { runs, ...(carriedRuns ? { __carriedAnchorRuns: carriedRuns } : {}) });
        if (spacingChanged) Object.assign(element, spacing);
        delete (element as InternalDocParagraph).__runRevisions;
        delete (element as { __measuredText?: true }).__measuredText;
        paragraph = element;
      } else if (runsChanged || spacingChanged || measuredText) {
        const {
          __runRevisions: _privateRunRevisions,
          __measuredText: _privateMeasuredText,
          ...publicParagraph
        } = internalParagraph;
        paragraph = {
          ...publicParagraph, ...spacing, runs, ...(carriedRuns ? { __carriedAnchorRuns: carriedRuns } : {}),
        } as Extract<BodyElement, { type: 'paragraph' }>;
      } else {
        paragraph = element;
      }
      // The parser's measured-text fact leaves the public paragraph for a side table.
      if (measuredText) measuredTextParagraphs.add(paragraph);
      if (unavailableDrawings.length > 0) {
        unavailableDrawingSidecars.set(
          paragraph,
          Object.freeze(unavailableDrawings),
        );
      }
      return paragraph;
    }
    if (element.type === 'table') {
      if (consumeOwned) {
        element.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
          cell.content = normalizeBody(
            cell.content as BodyElement[], story, storyInstance, [...path, rowIndex, cellIndex],
            'cell',
          ) as typeof cell.content;
        }));
        return element;
      }
      let tableChanged = false;
      const rows = element.rows.map((row, rowIndex) => {
        let rowChanged = false;
        const cells = row.cells.map((cell, cellIndex) => {
          const content = normalizeBody(
            cell.content as BodyElement[], story, storyInstance, [...path, rowIndex, cellIndex],
            'cell',
          );
          if (content === cell.content) return cell;
          rowChanged = true;
          return { ...cell, content: content as typeof cell.content };
        });
        if (!rowChanged) return row;
        tableChanged = true;
        return { ...row, cells };
      });
      return tableChanged ? { ...element, rows } as BodyElement : element;
    }
    if (element.type === 'columnBreak') {
      const wire = element as InternalColumnBreak;
      const line = wire.__leadingLine;
      if (!line) return element;
      if (consumeOwned) delete wire.__leadingLine;
      const columnBreak = consumeOwned ? element : { type: 'columnBreak' as const };
      leadingColumnBreakLines.set(columnBreak, line);
      return columnBreak;
    }
    if (element.type === 'pageBreak') {
      const [pageBreak, line] = detachPageBreakLine(
        element, consumeOwned, doc.settings?.doNotUseHtmlParagraphAutoSpacing === true, autoSpacing,
      );
      return attachPageBreakLine(pageBreak, line);
    }
    if (element.type !== 'sectionBreak') return element;
    const [sectionBreak, breakLine] = detachPageBreakLine(
      element, consumeOwned, doc.settings?.doNotUseHtmlParagraphAutoSpacing === true, autoSpacing,
    );
    element = sectionBreak;
    const elementIndex = path.at(-1) ?? 0;
    let sectionChanged = false;
    const normalizeParts = (
      parts: HeadersFooters | undefined,
      partStory: 'header' | 'footer',
    ): HeadersFooters | undefined => {
      if (!parts) return parts;
      let result = parts;
      for (const kind of ['default', 'first', 'even'] as const) {
        const part = parts[kind];
        if (!part) continue;
        const nextBody = normalizeBody(
          part.body, partStory, `section:${elementIndex}:${kind}`, [],
          partStory === 'header' ? 'header' : 'story',
        );
        if (nextBody === part.body) continue;
        if (result === parts) result = { ...parts };
        result[kind] = { ...part, body: nextBody };
        sectionChanged = true;
      }
      return result;
    };
    const headers = normalizeParts(element.headers, 'header');
    const footers = normalizeParts(element.footers, 'footer');
    if (!sectionChanged) return attachPageBreakLine(element, breakLine);
    return attachPageBreakLine({ ...element, headers, footers }, breakLine);
  };
  const normalizeBody = (
    body: BodyElement[],
    story: SourceRef['story'],
    storyInstance: string,
    prefix: number[] = [],
    flow: AutomaticSpacingFlow = 'story',
  ): BodyElement[] => {
    if (wordCellEdges && flow !== 'cell') collectContextualCellEdges(body, defaultStyleId, contextualCellEdges);
    const flowNeighbourhoods = flow === 'body' ? bodyFlowAutoSpacingNeighbourhoods(body)
      : flow === 'cell' ? cellFlowAutoSpacingNeighbourhoods(body) : undefined;
    const edges = flow === 'header' ? STORY_START_AUTO_SPACING_EDGES : NO_AUTO_SPACING_EDGES;
    const neighbourhoodAt = (elementIndex: number): AutomaticSpacingNeighbourhood | undefined => (
      flowNeighbourhoods
        ? flowNeighbourhoods[elementIndex]
        : automaticSpacingNeighbourhood(body, elementIndex, edges));
    // WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT, decided on the authored siblings
    // before any of them is replaced.
    const joins = body.map((element, elementIndex) => element.type === 'paragraph'
      && (hiddenAnchorParagraphJoinsNext(element, body, elementIndex)
        || (flow === 'body' && (markDrawingsJoin || element.markVanish === true) && sectionMarkDrawingsJoinNext(body, elementIndex, doc.section?.sectionStart))));
    const lastRegularParagraph = flow === 'cell' ? body.reduce((last, element, index) => (
      element.type === 'paragraph' && element.framePr == null ? index : last), -1) : body.length;
    const recordSiblingFacts = (element: BodyElement, elementIndex: number): BodyElement => {
      if (element.type === 'table' && elementIndex > lastRegularParagraph) unanchoredCellTables.add(element);
      if (element.type === 'paragraph') {
        if (joins[elementIndex]) joinsNextParagraphs.add(element);
        else joinsNextParagraphs.delete(element);
      }
      return element;
    };
    if (consumeOwned) {
      for (let elementIndex = 0; elementIndex < body.length; elementIndex += 1) {
        body[elementIndex] = recordSiblingFacts(normalizeElement(
          body[elementIndex]!,
          story,
          storyInstance,
          [...prefix, elementIndex],
          neighbourhoodAt(elementIndex),
        ), elementIndex);
      }
      return body;
    }
    let changed = false;
    const normalized = body.map((element, elementIndex): BodyElement => {
      const next = recordSiblingFacts(normalizeElement(
        element,
        story,
        storyInstance,
        [...prefix, elementIndex],
        neighbourhoodAt(elementIndex),
      ), elementIndex);
      if (next !== element) changed = true;
      return next;
    });
    return changed ? normalized : body;
  };
  const normalizeParts = (
    parts: HeadersFooters | undefined,
    story: 'header' | 'footer',
  ): HeadersFooters => {
    if (!parts) return { default: null, first: null, even: null };
    let result = parts;
    for (const kind of ['default', 'first', 'even'] as const) {
      const part = parts[kind];
      if (!part) continue;
      const body = normalizeBody(part.body, story, kind, [], story === 'header' ? 'header' : 'story');
      if (body === part.body) continue;
      if (result === parts) result = { ...parts };
      result[kind] = { ...part, body };
    }
    return result;
  };
  const body = normalizeBody(doc.body, 'body', 'body', [], 'body');
  const headers = normalizeParts(doc.headers, 'header');
  const footers = normalizeParts(doc.footers, 'footer');
  const normalizeNotes = <T extends { id: string; content: BodyElement[] }>(
    notes: T[] | undefined,
    story: 'footnote' | 'endnote',
  ): T[] | undefined => {
    if (!notes) return notes;
    if (consumeOwned) {
      for (const note of notes) note.content = normalizeBody(note.content, story, note.id);
      return notes;
    }
    let changed = false;
    const normalized = notes.map((note) => {
      const content = normalizeBody(note.content, story, note.id);
      if (content === note.content) return note;
      changed = true;
      return { ...note, content };
    });
    return changed ? normalized : notes;
  };
  const footnotes = normalizeNotes(doc.footnotes, 'footnote');
  const endnotes = normalizeNotes(doc.endnotes, 'endnote');
  const sourcePageObjects = (doc as InternalDocxDocumentModel).__pageObjects;
  let pageObjects = sourcePageObjects;
  if (sourcePageObjects) {
    let pageObjectsChanged = false;
    const normalized = sourcePageObjects.map((object, ordinal) => {
      const objectBody = normalizeBody(object.body, 'header', pageObjectStorySource(ordinal).storyInstance);
      if (objectBody === object.body) return object;
      pageObjectsChanged = true;
      return { ...object, body: objectBody };
    });
    if (pageObjectsChanged) pageObjects = normalized;
  }
  // The §17.2.1 background drawing story normalizes like a header story.
  const sourceBackground = (doc as InternalDocxDocumentModel).__pageBackground as
    | (Record<string, unknown> & { body?: BodyElement[] }) | undefined;
  let pageBackground = sourceBackground;
  if (sourceBackground && Array.isArray(sourceBackground.body)) {
    const backgroundBody = normalizeBody(
      sourceBackground.body, 'header', pageBackgroundStorySource().storyInstance,
    );
    if (backgroundBody !== sourceBackground.body) pageBackground = { ...sourceBackground, body: backgroundBody };
  }
  const changed = body !== doc.body || headers !== doc.headers || footers !== doc.footers
    || footnotes !== doc.footnotes || endnotes !== doc.endnotes || pageObjects !== sourcePageObjects
    || pageBackground !== sourceBackground;
  const document = (changed
    ? { ...doc, body, headers, footers, footnotes, endnotes,
        ...(pageObjects ? { __pageObjects: pageObjects } : {}),
        ...(pageBackground ? { __pageBackground: pageBackground } : {}) }
    : doc) as InternalDocxDocumentModel;
  const sectionPlacementInputs = projectSectionPlacementInputs(document);
  sectionPlacementInputsByDocument.set(document, sectionPlacementInputs);
  setBodySectionPlacementInputs(document.body, document.section, sectionPlacementInputs);
  let bodyLayoutAcquisition: BodyLayoutAcquisitionInput | undefined;
  const acquiredBodyLayout = (): BodyLayoutAcquisitionInput => (
    bodyLayoutAcquisition ??= bodyLayoutAcquisitionInput(document)
  );
  const acquisitionInputs = documentScopedBodyAcquisitionInputProjections(retainedInput);
  return Object.freeze({
    document,
    mathOccurrences: Object.freeze(withEquationRoom(occurrences, document, () => acquiredBodyLayout().sectionIndex)),
    fontFamilyCharsets: Object.freeze({ ...(internalDocumentModel(document).fontFamilyCharsets ?? {}) }),
    get bodyLayoutInput() {
      return projectBodyLayoutInput(acquiredBodyLayout());
    },
    bodyModelGateway: Object.freeze({
      acquisitionInputs,
      get bodySectionIndex() {
        return acquiredBodyLayout().sectionIndex;
      },
      effectiveTablePositioning,
      publicAnchorBridge,
    }),
  });
}

/** Return the stable public model while registering parser-private acquisition
 * sidecars on the returned object identities for same-realm rendering. */
export function normalizeDocxDocumentModel(doc: DocxDocumentModel): DocxDocumentModel {
  return normalizeInternalDocumentModel(doc).document;
}

function internalNumberingInfo(numbering: NumberingInfo): InternalNumberingInfo {
  return numbering as InternalNumberingInfo;
}

function internalParagraph(paragraph: ParagraphLayoutSource): InternalDocParagraph {
  return paragraph as unknown as InternalDocParagraph;
}

function internalDocumentModel(doc: DocxDocumentModel): InternalDocxDocumentModel {
  return doc as InternalDocxDocumentModel;
}

/** One explicit parser-owned projection record composed by the renderer and
 * consumed by parser-independent retained acquisition. Function identities are
 * preserved: this record introduces no compatibility wrappers. */
export const bodyAcquisitionInputProjections = Object.freeze({
  numberingMarkerShapeInput,
  paragraphMarkShapeInput,
  tableFormatInput,
  tableSourceAcquisitionInput,
  effectiveTablePreferredWidthPt,
  tableColumnLayoutInput,
  tableParticipatesInOrdinaryFlow,
  paragraphAcquisitionInput,
}) satisfies BodyAcquisitionInputProjections;

/** The projection another view of the document made of the same source
 * paragraph, by its location in this view. */
export type RetainedParagraphInput = (source: SourceRef) => ParagraphAcquisitionInput | undefined;

/** Whether nothing in the projection of these runs names their location or is
 * consumed by normalization, as anchors, equations, charts, shapes and fields
 * are. */
export function runsProjectWithoutSource(runs: readonly Readonly<{ type: string }>[]): boolean {
  return runs.every(({ type }) => type === 'text' || type === 'break');
}

/** `known` for `paragraph`, unless the paragraph's neighbours or its location
 * enter the projection. The record is a new one, because layout keeps facts
 * about a paragraph's neighbours by its identity; the frozen content is
 * shared. */
function sharedParagraphAcquisitionInput(
  known: ParagraphAcquisitionInput,
  paragraph: ParagraphLayoutSource,
): ParagraphAcquisitionInput | undefined {
  const same = known.complexFieldBoundaries === undefined
    && known.carriedAnchorRuns === undefined
    && known.runs.length === paragraph.runs.length
    && runsProjectWithoutSource(known.runs)
    && known.spaceBefore === paragraph.spaceBefore - (sectionMarkFoldsPt.get(paragraph) ?? 0)
    && known.spaceAfter === paragraph.spaceAfter
    && (known.joinsNextParagraph === true) === joinsNextParagraphs.has(paragraph);
  return same ? Object.freeze({ ...known }) : undefined;
}

/**
 * Parser-fact projections are independent of pagination location, continuation,
 * wrap exclusions, and every other acquisition-time input. Keep their cache on
 * the normalized document gateway so repeated whole-document convergence passes
 * reuse the same immutable snapshot without sharing facts between documents.
 *
 * Paragraph object identity prevents equal-looking hand-built paragraphs from
 * aliasing. The canonical source key keeps source-scoped anchor, field, math,
 * and text-box identities distinct while accepting equivalent SourceRef values.
 */
function documentScopedBodyAcquisitionInputProjections(
  retainedInput?: RetainedParagraphInput,
): BodyAcquisitionInputProjections {
  const paragraphInputs = new WeakMap<
    object,
    Map<string, ParagraphAcquisitionInput>
  >();
  const cachedParagraphAcquisitionInput: BodyAcquisitionInputProjections['paragraphAcquisitionInput'] = (
    paragraph,
    source,
  ) => {
    let bySource = paragraphInputs.get(paragraph);
    if (!bySource) {
      bySource = new Map();
      paragraphInputs.set(paragraph, bySource);
    }
    const key = sourceKey(source);
    const retained = bySource.get(key);
    if (retained) return retained;
    const known = retainedInput?.(source);
    const projected = (known && sharedParagraphAcquisitionInput(known, paragraph))
      ?? paragraphAcquisitionInput(paragraph, source);
    bySource.set(key, projected);
    return projected;
  };
  return Object.freeze({
    ...bodyAcquisitionInputProjections,
    paragraphAcquisitionInput: cachedParagraphAcquisitionInput,
  });
}
