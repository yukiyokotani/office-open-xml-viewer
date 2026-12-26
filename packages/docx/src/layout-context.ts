import {
  paragraphKinsokuDisabled, paragraphOffLineEdges, paragraphOffJapaneseAdmitted, paragraphSpacedKinsokuOff,
} from './layout/kinsoku-off-edges.js';
import { type KinsokuRules } from '@silurus/ooxml-core';
import { EAST_ASIAN_RE } from './layout/text.js';
import type { ParagraphLayoutSource } from './layout/text.js';
import {
  resolveDefaultTabPt,
} from './line-layout.js';
import { jcIsFullyJustified, jcStretchesLastLine } from './bidi-line.js';
import { prepareBodyFrameMetadata } from './layout/frame.js';
import { buildDocxCompatProfile, type DocxCompatProfile, type DocxCompatSettingsInput } from './layout/compat-profile.js';
import {
  wordAuthoredTabReplacesImplicitHangingStop,
  wordContainerAllowsGridRightIndentAdjustment,
  wordGridRightIndentAdjustmentPt,
  wordCjkClosingMarkHang,
  wordOverflowPunctuation,
  type CjkClosingMarkHang,
  type OverflowPunctuation,
  wordTopLinePunctuationInScope,
  wordDocumentKinsoku,
  establishedDocumentKinsoku,
} from './layout/line-compatibility.js';
import type { NumberingMarkerGeometry } from './layout/numbering-marker.js';
import type { SectionFlow, UprightResourceOrientation } from './layout/types.js';
import type {
  BodyElement,
  ColumnGeom,
  DocParagraph,
  DocTable,
  DocxDocumentModel,
  DocxTextRun,
  LineNumbering,
  LineSpacing,
  SectionGeom,
  SectionProps,
  TabStop,
} from './types.js';

export interface DocumentLayoutSettings {
  readonly kinsoku: KinsokuRules;
  readonly hasCustomKinsokuRules?: true;
  /** The established kinsoku resolution of the same settings
   * (`resolveKinsokuRules`, one concatenated custom table), which lays out
   * a paragraph the per-language tables would overflow or cut a Latin word
   * in (WORD_KINSOKU_TABLES library policy, paragraph-measure.ts). */
  readonly establishedKinsoku?: Readonly<{ kinsoku: KinsokuRules; hasCustomKinsokuRules?: true }>;
  /** Positive internal sealed-source capability; never parser/public wire. */
  readonly paragraphOffBodySource?: (paragraph: ParagraphLayoutSource) => boolean;
  readonly defaultTabPt: number;
  readonly characterSpacingControl?: string;
  readonly mathDefJc?: string;
  readonly documentHasEastAsianText: boolean;
  /** ECMA-376 §17.6.5 base pitch from the resolved Normal style. */
  readonly normalStyleFontSizePt: number;
  /** Document compatibility profile (layout/compat-profile.ts). */
  readonly compat: DocxCompatProfile;
}

/** Parser-independent document typography facts projected once at the model
 * boundary. Layout owns only the resolved point value, never the private wire. */
export interface DocumentTypographySettingsInput {
  readonly normalStyleFontSizePt: number;
}

export interface SectionGridContext {
  readonly kind: 'none' | 'lines' | 'linesAndChars' | 'snapToChars';
  readonly linePitchPt: number | null;
  readonly charSpacePt: number | null;
}

export interface SectionLayoutContext {
  readonly geometry: SectionGeom;
  readonly columns: readonly ColumnGeom[];
  readonly columnSeparator: boolean;
  readonly grid: SectionGridContext;
  readonly textDirection: string;
  /** Canonical producer section flow (never authored by OOXML); selects its own
   * frame for the nominal `textDirection`. Absent for every OOXML section. */
  readonly sectionFlow?: SectionFlow;
  /** Internal retention of §17.6.1 section-level column population direction. */
  readonly sectionBidi?: boolean;
  readonly verticalAlignment: string;
  readonly lineNumbering?: LineNumbering;
}

export type StoryKind =
  | 'body'
  | 'header'
  | 'footer'
  | 'footnote'
  | 'endnote'
  | 'textbox';

export type ContainerFrame = { readonly kind: 'tableCell'; readonly nonHorizontalFlow?: true };

/** Story and container are orthogonal. `story` names the WordprocessingML
 * content source; `containers` is the stack of nested layout environments
 * inside it. A table cell is a container within its story, not a `StoryKind`:
 * entering a cell (`enterTableCellStoryContext`) keeps `story` and pushes a
 * `tableCell` frame. */
export interface StoryContext {
  readonly story: StoryKind;
  readonly containers: readonly ContainerFrame[];
  readonly lineNumberingEligible: boolean;
  /** The story is laid out in a quarter-turned (vertical bodyPr) text box. */
  readonly quarterTurned?: boolean;
  /** The story is a horizontal text box inside a quarter-turned frame. */
  readonly withinRotatedFrame?: boolean;
  /** Line metrics of a vertical bodyPr text box. */
  readonly verticalFrameLines?: 'rotated' | 'upright';
  /** The story is the content of a table cell whose §17.4.72 textDirection
   * turns it (WORD_VERTICAL_LINE_CENTRED_BOX frame lines): tbRlV keeps East
   * Asian glyphs upright, tbRl and btLr turn every glyph. */
  readonly verticalCell?: 'rotated' | 'upright';
  /** wordRotatedCellInlinePictureTurn of such a cell. */
  readonly verticalCellPictureTurn?: UprightResourceOrientation;
  /** A text-box story whose outermost host is a header or footer
   * (`word-header-footer-off-line-grid`). */
  readonly headerFooterHosted?: true;
  /**
   * The one admission fact of WORD_JUSTIFICATION_PUNCTUATION_HANG: this story
   * position is one Word was measured in, acquired in its section's own flow:
   * the main body, a header or a footnote (top level), or a table cell of the
   * main body whose authored text direction is horizontal (and so is every
   * enclosing cell's). Only the main body's root story context and the header
   * and footnote story roots carry it; entering a cell keeps it only in the
   * main body and only while the cell is horizontal, an upright physical
   * table in a vertical section drops it, and every other story (footers,
   * endnotes, note separators, turned text boxes) and every fallback
   * context starts without it, keeping the previous (v0.89) overflowPunct
   * behaviour. `'none'` in an unturned text box, which hangs no mark, as a
   * table cell.
   */
  readonly closingMarkHangAdmitted?: true | 'none';
  /** Independent main-body-root provenance. Paragraph measurement applies
   * the mode, axes and content gate in wordInlineDrawingRunLeadingApplies. */
  readonly inlineObjectRunLeadingAdmitted?: true;
  /** The main body story's own flow: its root and the cells of its tables,
   * at any depth. Headers, footers, notes and text-box stories never carry
   * it. Scopes the changed-box split of WORD_PARAGRAPH_BORDER_FLOW_RESERVATION. */
  readonly mainBodyFlow?: true;
}

/** Whether a table cell's authored text direction (§17.4.72) keeps the cell
 * in horizontal flow: omitted or lrTb. Every other value, whether table
 * acquisition rotates the cell or not, is outside the measured class. */
export function tableCellFlowsHorizontally(
  cell: Readonly<{ textDirection?: string | null }>,
): boolean {
  return cell.textDirection == null || cell.textDirection === 'lrTb';
}

/** `cellFlowsHorizontally`: tableCellFlowsHorizontally of the entered cell
 * (and of every enclosing cell the parent context does not already state). */
export function enterTableCellStoryContext(
  parent: StoryContext,
  cellFlowsHorizontally: boolean,
  rotatedCell = false,
): StoryContext {
  return {
    story: parent.story,
    containers: [...parent.containers, rotatedCell
      ? { kind: 'tableCell', nonHorizontalFlow: true } : { kind: 'tableCell' }],
    lineNumberingEligible: false,
    ...(parent.quarterTurned ? { quarterTurned: true } : {}),
    ...(parent.withinRotatedFrame ? { withinRotatedFrame: true } : {}),
    // The text box turns the table as a whole, with the cell's own text
    // direction taking precedence over that projection.
    ...(parent.verticalFrameLines ? { verticalFrameLines: 'rotated' as const } : {}),
    // `word-header-footer-off-line-grid`: a cell of header/footer-hosted
    // content is header/footer content too.
    ...(parent.headerFooterHosted ? { headerFooterHosted: true as const } : {}),
    ...(parent.mainBodyFlow ? { mainBodyFlow: true as const } : {}),
    ...(parent.closingMarkHangAdmitted && parent.story === 'body' && cellFlowsHorizontally
      ? { closingMarkHangAdmitted: true as const } : {}),
  };
}

/** The same story position without the hang admission. */
export function withoutClosingMarkHangAdmission(story: StoryContext): StoryContext {
  if (!story.closingMarkHangAdmitted) return story;
  const { closingMarkHangAdmitted: _admitted, ...rest } = story;
  return rest;
}

export interface LineGridPolicy {
  readonly active: boolean;
  readonly pitchPt: number | null;
  /** The cells hold the line's whole box, whatever its script
   * (LIBREOFFICE_GRID_LINE_CELLS). */
  readonly countsLineBoxes?: true;
  /** The pitch of the page grid the paragraph's text starts on, whether or
   * not its lines snap to it (LIBREOFFICE_PAGE_GRID_START). */
  readonly startPitchPt?: number;
}

export interface CharacterGridPolicy {
  readonly active: boolean;
  /** ECMA-376 §17.6.5 character-grid scope retained from w:docGrid/@w:type. */
  readonly kind: 'linesAndChars' | 'snapToChars' | null;
  /** Full character pitch: Normal-style font size plus w:docGrid/@w:charSpace. */
  readonly pitchPt: number | null;
  readonly deltaPt: number;
  /** The cells fill the text width (WORD_SNAP_TO_CHARS_CELLS_FILL_WIDTH). */
  readonly cellsFillWidth?: true;
}

export interface RightIndentGridPolicy {
  /** Full character pitch (Normal-style size + w:docGrid@w:charSpace delta). */
  readonly pitchPt: number | null;
  /** Effective §17.3.1.1 policy after the paragraph/style switch and the
   * isolated Word table-cell compatibility projection. */
  readonly paragraphAllowsAdjustment: boolean;
}

export interface ParagraphLayoutContext {
  /** Compatibility shape-text fallback and OpenDocument text
   * (LIBREOFFICE_PARAGRAPH_BIDI) lack authoritative WML run-direction
   * provenance. Complete WordprocessingML stories retain their own context. */
  readonly runDirectionUnauthored?: true;
  readonly lineGrid: LineGridPolicy;
  readonly characterGrid: CharacterGridPolicy;
  /** The section defines a document grid (§17.6.5 type lines, linesAndChars
   * or snapToChars), whether or not this paragraph snaps to it. */
  readonly sectionDocumentGrid?: true;
  readonly rightIndentGrid: RightIndentGridPolicy;
  readonly physicalIndentLeftPt: number;
  readonly physicalIndentRightPt: number;
  readonly firstIndentPt: number;
  readonly lineSpacing: LineSpacing | null;
  readonly spaceBeforePt: number;
  readonly spaceAfterPt: number;
  readonly baseRtl: boolean;
  readonly isJustified: boolean;
  readonly stretchLastLine: boolean;
  readonly tabStops: readonly TabStop[];
  readonly hasRuby: boolean;
  readonly hasEastAsianText: boolean;
  readonly kinsoku: KinsokuRules;
  /** Observed bounded cut legality; never paragraph semantics or intrinsic policy. */
  readonly lineEdgeRules?: KinsokuRules;
  /** Document-base rules for a compatibility textbox, never its host OFF toggle. */
  readonly documentKinsoku?: KinsokuRules;
  /** The kinsoku fields this paragraph resolves to under the document's
   * established rules (DocumentLayoutSettings.establishedKinsoku); present
   * when `kinsoku` is a per-language table. {@link establishedParagraphContext}
   * applies them. */
  readonly established?: EstablishedKinsokuFields;
  readonly defaultTabPt: number;
  /** ECMA-376 §17.3.1.21 — omission on the source paragraph resolves true. */
  readonly overflowPunct?: OverflowPunctuation;
  /** WORD_JUSTIFICATION_PUNCTUATION_HANG; absent outside its measured scope. */
  readonly cjkClosingMarkHang?: CjkClosingMarkHang;
  /** The paragraph stands in a table cell or a text box, whose edge clips a
   * mark past the band: where the policy above still hangs one there, the
   * line keeps it inside. */
  readonly clipsHangingMark?: true;
  /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION; absent outside its measured scope. */
  readonly topLinePunct?: true;
  /** ECMA-376 §17.3.1.45 wordWrap; present only when disabled. */
  readonly wordWrap?: false;
  /** The paragraph piece ends at a page or column break of its source paragraph. */
  readonly endsAtHardBreak?: true;
  /** Effective marker geometry acquired with the paragraph context and reused
   * by retained layout instead of shaping the marker a second time. */
  readonly numberingMarkerGeometry?: NumberingMarkerGeometry;
  /** ECMA-376 §22.1.2.30 document-wide display-math justification. */
  readonly mathDefJc?: string;
}

export interface RunLayoutContext {
  readonly characterGrid: CharacterGridPolicy;
}

function paragraphHasRuby(paragraph: ParagraphLayoutSource): boolean {
  return paragraph.runs.some(
    (run) => run.type === 'text' && Boolean((run as DocxTextRun).ruby),
  );
}

function paragraphHasEastAsianText(paragraph: ParagraphLayoutSource): boolean {
  return paragraph.runs.some(
    (run) => run.type === 'text' && EAST_ASIAN_RE.test((run as DocxTextRun).text),
  );
}

export function documentHasEastAsianText(body: readonly BodyElement[]): boolean {
  for (const element of body) {
    if (element.type === 'paragraph') {
      if (paragraphHasEastAsianText(element as DocParagraph)) return true;
      continue;
    }
    if (element.type !== 'table') continue;
    for (const row of (element as DocTable).rows) {
      for (const cell of row.cells) {
        if (documentHasEastAsianText(cell.content)) return true;
      }
    }
  }
  return false;
}

export function resolveDocumentLayoutSettings(
  document: DocxDocumentModel,
  typography: DocumentTypographySettingsInput = { normalStyleFontSizePt: 10 },
): DocumentLayoutSettings {
  // This document-level resolver is the session boundary shared by production
  // and direct layout callers. Preparing source/frame adjacency here keeps
  // the frozen pagination kernel free of migration setup and caller preconditions.
  const compat = buildDocxCompatProfile(document.settings as DocxCompatSettingsInput | undefined);
  prepareBodyFrameMetadata(document.body, compat);
  return {
    ...wordDocumentKinsoku(document.settings),
    establishedKinsoku: establishedDocumentKinsoku(document.settings),
    defaultTabPt: resolveDefaultTabPt(document.settings),
    characterSpacingControl: document.settings?.characterSpacingControl,
    mathDefJc: document.settings?.mathDefJc,
    documentHasEastAsianText: documentHasEastAsianText(document.body),
    normalStyleFontSizePt: typography.normalStyleFontSizePt,
    compat,
  };
}

export function computeSectionColumns(section: SectionProps): ColumnGeom[] {
  const contentWidthPt = section.pageWidth - section.marginLeft - section.marginRight;
  const columns = section.columns;
  if (!columns || columns.count <= 1) {
    return [{ xPt: section.marginLeft, wPt: Math.max(1, contentWidthPt) }];
  }

  if (!columns.equalWidth && columns.cols.length > 0) {
    const result: ColumnGeom[] = [];
    let xPt = section.marginLeft;
    for (const column of columns.cols) {
      result.push({ xPt, wPt: Math.max(1, column.widthPt) });
      xPt += column.widthPt + column.spacePt;
    }
    return result;
  }

  const widthPt = Math.max(
    1,
    (contentWidthPt - (columns.count - 1) * columns.spacePt) / columns.count,
  );
  return Array.from({ length: columns.count }, (_, index) => ({
    xPt: section.marginLeft + index * (widthPt + columns.spacePt),
    wPt: widthPt,
  }));
}

function normalizeGridKind(type: string | null | undefined): SectionGridContext['kind'] {
  switch (type) {
    case 'lines':
    case 'linesAndChars':
    case 'snapToChars':
      return type;
    default:
      return 'none';
  }
}

/** `hangMeasured`: a hang is measured without a document grid, and in the
 * bounded Japanese paragraph-OFF class (w2144-kinoff controls) on one too.
 * A policy that hangs nothing holds on a grid. */
function withCjkClosingMarkHang(
  policy: CjkClosingMarkHang | undefined, hangMeasured: boolean,
): { cjkClosingMarkHang?: CjkClosingMarkHang } {
  return policy === undefined || (policy !== 'none' && !hangMeasured) ? {} : { cjkClosingMarkHang: policy };
}

/** A paragraph context outside the measured class of
 * WORD_JUSTIFICATION_PUNCTUATION_HANG (a compatibility text-box paragraph,
 * or a cell paragraph whose cell leaves the class). */
export function withoutCjkClosingMarkHang(
  context: ParagraphLayoutContext,
): ParagraphLayoutContext {
  if (context.cjkClosingMarkHang === undefined && context.established?.cjkClosingMarkHang === undefined) return context;
  return mapKinsokuRuleFields(context, ({ cjkClosingMarkHang: _policy, ...fields }) => fields);
}

function isSectionLineGrid(kind: SectionGridContext['kind']): boolean {
  return kind === 'lines' || kind === 'linesAndChars' || kind === 'snapToChars';
}

function isSectionCharacterGrid(kind: SectionGridContext['kind']): boolean {
  return kind === 'linesAndChars' || kind === 'snapToChars';
}

export function resolveSectionLayoutContext(
  _settings: DocumentLayoutSettings,
  section: SectionProps,
  sectionFlow?: SectionFlow,
): SectionLayoutContext {
  return {
    geometry: {
      pageWidth: section.pageWidth,
      pageHeight: section.pageHeight,
      marginTop: section.marginTop,
      marginRight: section.marginRight,
      marginBottom: section.marginBottom,
      marginLeft: section.marginLeft,
      headerDistance: section.headerDistance,
      footerDistance: section.footerDistance,
    },
    columns: computeSectionColumns(section),
    columnSeparator: section.columns?.sep === true,
    grid: {
      kind: normalizeGridKind(section.docGridType),
      linePitchPt: section.docGridLinePitch ?? null,
      charSpacePt:
        section.docGridCharSpace == null ? null : section.docGridCharSpace / 4096,
    },
    textDirection: section.textDirection ?? 'lrTb',
    ...(sectionFlow ? { sectionFlow } : {}),
    sectionBidi: false,
    verticalAlignment: section.vAlign ?? 'top',
    lineNumbering: section.lineNumbering ?? undefined,
  };
}

function hasTableCellContainer(story: StoryContext): boolean {
  return story.containers.some((container) => container.kind === 'tableCell');
}

/** The kinsoku-dependent fields of a {@link ParagraphLayoutContext}. */
export interface EstablishedKinsokuFields {
  readonly kinsoku: KinsokuRules;
  readonly lineEdgeRules?: KinsokuRules;
  readonly documentKinsoku?: KinsokuRules;
  readonly cjkClosingMarkHang?: CjkClosingMarkHang;
}

/** A derived paragraph context's kinsoku fields: `transform` applied to the
 * primary fields and, alike, to the established ones, so the fallback to
 * the established rules (WORD_KINSOKU_TABLES library policy) describes the
 * same derived paragraph as the primary rules do. Every derivation that
 * changes a kinsoku field goes through here. */
export function mapKinsokuRuleFields(
  context: ParagraphLayoutContext,
  transform: (fields: EstablishedKinsokuFields) => EstablishedKinsokuFields,
): ParagraphLayoutContext {
  const { lineEdgeRules, documentKinsoku, cjkClosingMarkHang, established, ...rest } = context;
  return {
    ...rest,
    ...transform(kinsokuRuleFields(context)),
    ...(established === undefined ? {} : { established: transform(established) }),
  };
}

function kinsokuRuleFields(from: Pick<ParagraphLayoutContext,
  'kinsoku' | 'lineEdgeRules' | 'documentKinsoku' | 'cjkClosingMarkHang'>): EstablishedKinsokuFields {
  return {
    kinsoku: from.kinsoku,
    ...(from.lineEdgeRules ? { lineEdgeRules: from.lineEdgeRules } : {}),
    ...(from.documentKinsoku ? { documentKinsoku: from.documentKinsoku } : {}),
    ...(from.cjkClosingMarkHang ? { cjkClosingMarkHang: from.cjkClosingMarkHang } : {}),
  };
}

/** The context a paragraph has under the document's established kinsoku
 * rules: WORD_KINSOKU_TABLES library policy, which lays out a paragraph the
 * per-language tables would overflow or cut a Latin word in with those
 * rules (paragraph-measure.ts). */
export function establishedParagraphContext(context: ParagraphLayoutContext): ParagraphLayoutContext {
  const {
    established, lineEdgeRules: _lineEdgeRules, documentKinsoku: _documentKinsoku,
    cjkClosingMarkHang: _cjkClosingMarkHang, ...rest
  } = context;
  return established === undefined ? context : { ...rest, ...established };
}

export function resolveParagraphLayoutContext(
  settings: DocumentLayoutSettings,
  section: SectionLayoutContext,
  story: StoryContext,
  paragraph: ParagraphLayoutSource,
): ParagraphLayoutContext {
  const context = resolveParagraphLayoutContextFor(settings, section, story, paragraph);
  const { establishedKinsoku, ...documentSettings } = settings;
  if (establishedKinsoku === undefined || context.kinsoku.spacedLineStartForbidden === undefined) return context;
  const { hasCustomKinsokuRules: _hasCustom, ...withoutCustom } = documentSettings;
  const establishedSettings: DocumentLayoutSettings = { ...withoutCustom, ...establishedKinsoku };
  const offAdmitted = paragraphOffJapaneseAdmitted(settings, section, story, paragraph);
  // Only the paragraph-off admission reads the custom-table fact; when it
  // agrees, the other fields follow from the rules alone (the established
  // rules carry no spaced sets, so the spaced-off view is the rules).
  const pick = kinsokuRuleFields;
  if (paragraphOffJapaneseAdmitted(establishedSettings, section, story, paragraph) !== offAdmitted) {
    return { ...context, established: pick(resolveParagraphLayoutContextFor(establishedSettings, section, story, paragraph)) };
  }
  const established = establishedKinsoku.kinsoku;
  return {
    ...context,
    established: pick({
      ...context,
      kinsoku: offAdmitted ? paragraphKinsokuDisabled(established) : established,
      ...(offAdmitted ? { documentKinsoku: established } : { documentKinsoku: undefined }),
      lineEdgeRules: paragraphOffLineEdges(establishedSettings, paragraph, offAdmitted),
    }),
  };
}

/** LIBREOFFICE_PAGE_GRID_START: the pitch of the page grid that paragraphs and
 * tables of the body start on, where the section has one. */
export function pageGridStartPitchPt(
  section: Pick<SectionLayoutContext, 'grid' | 'textDirection'>,
  compat: Pick<DocxCompatProfile, 'gridCountsLineBoxes'>,
): number | undefined {
  const pitchPt = section.grid.linePitchPt;
  return compat.gridCountsLineBoxes && section.textDirection === 'lrTb'
    && isSectionLineGrid(section.grid.kind) && pitchPt != null && pitchPt > 0 ? pitchPt : undefined;
}

function resolveParagraphLayoutContextFor(
  settings: DocumentLayoutSettings,
  section: SectionLayoutContext,
  story: StoryContext,
  paragraph: ParagraphLayoutSource,
): ParagraphLayoutContext {
  const paragraphLineGrid =
    isSectionLineGrid(section.grid.kind)
    && section.grid.linePitchPt != null
    && section.grid.linePitchPt > 0
    && paragraph.snapToGrid !== false
    && paragraph.lineSpacing?.rule !== 'exact'
    && (!hasTableCellContainer(story) || settings.compat.adjustLineHeightInTable);
  // `word-header-footer-off-line-grid`: every paragraph of a header or footer
  // story (top level, framed, in table cells) and of the text boxes it hosts
  // keeps its own line height and its characters' own advances.
  const headerFooterContent = story.story === 'header' || story.story === 'footer'
    || story.headerFooterHosted === true;
  // LIBREOFFICE_GRID_LINE_CELLS, LIBREOFFICE_PAGE_GRID_START: the grid of the page's body alone.
  const wholeLineGrid = settings.compat.gridCountsLineBoxes;
  const lineGridActive = paragraphLineGrid && !headerFooterContent && (!wholeLineGrid || story.mainBodyFlow === true);
  const startPitchPt = story.mainBodyFlow === true && paragraph.snapToGrid !== false
    ? pageGridStartPitchPt(section, settings.compat) : undefined;
  const characterGridActive = isSectionCharacterGrid(section.grid.kind) && !headerFooterContent;
  const baseRtl = paragraph.bidi === true;
  const paragraphOffAdmitted = paragraphOffJapaneseAdmitted(settings, section, story, paragraph);
  const insideTableCell = hasTableCellContainer(story);
  const characterPitchPt = characterGridActive
    ? settings.normalStyleFontSizePt + (section.grid.charSpacePt ?? 0)
    : null;
  const rightIndentPitchPt = characterGridActive && section.grid.kind === 'linesAndChars'
    // WORD_GRID_RIGHT_INDENT_PITCH_ALIGNMENT
    && settings.compat.gridRightIndentPitchAlignment
    ? characterPitchPt
    : null;

  // ECMA-376 §17.9.28 (`<w:suff>`, default "tab") + §17.3.1.6 (`<w:ind>` is logical
  // under `<w:bidi>`): a suff=tab numbering marker with a HANGING first-line indent
  // advances the first-line body to the indentLeft tab stop, so the first line's
  // effective indent is 0 — the marker occupies the hanging margin, mirrored to the
  // physical-right start edge in an RTL paragraph. The PAINT pass positions the RTL
  // suff=tab body with that marker-aware indent (renderer.ts `markerUsesBodyOffset` →
  // `numBodyOffset`, which is 0 whenever the marker fits the hanging indent), so the
  // MEASURE/paginate pass must use the same effective first-line width or the two
  // disagree on line count for a paragraph split across pages (the paginator's
  // `lineSlice` indices would then reference a different partition). Align them for
  // the RTL hanging suff=tab case here.
  //
  // Scope matches the paint gate exactly: RTL only, suff=tab only, and a genuine
  // hanging indent (`indentFirst < 0`). LTR keeps raw `indentFirst` (byte-identical
  // pagination; its long-standing measure/paint marker approximation is untouched);
  // a non-hanging or suff=space/nothing marker also keeps raw `indentFirst`, staying
  // consistent with paint. numBodyOffset needs marker font metrics (only resolved in
  // the renderer), so the rare suff=tab marker-OVERRUN sub-case — where a marker
  // wider than the hanging indent advances the body PAST the tab stop (§17.3.1.37) —
  // keeps a small bounded residual here; 0 still matches the common case exactly and
  // is far closer than the raw −hanging it replaces.
  const numbering = paragraph.numbering;
  const hasNumberingMarker =
    numbering != null && (numbering.text !== '' || numbering.picBulletImagePath != null);
  const rtlHangingSuffTabMarker =
    baseRtl
    && hasNumberingMarker
    && (numbering!.suff || 'tab') === 'tab'
    && paragraph.indentFirst < 0;

  return {
    ...(settings.compat.runDirectionUnauthored ? { runDirectionUnauthored: true as const } : {}),
    lineGrid: {
      active: lineGridActive,
      pitchPt: lineGridActive ? section.grid.linePitchPt : null,
      ...(lineGridActive && wholeLineGrid && section.textDirection === 'lrTb'
        ? { countsLineBoxes: true as const } : {}),
      ...(startPitchPt === undefined ? {} : { startPitchPt }),
    },
    ...(isSectionLineGrid(section.grid.kind) ? { sectionDocumentGrid: true as const } : {}),
    characterGrid: {
      active: characterGridActive,
      kind: characterGridActive
        ? section.grid.kind as 'linesAndChars' | 'snapToChars'
        : null,
      deltaPt: characterGridActive ? section.grid.charSpacePt ?? 0 : 0,
      pitchPt: characterPitchPt != null && characterPitchPt > 0
        ? characterPitchPt
        : null,
      ...(section.grid.kind === 'snapToChars' && !baseRtl
        && (settings.compat.snapToCharsCellsFillWidth || (story.story === 'textbox'
          && story.containers.length === 0 && !story.quarterTurned && !story.withinRotatedFrame))
        ? { cellsFillWidth: true as const } : {}),
    },
    rightIndentGrid: {
      pitchPt: rightIndentPitchPt != null && rightIndentPitchPt > 0
        ? rightIndentPitchPt
        : null,
      paragraphAllowsAdjustment: paragraph.adjustRightInd !== false
        && wordContainerAllowsGridRightIndentAdjustment(insideTableCell),
    },
    physicalIndentLeftPt: baseRtl ? paragraph.indentRight : paragraph.indentLeft,
    physicalIndentRightPt: baseRtl ? paragraph.indentLeft : paragraph.indentRight,
    // WORD_INLINE_BREAK_CONTINUATION: the piece's first line is no first line.
    firstIndentPt: rtlHangingSuffTabMarker || paragraph.continuesParagraph === true ? 0 : paragraph.indentFirst,
    lineSpacing: paragraph.lineSpacing,
    spaceBeforePt: paragraph.spaceBefore,
    spaceAfterPt: paragraph.spaceAfter,
    baseRtl,
    isJustified: jcIsFullyJustified(paragraph.alignment),
    stretchLastLine: jcStretchesLastLine(paragraph.alignment),
    tabStops: effectiveParagraphTabStops(paragraph),
    hasRuby: paragraphHasRuby(paragraph),
    hasEastAsianText: paragraphHasEastAsianText(paragraph),
    // ECMA-376 §17.3.1.16 off: WORD_KINSOKU_TABLES applies no table at a
    // space in the paragraph; the per-character tables stay outside the
    // bounded paragraph-off class (#2079). A right-to-left paragraph keeps
    // breaking at every space too: the tables were measured on left-to-right
    // paragraphs only.
    kinsoku: paragraphOffAdmitted ? paragraphKinsokuDisabled(settings.kinsoku)
      : paragraph.kinsoku === false || baseRtl ? paragraphSpacedKinsokuOff(settings.kinsoku) : settings.kinsoku,
    ...(paragraphOffAdmitted ? { documentKinsoku: settings.kinsoku } : {}),
    ...withParagraphOffLineEdges(paragraphOffLineEdges(settings, paragraph, paragraphOffAdmitted)),
    defaultTabPt: settings.defaultTabPt,
    // word-latin-line-end-marks-mode15, in the class its controls cover: the
    // one below without the paragraph-OFF extension, in the main body only
    // (headers and footnotes are not measured for the Latin marks).
    overflowPunct: wordOverflowPunctuation(
      paragraph.overflowPunct !== false,
      paragraph.alignment,
      story.closingMarkHangAdmitted === true
        && story.story === 'body'
        && paragraph.framePr == null
        && !baseRtl
        && section.textDirection === 'lrTb'
        && section.sectionFlow === undefined
        && !isSectionLineGrid(section.grid.kind) && !characterGridActive,
      insideTableCell,
      settings.compat.latinLineEndMarksInside,
    ),
    // word-justification-punctuation-hang, admitted only for the measured
    // class: an ordinary (non-frame), left-to-right paragraph of an admitted
    // story position (StoryContext.closingMarkHangAdmitted) in a horizontal
    // section, with overflowPunct on and a measured alignment. A table cell
    // and a text box never hang the mark.
    ...withCjkClosingMarkHang(wordCjkClosingMarkHang(
      paragraph.alignment,
      story.closingMarkHangAdmitted !== undefined
        && paragraph.framePr == null
        && paragraph.overflowPunct !== false
        && !baseRtl
        && section.textDirection === 'lrTb'
        && section.sectionFlow === undefined,
      insideTableCell || story.closingMarkHangAdmitted === 'none',
      // The retained paragraph fact only admits the ON hanging extension.
      // Paragraph-OFF edge policy is resolved independently above.
      paragraph.kinsoku === false,
      settings.compat.cjkClosingMarkHangProfile,
      settings.kinsoku.enabled,
      paragraphOffAdmitted,
      // Off the grid, a header has no last cell for the mark to stand behind.
      characterGridActive && section.grid.kind === 'snapToChars',
    ), (!isSectionLineGrid(section.grid.kind) && !characterGridActive)
      || (characterGridActive && section.grid.kind === 'snapToChars' && settings.compat.cjkClosingMarkHangProfile === 'mode15')
      || (paragraphOffAdmitted && paragraph.kinsoku === false)),
    ...(paragraph.topLinePunct === true && wordTopLinePunctuationInScope({
      story: story.story,
      headerFooter: story.headerFooterHosted === true,
      framed: paragraph.framePr != null,
      rtl: baseRtl,
      horizontal: section.textDirection === 'lrTb' && section.sectionFlow === undefined
        && story.quarterTurned !== true && story.withinRotatedFrame !== true && story.verticalCell === undefined
        && !story.containers.some((container) => container.nonHorizontalFlow),
      grid: section.grid.kind,
      positionalTabs: paragraph.runs.some((run) => run.type === 'ptab'),
      fields: (paragraph.complexFieldBoundaries?.length ?? 0) > 0
        || paragraph.runs.some((run) => run.type === 'field'),
      sourceExcluded: paragraph.__topLinePunctSourceExcluded === true,
      kashida: paragraph.alignment === 'lowKashida' || paragraph.alignment === 'mediumKashida'
        || paragraph.alignment === 'highKashida',
    }) ? { topLinePunct: true as const } : {}),
    ...(insideTableCell || story.story === 'textbox' ? { clipsHangingMark: true as const } : {}),
    ...(paragraph.wordWrap === false ? { wordWrap: false as const } : {}),
    ...(paragraph.endsAtHardBreak === true ? { endsAtHardBreak: true as const } : {}),
    mathDefJc: settings.mathDefJc,
  };
}

/** ECMA-376 §17.3.1.38: a hanging indent always contributes an implicit
 * leading custom tab at the logical paragraph indent. Keep a bar at the same
 * coordinate as a separate drawing rule: §17.18.84 says it is not a stop. */
export function effectiveParagraphTabStops(
  paragraph: Pick<ParagraphLayoutSource, 'indentLeft' | 'indentFirst' | 'tabStops'>,
): readonly TabStop[] {
  // A producer whose format has no implicit hanging-indent stop (the
  // OpenDocument reader's list paragraphs) marks the paragraph privately.
  const noImplicit = (paragraph as { readonly __noHangingIndentTab?: boolean })
    .__noHangingIndentTab === true;
  const authored = paragraph.tabStops
    .filter((stop) => stop.alignment !== 'clear')
    .map((stop) => ({ ...stop }));
  const implicitPosition = paragraph.indentLeft;
  const authoredReplacesImplicit = authored.some((stop) => (
    stop.pos === implicitPosition
      && wordAuthoredTabReplacesImplicitHangingStop(stop.alignment)
  ));
  const effective = paragraph.indentFirst < 0 && !authoredReplacesImplicit && !noImplicit
    ? [{ pos: implicitPosition, alignment: 'left', leader: 'none' } as TabStop, ...authored]
    : authored;
  return effective.sort((left, right) => left.pos - right.pos);
}

/** Resolve the registered §17.3.1.1 character-pitch alignment after container
 * eligibility and grid-kind scoping have been projected into the context. */
export function paragraphGridRightAdjustmentPt(
  context: Pick<ParagraphLayoutContext, 'rightIndentGrid'>,
  availableWidthPt: number,
): number {
  const { pitchPt, paragraphAllowsAdjustment } = context.rightIndentGrid;
  if (!paragraphAllowsAdjustment || pitchPt == null) return 0;
  return wordGridRightIndentAdjustmentPt(availableWidthPt, pitchPt);
}

export function resolveRunLayoutContext(
  paragraph: ParagraphLayoutContext,
  run: DocxTextRun,
): RunLayoutContext {
  const active = paragraph.characterGrid.active && run.snapToGrid !== false;
  return {
    characterGrid: {
      active,
      kind: active ? paragraph.characterGrid.kind : null,
      pitchPt: active ? paragraph.characterGrid.pitchPt : null,
      deltaPt: active ? paragraph.characterGrid.deltaPt : 0,
    },
  };
}

function withParagraphOffLineEdges(rules: KinsokuRules | undefined): { lineEdgeRules?: KinsokuRules } {
  return rules ? { lineEdgeRules: rules } : {};
}
