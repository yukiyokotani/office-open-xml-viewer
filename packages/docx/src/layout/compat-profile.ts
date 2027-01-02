import { wordKinsokuLanguage } from '@silurus/ooxml-core';
import type { DocSettings } from '../types.js';

/** How a page shows and reserves a header or footer story
 * (`word-header-footer-displayed-extent`). */
export type HeaderFooterDisplayedExtentMode = 'whole-story' | 'mode15' | 'pre-mode15';

/** Dashes that break words (word-dash-line-breaks). */
export type DashLineBreaks = 'all' | 'en-dash' | 'none' | 'uax14';

/** Where bordered neighbours with other left or right edges do not join. */
export type ParagraphBoxSplit = boolean | 'every-border';

/** The split in the main body, or in a detached story (header, footer, note,
 * text box), which only `'every-border'` reaches. */
export function paragraphBoxSplit(
  compat: Readonly<{ paragraphBorderBoxSplitsOnEdgeChange: ParagraphBoxSplit }>,
  mainBody: boolean,
): ParagraphBoxSplit {
  const split = compat.paragraphBorderBoxSplitsOnEdgeChange;
  return split === 'every-border' ? split : mainBody && split;
}

/**
 * Document-level compatibility profile.
 *
 * Every document-level input of a compatibility rule (`w:compat` flags,
 * `w:compatSetting` compatibilityMode, producer layout settings) is resolved
 * here exactly once per document model into a named, immutable fact. Layout
 * sites read these facts and never re-derive them from the raw settings, so
 * this file is the single audit point for which compatibility mode or flag
 * selects which rule. A rule's description, evidence and any per-region or
 * per-paragraph condition stay with its declaration (`*-compatibility.ts`).
 *
 * Each field carries `@compatRule <rule-id>` for every rule whose document
 * gate it is, or `@compatSetting ECMA-376 [Part N ]§x.y` for a normative flag
 * that layout reads directly. scripts/check-docx-compatibility-evidence.mjs
 * rejects a field without one, and a `@compatRule` that names no declared
 * rule.
 *
 * The profile is plain frozen data (booleans and small closed string
 * unions), so it may be carried inside snapshotted layout inputs. It is
 * internal: it is not part of the public model or options. Layout code never
 * compares compatibilityMode values outside this file.
 */
export interface DocxCompatProfile {
  /**
   * Compatibility mode 15 flows one page-wide footnote area through the
   * columns of a multi-column region.
   * @compatRule word-page-wide-footnote-area
   */
  readonly pageWideFootnoteArea: boolean;
  /**
   * Compatibility mode 15 leaves an atLeast row on the page where its minimum
   * height fits beside the start of its footnote.
   * @compatRule word-row-footnote-start
   */
  readonly rowStaysAboveFootnoteStart: boolean;
  /**
   * Compatibility mode 15 balances the final body columns and flows
   * document-end notes through the section columns.
   * @compatRule word-page-wide-endnote-area
   */
  readonly pageWideEndnoteArea: boolean;
  /**
   * Authored compatibility modes below 15, or a producer that lays notes out
   * per column, give each column of a multi-column region its own note band.
   * @compatRule word-per-column-footnote-bands
   */
  readonly perColumnFootnoteBands: boolean;
  /** word-header-footer-displayed-extent: a page shows only the leading
   * header and footer lines within a share of its height. Compatibility mode
   * 15 (and any later mode) shows 40% and reserves the whole story for the
   * body (`mode15`); an earlier or omitted mode shows 50% and reserves only
   * the shown lines (`pre-mode15`). Word only: a producer setting
   * (`__wholeHeaderFooterStories`, the OpenDocument reader) shows and
   * reserves every story whole (`whole-story`).
   * @compatRule word-header-footer-displayed-extent */
  readonly headerFooterDisplayedExtent: HeaderFooterDisplayedExtentMode;
  /** The text of a header or footer flows around a positioned table (§17.4.57)
   * of that story in compatibility mode 15 (and any later mode); an earlier or
   * omitted mode lays it out as if the table were not there. A producer that
   * shows stories whole (`__wholeHeaderFooterStories`) keeps the text clear.
   * It also selects how flow tables and footnotes of the body avoid it.
   * @compatRule word-header-footer-positioned-table
   * @compatRule word-body-table-at-story-table */
  readonly headerFooterTextWrapsTables: boolean;
  /** The drawings of a header that its own text is laid out over, as if they
   * were not there: none from compatibility mode 15 on, and all before it
   * (`before-mode15`, which holds for a footer too) and for a producer that shows stories whole (`every`,
   * `__wholeHeaderFooterStories`). `before-mode15` keeps what it does with
   * other full-width exclusions of the header.
   * @compatRule word-header-anchor-wrap */
  readonly headerTextOverDrawings: 'none' | 'before-mode15' | 'every';
  /** An earlier or omitted compatibility mode of a Word source (not a
   * producer that shows stories whole) places a body table row that starts a
   * page whose interval a header or footer narrows whole past the band.
   * @compatRule word-story-narrowed-band-row-first-unit */
  readonly storyNarrowedBandRowFirstUnit: boolean;
  /** A cantSplit row of automatic or atLeast height that no page band
   * holds: compatibility mode 15 (and any later mode) fragments it as a row
   * without cantSplit (`continue`); an earlier or omitted mode places it
   * whole, once, past the band end (`whole`). Under the producer setting
   * `__plainTableRowPagination` it is fragmented too.
   * @compatRule word-over-page-cant-split-clip
   * @compatRule libreoffice-kept-row-over-page */
  readonly overBandCantSplitRow: 'continue' | 'whole';
  /** A leading header row that no page holds starts on a fresh page as a
   * cantSplit row does; under the producer setting
   * `__plainTableRowPagination` it is cut where it stands.
   * @compatRule word-header-row-kept-whole
   * @compatRule libreoffice-kept-row-over-page */
  readonly overBandHeaderRowMoves: boolean;
  /** When the header rows of a continued table (§17.4.49) are repeated on a
   * page: compatibility mode 15 (and any later mode) repeats them only when
   * the next unit of the table fits below them (`next-unit`). An omitted
   * mode keeps a whole row below a band-filling header (`whole-row`).
   * Earlier modes repeat them whenever they fit the band themselves
   * (`header-rows`), as does a model under the producer setting
   * `__plainTableRowPagination`.
   * @compatRule word-repeated-header-row-admission */
  readonly repeatedHeaderRowAdmission: 'next-unit' | 'header-rows' | 'whole-row';
  /** Rows kept together (§17.3.1.15) that do not fit below the paragraph kept
   * with their table go to the next page without it, and rows that no column
   * holds leave the other columns of their pages empty: compatibility mode 15
   * (and any later mode). Earlier modes cut them below it, and use them.
   * @compatRule word-keep-next-row */
  readonly keptRowsLeaveHeading: boolean;
  /** Compatibility mode 15, and a producer whose drop caps are letters of
   * their paragraph (`__plainTableRowPagination`): a drop cap follows its
   * paragraph to the next column or page.
   * @compatRule word-drop-cap-moves-with-paragraph */
  readonly dropCapMovesWithParagraph: boolean;
  /** Where a page may end within a paragraph kept with the next
   * (§17.3.1.15): where the paragraph itself does not fit (`overflow`), and
   * in compatibility mode 15 (and any later mode) also before the last lines
   * of one that fits above a next paragraph that does not (`last-lines`). A
   * model under the producer setting `__plainTableRowPagination` moves the
   * paragraph whole (`none`).
   * @compatRule word-keep-next-split */
  readonly keepNextSplit: 'last-lines' | 'overflow' | 'none';
  /** A row of exact height (§17.4.80) that the band it is offered does not
   * hold is one unit, never cut between its lines: compatibility mode 15
   * (and any later mode) places it whole at a band start and paints it
   * unclipped past the band (`unclipped`); an earlier or omitted mode clips
   * it at the band end there, except an outermost-table row below repeated
   * header rows, which is painted unclipped (`band-clip`). A model under the
   * producer setting `__plainTableRowPagination` keeps the row pagination it
   * had before the rule (`plain`).
   * @compatRule word-over-band-exact-row */
  readonly overBandExactRow: 'unclipped' | 'band-clip' | 'plain';
  /** A row whose next cell unit (a line, a nested-table unit) no fresh band
   * holds, on a band no fresh page enlarges: compatibility mode 15
   * retains that unit alone, painted unclipped past the band, charging the
   * band only, and the next unit starts the next page (`unclipped`). An
   * omitted mode (whose placement is left to a follow-up), any other authored
   * mode (11, 12, 14, unmeasured) and a model under the producer setting
   * `__plainTableRowPagination` keep the band-end clip of
   * library-over-page-table-cell-unit-clip (`clip`).
   * @compatRule word-over-band-cell-unit */
  readonly overBandCellUnit: 'unclipped' | 'clip';
  /** The header rows (§17.4.49) of a table nested in a table cell: Word
   * lays them out once, as ordinary rows of the nested table, in every
   * compatibility mode (`once`). A model under the producer setting
   * `__plainTableRowPagination` repeats them as those of any table
   * (`repeat`; OpenDocument 1.3 part 3 §9.1.7 repeats the header rows of a
   * table that does not fit a page and excepts no nested table).
   * @compatRule word-nested-table-header-rows-once */
  readonly nestedTableHeaderRows: 'once' | 'repeat';
  /** A page- or margin-anchored floating table that does not fit between its
   * place and the bottom margin is cut there under the producer setting
   * `__plainTableRowPagination`, as a text-anchored one is; without it the
   * table goes to the next page (`word-page-anchored-table-text-area-move`).
   * With `__pageTablesPassMargin` one placed from the page passes that margin
   * (`page`).
   * @compatRule libreoffice-breaking-frame */
  readonly pageAnchoredTableCut: 'none' | 'margin' | 'page';
  /** Whether the text of a rotated table cell can make its row taller and
   * its AutoFit column wider. In Word it cannot (compatibility modes 14 and
   * 15 measured); mode 11 is unmeasured, and the
   * producer setting `__plainTableRowPagination` fits the row to the text.
   * @compatRule word-rotated-cell-auto-row-height
   * @compatRule word-rotated-cell-auto-fit-width */
  readonly rotatedTextSizesTable: boolean;
  /** The minimum of an atLeast row (§17.4.80) lies inside its cell margins.
   * A model under the producer setting `__plainTableRowPagination` gives the
   * whole height of the row, and once for all parts of a row that is cut
   * (TableRowLayoutInput.minimumOfWholeRow).
   * @compatRule word-at-least-row-height-cell-margins */
  readonly rowMinimumInsideCellMargins: boolean;
  /** Word's page ends beside footnotes: widow control in the paragraphs of a
   * footnote. Not a model under the producer setting
   * `__plainTableRowPagination`.
   * @compatRule word-footnote-paragraph-widow-control */
  readonly wordFootnotePageEnds: boolean;
  /** Above footnotes the space after a paragraph (§17.3.1.33) must fit the
   * page: where the page has any footnote (`page`), or only where the
   * paragraph's last lines refer to one (`own`). Not a model under the producer setting
   * `__plainTableRowPagination` (`none`).
   * @compatRule word-space-after-above-footnotes */
  readonly spaceAfterAboveFootnotes: 'page' | 'own' | 'none';
  /** Whether the footnotes that a line refers to behind one that ends the page
   * start on a later page; otherwise the line moves to the next page. Not a
   * model under the producer setting `__plainTableRowPagination`.
   * @compatRule word-footnotes-of-line-wait */
  readonly footnotesOfLineWait: boolean;
  /** The fields of a header row (§17.4.49) repeated on a later page: Word
   * shows the results of the row's first occurrence in every compatibility
   * mode (`first-occurrence`). A model under the producer setting
   * `__plainTableRowPagination` evaluates them on each page (`each-page`;
   * OpenDocument 1.3 part 3 §9.1.7 and §7.3.4 state no copy).
   * @compatRule word-repeated-header-row-field-copy */
  readonly repeatedHeaderRowFields: 'first-occurrence' | 'each-page';
  /**
   * Compatibility mode 15 keeps the section after a continuous break on a
   * page that already holds footnotes, independent of footnoteLayoutLikeWW8.
   * @compatRule word-continuous-section-footnote-page
   */
  readonly continuousSectionKeepsFootnotePage: boolean;
  /**
   * `w:compat/w:footnoteLayoutLikeWW8` was authored true.
   * @compatSetting ECMA-376 Part 4 §14.8.3.20
   */
  readonly footnoteLayoutLikeWW8: boolean;
  /**
   * Compatibility mode 15 suppresses the space before a paragraph that
   * starts a page through pageBreakBefore.
   * @compatRule word-standalone-hard-page-break-top-spacing
   */
  readonly pageBreakBeforeSuppressesTopSpacing: boolean;
  /**
   * `w:compat/w:doNotUseHTMLParagraphAutoSpacing` was authored true: adjacent
   * paragraph spacing adds instead of folding to the §17.3.1.33 maximum.
   * @compatRule word-fixed-paragraph-spacing-additive-gap
   */
  readonly additiveParagraphGap: boolean;
  /**
   * Mode-15 continuous section depth includes a fitted leading column-break line.
   * @compatRule word-leading-column-break-section-depth
   */
  readonly leadingColumnBreakLine: boolean;

  // Tables.
  /**
   * Compatibility mode 11, 12, 14 or 15 authored explicitly.
   * @compatRule word-table-origin-compatibility
   * @compatRule word-fixed-unused-leading-grid
   */
  readonly tableOriginMeasuredMode: boolean;
  /**
   * Compatibility mode omitted (placed like 14) or 11, 12, 14 or 15.
   * @compatRule word-table-origin-compatibility
   * @compatRule word-table-nonleading-indent-scope
   * @compatRule word-table-margin-hang-scope
   * @compatRule word-autofit-content-resolution
   */
  readonly tableOriginPlacementMode: boolean;
  /**
   * Compatibility mode 15 table origin and spacing geometry (no legacy hang).
   * @compatRule word-table-origin-compatibility
   * @compatRule word-table-cell-spacing-geometry
   * @compatRule word-table-margin-hang-scope
   * @compatRule word-autofit-content-resolution
   */
  readonly tableMode15Geometry: boolean;
  /** A positioned table stands with the content of its first cell at its
   * position: before compatibility mode 15 and without a mode. Under the
   * producer setting `__plainTableRowPagination` its edge does.
   * @compatRule word-positioned-table-margin-hang
   * @compatRule libreoffice-breaking-frame */
  readonly positionedTableMarginHang: boolean;
  /**
   * Compatibility mode omitted, 14 or 15.
   * @compatRule word-autofit-leading-indent-band
   */
  readonly autofitLeadingIndentBandMode: boolean;
  /**
   * Compatibility mode omitted or 14: nonleading rows keep the leading band
   * width and both outer cell margins hang outside it.
   * @compatRule word-autofit-outer-cell-margin-band
   */
  readonly autofitOuterMarginsHangOutsideBand: boolean;

  // Numbering.
  /**
   * Compatibility mode omitted, 11, 12, 14 or 15.
   * @compatRule word-numbering-marker-first-line-union
   */
  readonly textMarkerKeepsBodyDescent: boolean;
  /**
   * Compatibility mode 15 marker union eligibility (floats, atLeast).
   * @compatRule word-numbering-marker-first-line-union
   */
  readonly textMarkerFirstLineUnionMode15: boolean;
  /**
   * Compatibility mode omitted, 12 or 14 with none of doNotSuppressIndentation,
   * ww11IndentRules, doNotUseIndentAsNumberingTabStop or noTabHangInd true.
   * @compatRule word-numbered-window-frame
   */
  readonly numberedWindowFrame: boolean;

  // Paragraph line box and anchors.
  /**
   * Compatibility mode 14 or 15.
   * @compatRule word-specified-text-line-box
   */
  readonly specifiedTextLineBoxMode: boolean;
  /**
   * Compatibility mode 15 extensions of the specified line box (mixed faces,
   * numbered lines, mark-only marker ascent, exact/atLeast ruby lines).
   * @compatRule word-specified-text-line-box
   */
  readonly specifiedTextLineBoxMode15: boolean;
  /**
   * Four-fifths axis for exact text lines in upright vertical sections.
   * @compatRule word-vertical-line-centred-box
   */
  readonly verticalExactLineAxisMode15: boolean;
  /**
   * Compatibility mode 15: a wrapping float beside the trailing grid line
   * leaves its grid page-edge relief.
   * @compatRule word-grid-line-content-fit-admission
   */
  readonly gridEdgeBesideFloatKeepsRelief: boolean;
  /**
   * Compatibility mode 15: a snapped line-grid line meets floats with its
   * content box, without its trailing grid leading.
   * @compatRule word-grid-line-content-fit-admission
   */
  readonly gridLineWrapBandExcludesTrailingLeading: boolean;
  /**
   * Compatibility mode 15: a paragraph- or line-relative wrapping float that
   * would cross the body bottom rises to end there or moves its anchor line
   * to the next column or page.
   * @compatRule word-host-float-bottom-margin-deferral
   */
  readonly hostFloatBottomMarginDeferral: boolean;
  /**
   * The highest place of a wrapping body drawing positioned from its
   * paragraph: the page top before compatibility mode 15, the top margin from
   * mode 15 on.
   * @compatRule word-wrapping-float-page-top
   */
  readonly wrappingFloatsTop: 'margin' | 'page' | 'none';
  /**
   * Where a wrapping drawing that would cross the page bottom rises to end
   * there: in every section before compatibility mode 15, in vertical
   * sections only from mode 15 on.
   * @compatRule word-wrapping-float-page-bottom-rise
   */
  readonly wrappingFloatsStayOnPage: 'every-section' | 'vertical-section' | 'none';
  /**
   * What moves to the next page with a drawing that pushes its own anchor line
   * off its page: the whole anchor paragraph before compatibility mode 15, the
   * lines from the anchor line on in mode 15, and nothing outside Word.
   * @compatRule word-host-anchor-line-deferral
   */
  readonly hostAnchorLineDeferral: 'paragraph' | 'line' | 'none';
  /**
   * How a floating table of the body that must not overlap finds a place:
   * inside the text area, clear of text frames and wrapped drawings too
   * (`text-area`, compatibility mode 15), only beside the tables it meets
   * (`beside`, modes 12 and 14), or as two tables of any other story do
   * (`page`, the unmeasured modes and `withoutFloatMoves`).
   * Under the producer setting `__plainTableRowPagination` it goes below every
   * frame it meets, and a table that may overlap stays (`below`, `libreoffice-breaking-frame`).
   * @compatRule word-never-table-page-displacement
   */
  readonly neverTableSearch: 'text-area' | 'beside' | 'page' | 'below';
  /**
   * Lines that a later text-anchored floating table covers move clear of it.
   * Every mode; off only in `withoutFloatMoves`.
   * @compatRule word-text-table-earlier-line-push
   */
  readonly textTableMovesEarlierLines: boolean;
  /** `word-page-table-page-registration`: a floating table placed from its
   * anchor in balanced columns has its place there. Otherwise one that stands
   * over earlier text before the balance keeps that place.
   * @compatRule word-page-table-page-registration */
  readonly marginTablePlacedAfterBalance: boolean;
  /**
   * Compatibility modes 11, 12, 14 and 15, and a Word document that states
   * none.
   * @compatRule word-space-before-below-float
   */
  readonly spaceBeforeFollowsFloatPush: boolean;
  /**
   * Compatibility mode 15.
   * @compatRule word-inline-picture-auto-leading
   */
  readonly inlinePictureAutoLeading: boolean;
  /**
   * What gives a line of inline drawings its least height: the paragraph mark
   * before compatibility mode 15, the run of each drawing in it.
   * @compatRule word-inline-picture-auto-leading
   */
  readonly inlinePictureLeastLine: 'mark' | 'run';
  /**
   * Compatibility mode other than 15 (including omitted).
   * @compatRule word-line-end-justification
   */
  readonly lineEndJustificationBeforeMode15: boolean;
  /**
   * The document's default East Asian language is Korean.
   * @compatRule word-justified-stretch-order
   */
  readonly justifiesWordSpacesOnly: boolean;
  /**
   * Off for the producer setting `__plainTableRowPagination`, whose text keeps
   * its breaks between Hangul syllables.
   * @compatRule word-korean-word-breaks
   */
  readonly keepsKoreanWords: boolean;
  /**
   * The document's default East Asian font is an East Asian font.
   * @compatRule word-justified-stretch-order
   * @compatRule word-latin-line-end-room
   */
  readonly eastAsianDefaultFont: boolean;
  /**
   * Compatibility mode omitted or below 15.
   * @compatRule word-thai-distribute-proportional-spread
   */
  readonly thaiDistributeProportionalSpread: boolean;
  /**
   * Compatibility mode 15 kashida reserve and source-space charge.
   * @compatRule word-kashida-line-fit
   */
  readonly kashidaLineFitMode15: boolean;
  /**
   * Compatibility mode 15.
   * @compatRule word-justified-interword-compression
   */
  readonly justifiedInterwordCompression: boolean;
  /**
   * Compatibility mode 14.
   * @compatRule word-mode14-tight-anchor-line-rewrap
   * @compatRule word-mode14-tight-anchor-top-touch
   */
  readonly mode14TightAnchor: boolean;
  /**
   * Compatibility mode 15.
   * @compatRule word-mode15-layout-in-cell-always
   */
  readonly cellAnchorsAlwaysInCell: boolean;
  /**
   * Compatibility mode 14.
   * @compatRule word-mode14-column-line-start-origin
   */
  readonly mode14ColumnLineStartOrigin: boolean;
  /**
   * Compatibility mode 15.
   * @compatRule word-through-wrap-line-step-advance
   */
  readonly throughWrapStepsLines: boolean;
  /** How a line takes the free gaps beside a drawing with square wrapping.
   * `least`: only a gap of WORD_SQUARE_WRAP_LEAST_GAP_PT or more, and only
   * where it holds the line's first word or its mark (mode 15). `sole`: the
   * only such gap of the column holds the line whatever its first word needs
   * (modes unset, 11, 12 and 14), and drawings cut the page into strips for
   * a paragraph with w:keepLines.
   * `fit`: any gap that holds the first word (the producer setting
   * `__plainTableRowPagination`).
   * @compatRule word-square-wrap-gap
   * @compatRule word-keep-lines-picture-strips */
  readonly squareWrapGap: 'fit' | 'least' | 'sole';
  /** From compatibility mode 15 on, text leaves a column of the page that
   * drawings cover for the next one.
   * @compatRule word-covered-column-line */
  readonly textLeavesCoveredColumn: boolean;
  /**
   * Compatibility mode 15, the mode of the measured control, for main-body
   * paragraphs and cells of main-body tables (StoryContext.mainBodyFlow);
   * headers, footers, notes and text boxes keep the group. Every other
   * mode keeps the ECMA-376 §17.3.1.24 group; that includes a binary Word
   * document, whose model is compatibility mode 11. `'every-border'`:
   * LibreOffice joins no paragraphs whose left or right edges differ,
   * whatever sides have a border (24.2 PDFs: another left or right margin or
   * a hanging indent; four sides or top and bottom only; body, cells, notes).
   * @compatRule word-paragraph-border-flow-reservation
   */
  readonly paragraphBorderBoxSplitsOnEdgeChange: ParagraphBoxSplit;

  // Line breaking.
  /**
   * Compatibility mode omitted or below 15.
   * @compatRule word-float-tab-reading-frame
   */
  readonly tabDisplacedReadingFrame: boolean;
  /**
   * Document gate of the Latin interword floor: compatibility mode omitted or
   * below 15, with an East Asian default font or w:wpJustification.
   * @compatRule word-latin-interword-xavg-floor
   * @compatRule word-latin-line-end-room
   */
  readonly latinInterwordXavgFloor: boolean;
  /**
   * Compatibility mode authored below 15 (the characterSpacingControl gate
   * stays with the rule).
   * @compatRule word-compressed-space-line-fit
   */
  readonly compressedSpaceLineFitMode: boolean;
  /**
   * Compatibility mode omitted or 11, 12, 14 or 15.
   * @compatRule word-first-owner-closing-pair-advance
   */
  readonly firstOwnerClosingPairAdvance: boolean;
  /**
   * Compatibility mode omitted or below 15: a closing mark or stop keeps the
   * half of its pair at a line end.
   * @compatRule word-first-owner-closing-pair-advance
   */
  readonly closedPairSurvivesLineEnd: boolean;
  /**
   * Compatibility mode 15 (and any later mode): characterSpacingControl
   * leaves full-width punctuation at its natural cell (kana compression stays
   * with the rule).
   * @compatRule word-mode15-character-spacing-keeps-punctuation-cells
   */
  readonly characterSpacingKeepsPunctuationCells: boolean;
  /**
   * Dashes a line may break after inside a word: every one, U+2013 alone
   * (compatibility mode 14 with a compressing characterSpacingControl) or none
   * (an omitted or other mode below 15 with it). A model under the producer
   * setting `__plainTableRowPagination` keeps the breaks of UAX #14 around
   * U+2014, before it too, and none between two dashes it holds together.
   * @compatRule word-dash-line-breaks
   */
  readonly dashLineBreaks: DashLineBreaks;

  // Document and paragraph context.
  /**
   * The source names no direction of runs (w:rtl): a line is ordered by plain
   * UAX #9 over its text (a producer laying text out as LibreOffice does).
   * @compatRule libreoffice-paragraph-bidi
   */
  readonly runDirectionUnauthored: boolean;
  /**
   * The cells of a line grid hold a line's whole box, whatever its script,
   * instead of Word's design height of its East Asian text (the producer
   * setting `__plainFontLineBoxes`).
   * @compatRule libreoffice-grid-line-cells
   */
  readonly gridCountsLineBoxes: boolean;
  /**
   * Compatibility mode omitted or below 15.
   * @compatRule word-grid-right-indent-pitch-alignment
   */
  readonly gridRightIndentPitchAlignment: boolean;
  /**
   * The cells of a snapToChars grid fill the width of the text: compatibility
   * mode 15.
   * @compatRule word-snap-to-chars-cells-fill-width
   */
  readonly snapToCharsCellsFillWidth: boolean;
  /**
   * Closing-mark hang profile: compatibility mode 15, an earlier measured mode
   * (omitted, 11, 12, 14) or an unmeasured mode.
   * @compatRule word-justification-punctuation-hang
   * @compatRule word-paragraph-off-japanese-line-edges
   */
  readonly cjkClosingMarkHangProfile: 'mode15' | 'earlier' | 'unmeasured';
  /**
   * Where a Latin `.` or `,` at the line end takes no extension past the
   * text limit: everywhere (before mode 15 without an East Asian default font
   * or w:wpJustification), where measured in modes 15 and 16, only in table
   * cells (mode 14), or nowhere.
   * @compatRule word-latin-line-end-marks-mode15
   * @compatRule word-latin-line-end-room
   */
  readonly latinLineEndMarksInside: 'everywhere' | 'paragraphs' | 'cells' | 'none';
  /**
   * Compatibility mode omitted or 11, 12, 14 or 15.
   * @compatRule word-paragraph-off-japanese-line-edges
   */
  readonly paragraphOffJapaneseLineEdges: boolean;
  /**
   * Compatibility mode omitted or 11, 12 or 14 (Thai cut exception).
   * @compatRule word-paragraph-off-japanese-line-edges
   */
  readonly paragraphOffThaiLineEdges: boolean;
  /**
   * w:noLeading: lines leave out the line gap of their faces. Compatibility
   * mode omitted or below 15.
   * @compatRule word-no-leading-line
   */
  readonly leavesOutLineGap: boolean;

  // Settings flags read directly.
  /** @compatSetting ECMA-376 §17.15.3.1 */
  readonly adjustLineHeightInTable: boolean;
  /** @compatSetting ECMA-376 Part 4 §14.8.3.50 */
  readonly useFeLayout: boolean;
  /** @compatSetting ECMA-376 §17.15.3.3 */
  readonly balanceSingleByteDoubleByteWidth: boolean;
  /** @compatSetting ECMA-376 §17.15.3.31 */
  readonly lineWrapLikeWord6: boolean;
  /** @compatRule word-kern-threshold-authority */
  readonly enableOpenTypeFeatures: boolean;
  /** @compatSetting ECMA-376 §17.15.3.8 */
  readonly ulTrailSpace: boolean;
  /** @compatSetting ECMA-376 §17.15.3.5 */
  readonly doNotExpandShiftReturn: boolean;
  /** @compatSetting ECMA-376 Part 4 §14.8.3.12 */
  readonly doNotSuppressIndentation: boolean;
  /** @compatRule word-numbered-window-frame */
  readonly ww11IndentRules: boolean;
  /** Before compatibility mode 15.
   * @compatSetting ECMA-376 Part 4 §14.8.3.16
   * @compatRule word-numbering-suffix-stop-inside-hanging-indent */
  readonly doNotUseIndentAsNumberingTabStop: boolean;
  /** @compatSetting ECMA-376 Part 4 §14.8.3.31 */
  readonly noTabHangInd: boolean;
  /** Whether a section-ending mark that would stand alone on its page has
   * none: compatibility mode omitted, 12, 14 or 15 (mode 11 is unmeasured).
   * @compatRule word-section-mark-page-break */
  readonly loneSectionMarkCollapses: boolean;
  /** Before compatibility mode 15 (and with an omitted mode) of a Word source.
   * @compatRule word-section-mark-drawings-join-next */
  readonly sectionMarkDrawingsJoinNext: boolean;
  /** Compatibility mode 15: the empty mark of a section keeps its line below a table.
   * @compatRule word-continuous-section-mark-spacing */
  readonly sectionMarkBelowTableKeepsLine: boolean;
  /** Under a producer setting only, never for a DOCX file: an empty paragraph
   * that ends a section keeps its line. In Word documents it is the
   * section mark, which takes none before a continuous section.
   * @compatRule word-continuous-section-mark-spacing */
  readonly sectionEndKeepsEmptyParagraph: boolean;
}

/** The `w:settings` facts the profile reads, plus the producer (non-DOCX)
 * setting that lays footnotes out per column whatever the mode. */
export type DocxCompatSettingsInput = Partial<Pick<DocSettings,
  | 'compatibilityMode' | 'footnoteLayoutLikeWW8' | 'adjustLineHeightInTable' | 'useFeLayout'
  | 'balanceSingleByteDoubleByteWidth' | 'lineWrapLikeWord6' | 'enableOpenTypeFeatures'
  | 'ulTrailSpace' | 'doNotExpandShiftReturn' | 'doNotSuppressIndentation' | 'ww11IndentRules'
  | 'doNotUseIndentAsNumberingTabStop' | 'noTabHangInd' | 'doNotUseHtmlParagraphAutoSpacing'
  | 'characterSpacingControl' | 'eastAsiaLanguage'>>
  & {
    readonly __footnoteColumnBands?: boolean;
    readonly __wholeHeaderFooterStories?: boolean;
    readonly __eastAsianDefaultFont?: boolean;
    readonly __wpJustification?: boolean;
    readonly __noLeading?: boolean;
    readonly __plainTableRowPagination?: boolean;
    readonly __pageTablesPassMargin?: boolean;
    readonly __plainFontLineBoxes?: boolean;
    readonly __libreOfficeLineBoxes?: boolean;
  };

/** Build the profile of one document. Pure, O(1) and allocation-light: it
 * is called once per document at the model boundary (body input and layout
 * settings), never per paragraph or per pass. */
export function buildDocxCompatProfile(
  settings: DocxCompatSettingsInput | undefined,
): DocxCompatProfile {
  const mode = settings?.compatibilityMode;
  const omitted = mode === undefined;
  const mode14 = mode === 14;
  const mode15 = mode === 15;
  // An omitted compatibilityMode is neither mode 15 nor an authored earlier
  // mode: each rule above states how it treats the omitted value.
  const authoredPreMode15 = !omitted && mode < 15;
  const preMode15 = omitted || mode < 15;
  const measuredMode = mode === 11 || mode === 12 || mode14 || mode15;
  const earlierMeasured = omitted || mode === 11 || mode === 12 || mode14;
  const compressesPunctuation = settings?.characterSpacingControl === 'compressPunctuation'
    || settings?.characterSpacingControl === 'compressPunctuationAndJapaneseKana';
  const flag = (value: boolean | undefined) => value === true;
  const latinLineEndRoom = preMode15 && (flag(settings?.__eastAsianDefaultFont) || flag(settings?.__wpJustification));
  const enableOpenTypeFeatures = flag(settings?.enableOpenTypeFeatures);
  const lineWrapLikeWord6 = flag(settings?.lineWrapLikeWord6);
  const doNotSuppressIndentation = flag(settings?.doNotSuppressIndentation);
  const ww11IndentRules = flag(settings?.ww11IndentRules);
  const doNotUseIndentAsNumberingTabStop = preMode15 && flag(settings?.doNotUseIndentAsNumberingTabStop);
  const noTabHangInd = flag(settings?.noTabHangInd);
  return Object.freeze({
    pageWideFootnoteArea: mode15,
    rowStaysAboveFootnoteStart: mode15 && settings?.__plainTableRowPagination !== true,
    pageWideEndnoteArea: mode15,
    perColumnFootnoteBands: settings?.__footnoteColumnBands === true || authoredPreMode15,
    headerFooterDisplayedExtent: settings?.__wholeHeaderFooterStories === true ? 'whole-story'
      : preMode15 ? 'pre-mode15' : 'mode15',
    headerFooterTextWrapsTables: settings?.__wholeHeaderFooterStories === true || !preMode15,
    headerTextOverDrawings: settings?.__wholeHeaderFooterStories === true ? 'every' : preMode15 ? 'before-mode15' : 'none',
    storyNarrowedBandRowFirstUnit: settings?.__wholeHeaderFooterStories !== true && preMode15,
    overBandCantSplitRow: preMode15 && settings?.__plainTableRowPagination !== true ? 'whole' : 'continue',
    overBandHeaderRowMoves: settings?.__plainTableRowPagination !== true,
    repeatedHeaderRowAdmission: settings?.__plainTableRowPagination === true ? 'header-rows'
      : omitted ? 'whole-row' : preMode15 ? 'header-rows' : 'next-unit',
    keptRowsLeaveHeading: mode15 && settings?.__plainTableRowPagination !== true,
    dropCapMovesWithParagraph: !preMode15 || settings?.__plainTableRowPagination === true,
    keepNextSplit: settings?.__plainTableRowPagination === true ? 'none' : mode15 ? 'last-lines' : 'overflow',
    overBandExactRow: settings?.__plainTableRowPagination === true ? 'plain'
      : preMode15 ? 'band-clip' : 'unclipped',
    overBandCellUnit: settings?.__plainTableRowPagination === true ? 'clip'
      : mode15 ? 'unclipped' : 'clip',
    nestedTableHeaderRows: settings?.__plainTableRowPagination === true ? 'repeat' : 'once',
    pageAnchoredTableCut: settings?.__plainTableRowPagination !== true ? 'none'
      : settings.__pageTablesPassMargin === true ? 'page' : 'margin',
    rotatedTextSizesTable: settings?.__plainTableRowPagination === true || mode === 11,
    rowMinimumInsideCellMargins: settings?.__plainTableRowPagination !== true,
    wordFootnotePageEnds: settings?.__plainTableRowPagination !== true,
    spaceAfterAboveFootnotes: settings?.__plainTableRowPagination === true ? 'none' : mode15 ? 'page' : 'own',
    footnotesOfLineWait: !mode15 && settings?.__plainTableRowPagination !== true,
    repeatedHeaderRowFields: settings?.__plainTableRowPagination === true ? 'each-page' : 'first-occurrence',
    continuousSectionKeepsFootnotePage: mode15,
    footnoteLayoutLikeWW8: flag(settings?.footnoteLayoutLikeWW8),
    pageBreakBeforeSuppressesTopSpacing: mode15,
    additiveParagraphGap: flag(settings?.doNotUseHtmlParagraphAutoSpacing),
    leadingColumnBreakLine: mode15,
    tableOriginMeasuredMode: measuredMode,
    tableOriginPlacementMode: omitted || measuredMode,
    tableMode15Geometry: mode15,
    positionedTableMarginHang: !mode15 && settings?.__plainTableRowPagination !== true,
    autofitLeadingIndentBandMode: omitted || mode14 || mode15,
    autofitOuterMarginsHangOutsideBand: omitted || mode14,
    textMarkerKeepsBodyDescent: omitted || measuredMode,
    textMarkerFirstLineUnionMode15: mode15,
    numberedWindowFrame: (omitted || mode === 12 || mode14) && !doNotSuppressIndentation
      && !ww11IndentRules && !doNotUseIndentAsNumberingTabStop && !noTabHangInd,
    specifiedTextLineBoxMode: mode14 || mode15,
    specifiedTextLineBoxMode15: mode15,
    verticalExactLineAxisMode15: mode15,
    inlinePictureAutoLeading: mode15,
    inlinePictureLeastLine: mode15 ? 'run' : 'mark',
    gridEdgeBesideFloatKeepsRelief: mode15,
    hostFloatBottomMarginDeferral: mode15,
    wrappingFloatsTop: settings?.__plainTableRowPagination === true ? 'none' : preMode15 ? 'page' : 'margin',
    wrappingFloatsStayOnPage: settings?.__plainTableRowPagination === true ? 'none'
      : preMode15 ? 'every-section' : 'vertical-section',
    hostAnchorLineDeferral: settings?.__plainTableRowPagination === true ? 'none' : preMode15 ? 'paragraph' : 'line',
    neverTableSearch: settings?.__plainTableRowPagination === true ? 'below' : mode15 ? 'text-area' : mode === 12 || mode14 ? 'beside' : 'page',
    textTableMovesEarlierLines: true,
    marginTablePlacedAfterBalance: mode15,
    spaceBeforeFollowsFloatPush: measuredMode || (omitted && settings?.__plainTableRowPagination !== true),
    gridLineWrapBandExcludesTrailingLeading: mode15,
    lineEndJustificationBeforeMode15: !mode15,
    justifiesWordSpacesOnly: wordKinsokuLanguage(settings?.eastAsiaLanguage) === 'ko-KR',
    keepsKoreanWords: settings?.__plainTableRowPagination !== true,
    eastAsianDefaultFont: settings?.__eastAsianDefaultFont === true,
    thaiDistributeProportionalSpread: preMode15,
    kashidaLineFitMode15: mode15,
    justifiedInterwordCompression: mode15,
    cellAnchorsAlwaysInCell: mode15 && settings?.__plainTableRowPagination !== true,
    mode14TightAnchor: mode14,
    mode14ColumnLineStartOrigin: mode14,
    throughWrapStepsLines: mode15,
    squareWrapGap: settings?.__plainTableRowPagination === true ? 'fit' : preMode15 ? 'sole' : 'least',
    textLeavesCoveredColumn: !preMode15,
    paragraphBorderBoxSplitsOnEdgeChange: settings?.__libreOfficeLineBoxes === true ? 'every-border' : mode15,
    tabDisplacedReadingFrame: preMode15,
    latinInterwordXavgFloor: latinLineEndRoom,
    compressedSpaceLineFitMode: authoredPreMode15,
    firstOwnerClosingPairAdvance: omitted || measuredMode,
    closedPairSurvivesLineEnd: preMode15,
    characterSpacingKeepsPunctuationCells: !preMode15,
    dashLineBreaks: settings?.__plainTableRowPagination === true ? 'uax14'
      : !preMode15 || !compressesPunctuation ? 'all' : mode14 ? 'en-dash' : 'none',
    runDirectionUnauthored: settings?.__libreOfficeLineBoxes === true,
    gridCountsLineBoxes: settings?.__plainFontLineBoxes === true,
    gridRightIndentPitchAlignment: preMode15,
    snapToCharsCellsFillWidth: mode15,
    cjkClosingMarkHangProfile: mode15 ? 'mode15' : earlierMeasured ? 'earlier' : 'unmeasured',
    latinLineEndMarksInside: mode15 || mode === 16 ? 'paragraphs'
      : preMode15 && !latinLineEndRoom && settings?.__plainTableRowPagination !== true ? 'everywhere'
        : mode === 14 ? 'cells' : 'none',
    paragraphOffJapaneseLineEdges: omitted || measuredMode,
    paragraphOffThaiLineEdges: earlierMeasured,
    leavesOutLineGap: preMode15 && flag(settings?.__noLeading),
    adjustLineHeightInTable: flag(settings?.adjustLineHeightInTable),
    useFeLayout: flag(settings?.useFeLayout),
    balanceSingleByteDoubleByteWidth: flag(settings?.balanceSingleByteDoubleByteWidth),
    lineWrapLikeWord6,
    enableOpenTypeFeatures,
    ulTrailSpace: flag(settings?.ulTrailSpace),
    doNotExpandShiftReturn: flag(settings?.doNotExpandShiftReturn),
    doNotSuppressIndentation,
    ww11IndentRules,
    doNotUseIndentAsNumberingTabStop,
    noTabHangInd,
    sectionMarkDrawingsJoinNext: preMode15 && settings?.__plainTableRowPagination !== true,
    loneSectionMarkCollapses: omitted || mode === 12 || mode14 || mode15,
    sectionMarkBelowTableKeepsLine: mode15,
    sectionEndKeepsEmptyParagraph: settings?.__plainTableRowPagination === true,
  });
}

const FLOAT_MOVES_OFF = { neverTableSearch: 'page', textTableMovesEarlierLines: false, spaceBeforeFollowsFloatPush: false } as const;

/** The profile without the rules that move already placed content for a float,
 * or undefined when none is on. A body whose layout does not converge with
 * them is laid out without them. */
export function withoutFloatMoves(compat: DocxCompatProfile): DocxCompatProfile | undefined {
  return (Object.keys(FLOAT_MOVES_OFF) as (keyof typeof FLOAT_MOVES_OFF)[]).some((rule) => compat[rule] !== FLOAT_MOVES_OFF[rule])
    ? Object.freeze({ ...compat, ...FLOAT_MOVES_OFF }) : undefined;
}

/** Profile of a document without settings (an omitted compatibilityMode and
 * no flags). Used when a layout input carries no profile, as for synthetic
 * inputs. */
export const DEFAULT_DOCX_COMPAT_PROFILE: DocxCompatProfile = buildDocxCompatProfile(undefined);

/** Equal profiles share a compact ordinal within one paragraph acquisition cache.
 * Keeping the interner with its consumer also bounds its lifetime to pagination. */
export function createDocxCompatProfileKey() {
  const profileKeys = new WeakMap<DocxCompatProfile, number>();
  const profileOrdinals = new Map<string, number>();

  return (profile: DocxCompatProfile): number => {
    let key = profileKeys.get(profile);
    if (key === undefined) {
      const value = JSON.stringify(Object.values(profile));
      key = profileOrdinals.get(value);
      if (key === undefined) {
        key = profileOrdinals.size;
        profileOrdinals.set(value, key);
      }
      profileKeys.set(profile, key);
    }
    return key;
  };
}

/** The profile carried by a measurement environment, or the default. */
export function compatOf(carrier: Readonly<{ compat?: DocxCompatProfile }>): DocxCompatProfile {
  return carrier.compat ?? DEFAULT_DOCX_COMPAT_PROFILE;
}
