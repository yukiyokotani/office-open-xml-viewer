import type { FramePr } from '../types.js';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import { defineCompatibilityRule } from './compatibility.js';
import type { DocxCompatProfile } from './compat-profile.js';
import { stableFingerprint } from './fingerprint.js';
import { wordParagraphBorderThicknessPt } from './paragraph-border-adjacency.js';
import type { ParagraphLayoutSource, ParagraphAcquisitionInput } from './text.js';
import type { TableLayoutSource } from './table-source-acquisition.js';
import type { TableColumnLayoutInput, LayoutRect, SourceRef, FloatingTablePositionInput, TableCellLayoutInput, TableRowLayoutInput, TableBorderInput, UprightResourceOrientation } from './types.js';

export const WORD_CELL_OWNED_GRID_FRAME = defineCompatibilityRule({
  id: 'word-cell-owned-grid-frame',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'native-cell-grid-frame-position-controls',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'Word controls (synthetic binary Word documents opened in Word) move six homogeneous fixed-layout horizontal LTR nested grids, including their borders and fills, together for left/center/right/absolute horizontal placement and nonzero text-relative vertical offsets. A producer supplies `cellFrame` only for a first host-cell block at depth two, with every physical cell paragraph agreeing with its first-cell frame, and no table-level positioning. Unpositioned anchors and no-wrap are admission counterexamples; mixed frames, later insertion, recursive child content, AutoFit, bidi and rotated cells retain residual diagnostics. The frame uses margin/text anchors, around wrap and automatic dimensions. The source format establishes row identity and frame coordinates, not a universal nested-grid placement or AUTO-width rule. In the observed equal host bands, different fixed grid widths have the same aligned displacement, consistent with host content width as the alignment frame. Retain fixed grid ink unchanged, including overhang. Reusing that band for exclusion is a bounded library policy: varied host widths and general wrapping are unproved. Original and vertical-offset controls additionally distinguish the initial, top-aligned empty carrier from a carrier containing authored whitespace: only the former keeps its paragraph-relative wrapNone drawing at its pre-grid-admission insertion reference. Table and text flow still clear the complete grid frame. Other references, collision-constrained drawings, continuations and nonempty carriers retain actual flow ownership. The following paragraph selects the page and wrap acquisition, but its before-spacing does not replace the cell insertion cursor as the vertical frame origin.',
});

export function cellOwnedGridFramePosition(frame: Readonly<FramePr>): FloatingTablePositionInput {
  return {
    textAnchor: 'cell-start', widthBasis: 'host-cell-content',
    leftFromTextPt: frame.hSpace, rightFromTextPt: frame.hSpace,
    topFromTextPt: frame.vSpace, bottomFromTextPt: frame.vSpace,
    horzAnchor: frame.hAnchor, horzSpecified: true, vertAnchor: frame.vAnchor,
    xPt: frame.x ?? 0, yPt: frame.y ?? 0,
    ...(frame.xAlign == null ? {} : { xAlign: frame.xAlign }),
    ...(frame.yAlign == null ? {} : { yAlign: frame.yAlign }),
  };
}

/** Bounded Word import observation: grid-wrap admission moves the table's
 * flow, but an empty, top-aligned carrier retains its paragraph insertion
 * reference. ECMA-376 §20.4.3.5 names the paragraph reference; it does not
 * prescribe this import behavior. Whitespace and other inline content own
 * real flow and are deliberate counterexamples. */
export function wordGridFramePreservesEmptyCarrierReference(cell: TableCellLayoutInput): boolean {
  const paragraph = cell.blocks[0]?.layout;
  if (cell.columnStart !== 0 || cell.vAlign !== 'top' || cell.verticalMerge !== 'none' || cell.verticalText
    || paragraph?.kind !== 'paragraph' || paragraph.clipBounds
    || paragraph.cellContainmentBounds || paragraph.lines.length !== 1
    || paragraph.resources.length !== 0 || paragraph.textBoxes.length !== 0
    || paragraph.events.length !== 0 || paragraph.exclusions.length !== 0
    || paragraph.drawings.length !== 1 || paragraph.anchorFrames?.length !== 1) return false;
  const frame = paragraph.anchorFrames[0]!;
  return frame.status === 'resolved' && frame.axes.vertical.relativeFrom === 'paragraph'
    && frame.geometry.wrap.kind === 'none'
    && paragraph.lines[0]!.placements.every((placement) => (
      (placement.kind === 'anchor-host' && placement.anchorOccurrenceId === frame.occurrenceId)
      || (placement.kind === 'drawing' && placement.advancePt === 0)
    ));
}

/** Source emptiness is independent of whether a whitespace/hidden run was
 * suppressed during line acquisition. Only the drawing's own metric host
 * and one parser-owned overlapping cell anchor may elect this reference. */
export function wordGridFrameCarrierSourceOwnsNoFlow(paragraph: Pick<ParagraphAcquisitionInput, 'runs' | 'numbering'>): boolean {
  const shapes = paragraph.runs.filter((run) => run.type === 'shape');
  const anchor = shapes.length === 1 ? shapes[0]?.anchorAcquisitionInput : undefined;
  return paragraph.numbering == null && anchor !== undefined
    && anchor.vertical.relativeFrom === 'paragraph' && anchor.wrap.kind === 'none'
    && anchor.behavior.allowOverlap === true && anchor.behavior.layoutInCell === true
    && paragraph.runs.every((run) => (
      run.type === 'shape' || (run.type === 'anchorHost' && run.anchorOccurrenceId === anchor.occurrenceId)
    ));
}

export const WORD_ROTATED_CELL_AUTO_ROW_HEIGHT = defineCompatibilityRule({
  id: 'word-rotated-cell-auto-row-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rotated-cell-text-width-row-height-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The text of a tbRl, btLr or tbRlV cell never makes an auto or atLeast row taller: it wraps, inside words too, along the height that the other cells or the authored minimum give the row, and what the column cannot hold is cut at the cell edge. Evidence: Windows Word 16.0.20625 PDF exports of self-authored three column tables (Calibri 11pt, 0.5pt rules, compatibility modes 14 and 15 alike): beside one 11pt line the row is 14.4pt with one short word, two words, seven words or one long word in the rotated cell, with tcW 25pt, 50pt or automatic, with one, two or three rotated paragraphs, with rotated text of 6pt to 36pt, with autofit and fixed layout, and with empty horizontal cells; beside a 24pt line it is 30.3pt; atLeast 20pt, 40pt and 100pt rows keep their minimum; a rotated cell merged over two rows adds nothing to them. Top and bottom cell margins of 10pt make it 34.4pt. A row in which every cell is rotated is one line high (13.8pt between the rules, for two or seven words, for one cell or three, and with 24pt text in one of them beside 11pt text), so the least first line of the row stands for it. Word for Mac 16.113.2 agrees (fixed width table, mode 14, 1 to 8 glyphs: one line, margins of 20pt add 20pt, a 60pt atLeast minimum and a five line neighbour decide). A 40pt by 30pt picture in the rotated cell, floating (square, top and bottom or no wrapping, layoutInCell on and off, 10pt to 120pt wide) or inline, adds nothing either and is cut at the cell edge: 13.9pt rows, and 20pt and 100pt minima keep theirs.',
});

export const WORD_ROTATED_CELL_BROKEN_ROW = defineCompatibilityRule({
  id: 'word-rotated-cell-broken-row',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rotated-cell-in-row-broken-across-pages',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A row breaks across pages where its horizontal cells break, also beside a rotated cell. The whole text of the tbRl, btLr or tbRlV cell stands on the first of the pages: its lines run along the part of the row on that page, are broken and aligned (start, center) in it, and what the column cannot hold is cut at the cell edge; the other parts show an empty cell. Evidence: Windows Word PDF exports of 35 self-authored rows of 10 and 60 lines beside a rotated cell in each of the modes 14 and 15, broken after 1, 2, 4, 7 and 10 lines: after two lines "Overview" is two lines, a label of eight ideographs four lines of two, seven short words seven lines; after one line "Overview" is Ov, er, vie, w. A row with w:cantSplit or an atLeast height the page cannot hold goes to the next page whole. A rotated cell merged over whole rows takes the height of its rows on the first page the same way (44 cases in each mode). Known to differ: in mode 15 Word moved the two lines of one label merged over exact rows, one of them on the first page, to the next page as one line; one case, no rule taken from it.',
});

export const WORD_ROTATED_CELL_AUTO_FIT_WIDTH = defineCompatibilityRule({
  id: 'word-rotated-cell-auto-fit-width',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rotated-cell-auto-fit-column-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In an AutoFit table the least and the preferred width of a tbRl, btLr or tbRlV cell is the extent of its unwrapped lines across the column (one line for each paragraph and line break, with paragraph spacing and line spacing) plus its left and right margins; the length of the text and its indents take no part, and a larger tcW holds. Evidence: Windows Word 16.0.20625 PDF exports of self-authored three column tables (Calibri 11pt, modes 14 and 15 alike), rotated column width by content: one 11pt line 15.0pt for one short word, two words, seven words, one long word, noWrap and a 20pt indent, with tcW automatic or 10pt; 24pt text 31.2pt with tcW 25pt; two paragraphs or a line break 28.8pt; three paragraphs 42.6pt; 12pt before and after 39.0pt; line spacing 1.5 22.0pt; left and right cell margins of 20pt 54.1pt; tcW 25pt and 50pt hold one line at 25pt and 50pt; a cell of one empty paragraph 1.3pt, as word-autofit-empty-paragraph-content-width; sizes 6, 8, 9, 10, 12, 14, 16, 20 and 36pt give the rotated line (WORD_VERTICAL_LINE_CENTRED_BOX, 13.8pt at 11pt) plus 1.2pt. Rules of 3pt and 6pt widen the column by 1.5 times their width (18.0 and 22.6pt with a line of 13.8pt), of which the library takes the part its content inset has. Three ideographs of 11pt MS Mincho stand 16.0pt wide, more than the library gives them.',
});

export const WORD_ROTATED_CELL_INLINE_PICTURE_EXTENT = defineCompatibilityRule({
  id: 'word-rotated-cell-inline-picture-extent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rotated-cell-inline-picture-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'An inline picture in a tbRl or btLr cell stays upright at its §20.4.2.7 wp:extent, as word-vertical-inline-picture-upright-extent has it on a vertical page: its physical height is its advance along the line and its physical width its extent across the line. Evidence: Windows Word 16.0.20625 PDF exports of self-authored tables with a 100pt by 150pt cell (Calibri 11pt, compatibility modes 14 and 15 alike), 21 cells for each direction: 40 by 30pt, 30 by 60pt, 90 by 20pt, 20 by 90pt, 120 by 30pt and 30 by 170pt pictures alone and before text, between two words, after text that wraps, two in one line, centred and at the end, with 10pt before and after, with line spacing 2 and exactly 20pt; the picture was never turned, the next word started one picture height further, and the line grew to the picture width. In a tbRl cell every picture stood in the place the line leaves for it. In a btLr cell Word leaves that place empty and paints the picture as far from the top of the cell as the place is from the bottom, over other text where there is some; the library keeps the picture in its place. Charts take the same extent; inline shapes are unmeasured and keep theirs.',
});

/** WORD_ROTATED_CELL_INLINE_PICTURE_EXTENT: the turn whose extents an inline
 * picture of the cell takes in its line. */
export function wordRotatedCellInlinePictureTurn(
  mode: 'vert' | 'vert270' | 'eaVert',
): UprightResourceOrientation {
  return mode === 'vert270' ? 'upright-physical-counter-clockwise' : 'upright-physical';
}

export const WORD_AUTOFIT_EMPTY_PARAGRAPH_CONTENT_WIDTH = defineCompatibilityRule({
  id: 'word-autofit-empty-paragraph-content-width',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-empty-paragraph-boundary-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'For table AutoFit content width, Word gives an empty unnumbered paragraph no intrinsic content width regardless of effective right, left, first-line, or hanging indentation. Cell margins still contribute, while whitespace, non-breaking space, visible text, and numbering remain content-bearing controls.',
});

export const WORD_AUTOFIT_OUTER_CELL_MARGIN_BAND = defineCompatibilityRule({
  id: 'word-autofit-outer-cell-margin-band',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-nowrap-identical-grid-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'For top-level ordinary AutoFit tables, Word permits a saved grid to extend beyond the text band by the resolved outer cell margins. Two-cell controls with 0, 2.7, and 5.4pt margins, dxa 250/300pt and auto cell widths, short/long text, and noWrap on/off establish that allowance. A Word-produced table with 5.4pt margins but a saved grid exactly at the text band retains that narrower grid on current Word PDF export. A nested table with saved grid overhang retains its containing-cell width rather than receiving the page-table allowance. Auto-width tables are now governed by WORD_AUTOFIT_LEADING_INDENT_BAND (compatibility-mode dependent); for a preferred-width table only a top-level outer-margin overhang already present in tblGrid increases the physical ceiling. Skipped outer grid tracks, leading-margin placement, vertical text, and floating tables remain outside this observation. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export const WORD_AUTOFIT_LEADING_INDENT_BAND = defineCompatibilityRule({
  id: 'word-autofit-leading-indent-band',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-nowrap-page-boundary-compat-mode-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'For top-level left-justified auto-width AutoFit tables, the measured ceiling is text band - tblInd + outer cell margins in mode 14 (and with the mode omitted), and text band - tblInd in mode 15. The physical page is not a ceiling. Other explicit compatibility modes retain the established solver contract because they are unmeasured. The original controls cover a 468pt page, 0/18pt side margins, 5.4pt outer cell margins, indents of +5.4/+36/-36pt, wide and band-minus-indent grids, and noWrap on/off. Eight additional wrapping controls reverse the content distribution, vary an omitted first tcW versus a 100.55pt dxa first tcW, and vary grid totals of 426.6/432pt on a 432pt band with +5.4pt indent. Neither that cell preference nor the grid-total equality changes the resulting column starts or line partitions within a mode. The second cell remains auto throughout. An all-dxa multirow mode-15 table also agrees with this ceiling: Word PDF cell clipping bounds constrain its width to approximately 482pt, and the fitted 481.9pt width reproduces both inspected two-line paragraphs with the same Calibri face. Substituting a different face can move those line boundaries; retaining the old wider table would hide that font dependency. Four centered/right controls at that same positive indent and band-minus-indent grid match a 437.4pt mode-14 ceiling and a full-band 432pt mode-15 ceiling. In mode 14 those four controls cannot distinguish band-minus-indent-plus-margins from saved-grid-plus-margins. Other nonleading alignment/grid/indent combinations remain unverified and retain their established solver contract; the new nonleading ceiling is gated to grid-plus-indent equaling the band, where both mode-14 hypotheses agree. These borderless PDFs establish column starts and line partitions. Their integer-point clipping rectangles bound cell/table extents but do not establish an exact trailing table edge. Absolute leading-origin differences remain separate from width fitting. Floating, nested, vertical-text and preferred-table-width tables are outside this rule. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export const WORD_AUTOFIT_CONTENT_COLUMN_GROWTH = defineCompatibilityRule({
  id: 'word-autofit-content-column-growth',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-nowrap-page-boundary-compat-mode-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'In the measured top-level auto-width AutoFit tables, a column without preferred cells grows beyond its initial tblGrid toward maximum content width, up to the occurrence ceiling. Two unpreferred tracks also release saved width beyond a short column maximum. Twelve simultaneous-growth controls in modes 14/15 start at 25/25pt and use breakable ii tokens in ratios 3:2, 1:1 and 5:1, with totals of 30 (nonbinding) and 90 (binding). Nonbinding columns reach their content maxima. Binding column widths match min_i + fraction * (max_i - min_i), where fraction = (ceiling - sum(min)) / sum(max - min), capped at 1. The unequal cases distinguish this from sharing deficits over saved widths, sharing absolute maxima, equal room and sequential growth. Intrinsic maxima must be unbounded by the text band. First-column differences are at most 0.228pt and both cells have identical Word line partitions. Only two nonspanning, wholly unpreferred tracks establish simultaneous sharing; larger grids, spans, and mixed preferred/unpreferred simultaneous growth retain the previous solver result. This is a measured content-interval rule, not an empirical scale factor or an observation of arbitrary multi-column growth. Windows Word 16.0.20527 controls (blk-0898 tables batch: one-row two-cell AutoFit tables with tblW auto, tcW auto and 108-twip margins, jc left/start/center/right/end, LTR and bidiVisual, compatibility mode omitted, 11, 12, 14 and 15) content-fit such a table for every justification and mode, not only for a leading table in modes 14/15. That nonbinding fit therefore applies to a single top-level content-sized table of two unspanned unpreferred tracks (no preferred table or cell width, omitted or dxa legacy left/right margins only, no cell spacing, no row properties that differ from the table (WORD_TABLE_REPEATED_ROW_PROPERTIES), no grid skips, not positioned, not a producer outer-edge table) in a single-column body, header or footer for those modes, when the column content maxima fit the established occurrence ceiling together. Where the leading-indent band is unmeasured (nonleading tables, modes 11/12) a binding fit is unmeasured and keeps the previous solve; the width ceilings of such a table keep their previous indent inputs, so only its placement and nonbinding fit change. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export const WORD_AUTOFIT_CONTENT_RESOLUTION = defineCompatibilityRule({
  id: 'word-autofit-content-resolution',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'autofit-content-resolution',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: "Windows Word controls (A4, 464.9pt between the table's outer rules, compatibility mode 15, two paragraphs around one left-aligned unindented table with tblLayout autofit, single sz4 borders, omitted cell margins, 10.5pt monospaced text of 5.25pt per character; a cell is 1.0pt wider than its text, see the second set) resolve AutoFit columns from the cells alone; tblGrid takes no part (gridCol 72/108 with tcW 100/100 gives 100/100, and a cell without tcW in a 72pt gridCol holds 11.5pt). Per column m is the widest unbreakable content, and M is what the column takes unconstrained: the largest dxa tcW of its cells, or m if that is larger (tcW 72 with a 106pt word gives 106; tcW in one row only, or 72 in one row and 108 in the other, gives the larger; long breakable text in a 72pt tcW stays 72), or with no tcW (omitted or type auto) the widest content on one line. With tblW auto the table is the sum of M up to the ceiling: tcW 72 beside two letters is 72/11.5, beside four short words 72/79.8, beside a 106pt word 72/106; without tcW 79.8/11.5. A table narrower than the sum of M gives every column m plus the same fraction of M-m: tcW 72/108 under tblW 150, 120, 90, 60, 30 is 60.5/89.5, 49/71, 37.3/52.7, 25.8/34.2, 14.2/15.8; with a 64pt word in the second cell 54.7/95.3; three columns 60/72/108 under 150 are 38.8/45.5/65.7; tcW 300/300 at the ceiling 232.5/232.4, 200/400 with four short words 156.8/308.1; without tcW, long text beside four short words is 431.5/33.4 and long text beside half as much 304.3/160.6. A column at m=M does not move (a 106pt word in tcW 72 under tblW 180 or 150 leaves 74 or 44 for the 108pt cell). In such a table columns without tcW give way before columns with one: tcW 72 beside long text is 72/392.9, and 72/228.1 under tblW 300. A table wider than the sum of M gives the room to the columns without tcW (tcW 72 beside two letters under tblW 180 or 300 is 72/108 or 72/228.1), by M when there are several or when no column has tcW (no tcW under tblW 180: 90/90 for equal cells, 157.4/22.6 for four short words beside two letters, 162.4/17.6 for a 106pt word; three columns under 300: 232.8/33.7/33.6); when every column has tcW all grow by M (72/108 under tblW 240 is 96/144, under 100% 185.9/279; 106/108 under 300 is 148.6/151.5). A table below the sum of m is that sum (tblW 60 with a 64pt word: 64/11.5; words of 106 and 158.5pt under tblW 180). Percentage tcW is a share of the table. With tblW auto the table is wide enough for every percentage column to hold its one-line content at its share and for the other columns to hold M in the share left: 40%/60% is 11.5/17.3 for two letters, 79.8/119.7 for four short words, 106/159 for a 106pt word and the full 185.9/279 for long text; 20%/80% is 11.5/46; 40% beside no tcW 11.5/17.3; 40% beside tcW 108 is 72/108. Percentages that do not add up to 100 share the table by their ratio when no other column exists (30%/30%: 19.2/19.2, and 90/90 under tblW 180). A spanning cell: content beyond its columns is shared by m+M of each (a 237.3pt word over tcW 72/108 gives 97.6/139.7, also under tblW 180 and with the spanning row second; over cells without tcW 118.7/118.7, and 191.7/45.6 when one holds four short words; a 158.5pt word over tcW 60/72 gives 73.1/85.5), and a dxa tcW beyond its columns goes to the last of them (240 over 72/108 gives 72/168.1; 120 changes nothing). Once every span's minimum is shared, in a top-level table without a preferred table width a spanning cell without a dxa tcW over columns that all have a dxa tcW also asks for its content on one line: what that passes the M of its columns is shared by their M, each span reading the M that the minimum shares left, so row order and overlapping spans do not change it (the public specimen docx-021, Noto Sans in Windows and Mac Word PDFs: a bold heading 169.3pt on one line over three columns of tcW 24pt whose M are 24, 24.5 and 53.8 gives 39.7/40.6/89.1, where sharing by m+M would give 36.5/41.5/91.2). Only that shape was measured, and only where the grown M fit the ceiling together: spans over columns without tcW or of mixed kinds, spans with a dxa tcW, tables with a preferred width, nested tables, and tables whose grown M would bind the ceiling or meet a dxa noWrap cell keep the minimum share alone. A vertically merged cell counts as a cell of its first row. A nested table gives its cell the sum of its own m as m and its own unconstrained width as content, also when its tblW is a percentage; fixed, it gives its width. If the unconstrained width is infinite, the nested table uses the previous intrinsic solver. Nested 50/50 tcW in a 72pt tcW cell shrinks to the cell; with a 64pt word it widens the cell; in a cell without tcW under tblW 180 the cell takes its share by M and the nested table keeps 100pt; a 100% nested table without tcW fills a 72pt cell and holds only its content in a cell without tcW. A second set of controls varies what the first held fixed. Content keeps clear of each side of its cell by the cell margin, half a point when no margin is authored, or by half the collapsed rule on that side if that is larger: four short words (78.75pt) and two letters (10.5pt) without tcW are 79.8/11.5 with omitted margins and sz4 rules, 81.7/13.4 with sz24 rules, 79.3/11.0 with zero margins and sz4, 82.8/14.5 with 2pt margins under either rule, 89.5/21.4 with 5.4pt margins; without rules the text positions give 79.7, 78.9, 82.8 and 89.7 for omitted, zero, 2pt and 5.4pt margins. A left margin that holds the half rules of both sides leaves none for the right: with a left margin of 7.1pt, a right one of 0 and sz8 rules, text of 65, 70 and 30pt takes columns of 72.1, 77.1 and 37.1pt (docx-168 B, Windows and Mac), where zero margins on both sides and sz8 rules add half a rule on each (docx-165); a left margin that holds only a part of the two halves is taken to leave the rest for the right, and that and a right margin beside no left one were not measured. The same inset places the cell content, a nested table included. In compatibility mode 15 the table border box, half an outer rule beyond the grid on either side, is what the ceiling holds (464.9pt of grid with sz4 rules, 462.3pt with sz24, in 465.3pt), and a nested table without cell spacing likewise takes its grid and half its outer rules inside its cell (a fixed 100pt table makes a cell without tcW 101.5pt with omitted margins and sz4 rules, 105.9pt with sz24, 111.4pt and 113.7pt with 5.4pt margins). With 5.4pt margins the resolution is the same for jc left, center and right, tblInd of 20 and -20pt, bidiVisual, and compatibility modes 11, 12, 14, 15 and omitted: tcW 72 beside two letters 72/21.3, tcW 72/108 under tblW 150 60.9/89.1, no tcW under tblW 180 145.4/34.6, 40%/60% with four short words 89.5/134.4. Several columns without tcW beside one with it share room by M (72/199.4/28.7 under tblW 300) and give way together (72/255.9/137.0 at the ceiling); a column with tcW gives way once the others hold only their content (tcW 300 beside a 237.3pt word: 227.6/237.3). A percentage share below its content is raised to it (40% holding a 106pt word under tblW 180: 106/74). Percentage columns are served in turn as far as the table reaches (60%/60% with four short words: 79.8/53.2), and percentages that leave nothing for another column take the ceiling and leave that column its content (50%/50% beside tcW 72: 226.7/226.8/11.4). A top-level table keeps an absolute tblW beyond the ceiling (tcW 72/108 under tblW 600 in 465pt of text: 240/360), centred over the column or ending at its right edge where it is aligned so: tables of 465 to 600pt in 468pt of text, left, centred and right, with two equal tcW, two unequal ones, none, and a tblInd, in modes 14 and 15 (144 tables). Right-to-left tables and modes 11 and 12 agree (a second set of 396 tables, 99 a mode). A percentage tblW up to 100% is a share of the container; past 100% Word keeps that width too, and here it is still held to the ceiling. When the content cannot fit the ceiling, each cell keeps what stands beside its content and the contents share the rest in proportion (a noWrap cell of long text beside two letters: 460.8/4.1; two equal 300pt words: 232.5/232.4). A noWrap cell without a dxa tcW asks for its content on one line (ECMA-376 §17.4.29) and is otherwise resolved like any cell; with a dxa tcW it keeps that width when the table need not shrink (four short words in tcW 72: 72/108). Scope: one AutoFit table without cell spacing in compatibility mode 11, 12, 14, 15 or omitted, in ordinary flow, without row properties that differ from the table (WORD_TABLE_REPEATED_ROW_PROPERTIES) or skipped grid columns, with legacy dxa or omitted side margins, top-level in a single-column horizontal body, or in mode 15 and leading, left-to-right and unindented nested one cell deep in a body table. Inside it, tables that have a dxa noWrap cell and either must shrink or have a percentage column, noWrap spanning cells, percentage widths on spanning cells or in spanned columns, columns covered only by spans, and rows that leave grid columns without a cell keep the previous solver, as does everything outside it. A column holding both a dxa and a percentage tcW is taken as dxa (the one control gives the same widths either way); that was not measured. The ceiling itself is the established one of each mode; only mode 15 is measured to hold the border box. All the nested controls have an AutoFit outer table. In the one document with a fixed outer table (docx-021 C: a tblW auto table of tcW 120.45/106.3 in a 226.75pt cell, Windows and Mac) Word keeps the nested columns at their tcW and lets the table pass the cell by its insets; what decides that is not measured, and here the table shrinks by 1.5pt.",
});

export const WORD_TABLE_REPEATED_ROW_PROPERTIES = defineCompatibilityRule({
  id: 'word-table-repeated-row-properties',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'table-repeated-row-properties',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.27 lets a row align the table differently from w:tblPr, and §17.4.60 lets it override other table properties. Word writes both where nothing differs: the alignment of the table in every row, and exceptions that hold only cell margins (most often 0 at the top and the bottom), borders or w:tblLook. Such rows lay out the table like rows without them. Evidence: Windows Word PDF exports of ten tables (AutoFit with and without tcW, a table width, three columns, a width beyond the text, positive and negative tblInd, fixed layout), each laid out with and without the repeat, in the compatibility modes 14 and 15. The alignment of the table (center, right, or left in a table without one) in every row or in the first one only gives the columns and the place of the table without it in all 120 tables. So do exceptions in all rows, the first or the last one that repeat margins, borders or w:tblLook, and those that repeat the width, the layout or the indent the table has. An exception with a tblInd of 0 on the first row of a table without tblInd moves it by its left cell margin in mode 14. Rows that all carry another alignment lay out the table as if it had that alignment. Scope: an exception with a width, a layout or an indent, or a row with another alignment than the table, still counts as an override, whatever its value.',
});

export const WORD_AUTOFIT_LATIN_WORD_WITH_MARK = defineCompatibilityRule({
  id: 'word-autofit-latin-word-with-mark',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-latin-word-with-mark-least-width',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The least content width of an AutoFit column takes a Latin word or a number whole, together with the East Asian marks bound to it: those that begin no line after it (、 。 ％ 」 ） ・) and those that end no line before it (「 （ ￥). A hyphen divides it as in a word without marks. A character that takes the East Asian font of its run (ECMA-376 §17.3.2.26) is no letter of such a word but divides like an ideograph: a symbol, a Greek or a Cyrillic letter with w:hint eastAsia, an ideograph beyond U+FFFF always. Evidence: Windows Word PDF exports of tables that ask for less than their content needs, 26 texts in MS Mincho 10pt in the compatibility modes 14 and 15, each with and without automatic East Asian/Latin gaps, all with the same widths: 1234、 between ideographs 30pt, Overview、 50pt, （12） 30pt, ￥1000、 40pt, 12-34、 20pt (its second part), and the same when a run boundary divides the word or stands before the mark. Two further rounds (124 texts, each with and without w:hint eastAsia, modes 14 and 15) agree with the font: ○○○○, ①②③④, →→→→ and αααα need 10pt with the hint and 40pt without it, ○○○○、 19.9pt and 50pt, 𠮷𠮷𠮷𠮷 10pt in both. Lines divide such text at the same places: a run of ○, ①, →, α or 𠮷 after `AB ` fills the line and continues on the next (the same rounds at five widths, 700 paragraphs), also in a word (`CD○○○○`), where text in the font of the run\'s Latin letters moves down whole. In Korean text (w:eastAsia ko-KR) such letters and symbols do not divide, with the hint or without it (ten files of 130 paragraphs: ja-JP, zh-CN, zh-TW and ko-KR, MS Mincho and SimSun). Nor do Cyrillic words with the hint where w:eastAsia is en-US (a Russian document exported by an English installation of Word), so of the known languages only Japanese and Chinese divide there. U+00B7 with the hint divides letters in ja-JP and zh-TW, not in zh-CN and ko-KR (AB·CD in the same ten files). Without a w:eastAsia language a Japanese installation of Word divides hinted symbols and hinted letters alike (○○○ and привет 10pt), and with en-US too, where the English one keeps the words of the Russian document whole; the renderer divides the symbols and keeps the letters. An emoji divides in Japanese and Chinese text and where no language is known, as Word\'s lines do (images of three emoji at 12 to 37pt, ja-JP, en-US and no language); the least width in Word takes a run of emoji whole (41.2pt for three), which is not reproduced. Which marks are bound follows the line-start and line-end sets of the language in Word (WORD_KINSOKU_TABLES; 440 marks beside ideographs, 110 for each of ja-JP, zh-CN, zh-TW and ko-KR); the renderer uses the set it has without those tables, which leaves the columns of every document at hand as they are. Not measured: characters beyond U+FFFF other than ideographs and emoji without the hint, which do not divide.',
});

export const WORD_AUTOFIT_LEAST_WIDTH_UNITS = defineCompatibilityRule({
  id: 'word-autofit-least-width-units',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-least-width-units',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The least content width of an AutoFit column is the furthest edge of the units of a paragraph, each on a line of its own, plus the end indent. A unit is what no line divides; a tab adds its gap, as laid out on one unbounded line, to the unit that directly follows it, whatever the format of that unit, and makes a unit alone before a space, another tab or the end of the paragraph. In compatibility mode 15 the first unit starts where the first line starts (after the label of a list) and every other unit at the start indent. Before mode 15 every unit starts at the first-line start or the start indent, whichever is less (in a list the start of the label, with the first unit after the label), and the gaps, that of the label included, come from a line that starts at 0 with the start indent as a tab stop. What stands out to the left of the cell, by a negative indent or a hanging indent greater than the indent, takes no room there, and in mode 15 a negative end indent gives none back. Right-to-left paragraphs do the same from their own start edge. Evidence: Windows Word PDF exports of three-column tables whose middle cell asks for 20pt, in modes 15 and 14, 10pt text of 5pt (Hebrew 6pt) per letter: 70 left-to-right paragraphs (left, right and centre stops, automatic stops, stops in front and in series, words, indents, hanging and first-line indents, lists) and 86 right-to-left ones and 19 with a unit in another format, 1 to 3 per question. AB, tab, CD with a stop at 100pt asks for 100pt (gap 90 + 10), a leading tab for 110pt, the same with CD in bold 110.2pt, ABCDEFGH, tab, CD for 70pt; with left indent 30pt and hanging 20pt 50pt in mode 15 and 40pt in mode 14. AB CDEFGHIJ with left indent 20pt and hanging 10pt asks for 60pt in mode 15 and 50pt in mode 14. A further 36 cells in modes 15, 14, 12 and without a mode hold negative and overhanging indents, lists and nested tables: ten letters with left indent -15pt ask for 35pt, with right indent -15pt as well for 35pt in mode 15 and 20pt before it, and ABCDEFGH in a list with left indent 0 and hanging 20pt asks for 40pt in mode 15 and 56pt before it. Ten more cells in each of modes 15 and 14 hold a negative right indent: ten letters ask for 50pt in mode 15 with a right indent of -5, -15 and -35pt alike, and for 45pt, 35pt and the 20pt of the cell in mode 14; it is the same beside a positive or negative left indent, a first-line or hanging indent and a left stop. Right-to-left paragraphs with a negative end indent were not measured. Not covered: a decimal stop (a gap of its own in Word), and the label of an empty right-to-left paragraph (Word leaves it out).',
});

export const WORD_AUTOFIT_NOWRAP_AUTO_FORCED_FIT = defineCompatibilityRule({
  id: 'word-autofit-nowrap-auto-forced-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-nowrap-identical-grid-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'When a two-cell AutoFit table has one auto-width noWrap cell whose unbroken minimum alone exceeds the text band, Word scales the content-only widths to that band. It assigns the extra outer-margin width to each cell in proportion to the other cell content width. The observed matrix varies the ordinary cell text width from 5 to 85pt, outer margins from 0 to 5.4pt, and which side owns noWrap. Short noWrap text that fits the band is a counterexample and retains ordinary proportional fitting. More than two cells and spans are outside this compatibility claim. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export function wordAutofitEmptyParagraphHasNoIntrinsicContent(
  paragraph: Pick<ParagraphLayoutSource, 'runs' | 'numbering'>,
): boolean {
  return paragraph.runs.length === 0 && paragraph.numbering == null;
}

export const WORD_AUTOFIT_WRAPPING_PICTURE_WIDTH = defineCompatibilityRule({
  id: 'word-autofit-wrapping-picture-width',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'autofit-floating-picture-column-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In an AutoFit table the least and the preferred content width of a cell is at least the wp:extent width of its widest DrawingML picture that wraps text (square, tight, or top and bottom) with layoutInCell on; nothing is added for the text beside it. Evidence: Windows Word 16.0.20625 PDF exports of self-authored three column tables (Calibri 11pt, 0.5pt rules), 78 cells each for horizontal text in compatibility modes 12, 14 and 15 and for btLr text in modes 14 and 15, all with the same widths: a 40pt picture makes the column 40.1pt alone, before one word of 23.4pt, and with that word in an earlier or later paragraph; 10, 80, 120 and 300pt pictures make it as wide; two pictures of 40 and 60pt, one below or beside the other, make it 60.0pt; longer text decides when it is wider; left and right margins of 5pt and 20pt are added; offsets of -30pt to 100pt from the column, margin or page, left, centre and right alignment, distances of 9pt and vertical offsets change nothing; a tcW of 60pt holds and one of 25pt does not; a fixed layout keeps 25pt. A picture without wrapping, or with layoutInCell off, leaves the column to the text. The width is the one on the page in a rotated cell too (word-rotated-cell-inline-picture-extent). A wp14:sizeRelH of 0, which Word writes on most pictures, means the extent. Known to differ: one of 5 or 20 percent makes the column that share of the margin or page width in Word (mode 15, 24 cells, horizontal and btLr); here it adds nothing. Through wrapping, VML pictures, grouped pictures, shapes and charts are unmeasured and add nothing.',
});

/** WORD_AUTOFIT_WRAPPING_PICTURE_WIDTH: width of the widest such picture of
 * a cell paragraph, 0 without one. */
export function wordAutofitWrappingPictureWidthPt(paragraph: Pick<ParagraphLayoutSource, 'runs'>): number {
  let widthPt = 0;
  for (const run of paragraph.runs) {
    const anchor = run.type === 'image' && 'anchorAcquisitionInput' in run ? run.anchorAcquisitionInput : undefined;
    if (!anchor || anchor.vml === true || anchor.group !== null || (anchor.relativeSize.horizontal?.fraction ?? 0) !== 0
      || anchor.behavior.layoutInCell !== true
      || !(anchor.wrap.kind === 'square' || anchor.wrap.kind === 'tight' || anchor.wrap.kind === 'topAndBottom')) continue;
    widthPt = Math.max(widthPt, anchor.extent.widthPt ?? 0);
  }
  return widthPt;
}

export const WORD_EXACT_ROW_HEIGHT_BOTTOM_PADDING = defineCompatibilityRule({
  id: 'word-exact-row-height-bottom-padding',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.180(d)',
  },
  description: 'Word adds the largest bottom cell margin to an exact trHeight instead of treating that margin as part of the authored height.',
});

export const WORD_AT_LEAST_ROW_HEIGHT_CELL_MARGINS = defineCompatibilityRule({
  id: 'word-at-least-row-height-cell-margins',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'row-minimum-with-cell-margins',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.80 calls an atLeast trHeight the minimum height of the row. Word takes it as the least height of the row inside its top and bottom cell margins, so the margins come on top of it, as the bottom margin does for an exact row (word-exact-row-height-bottom-padding). Four Windows Word PDFs of real documents, compatibility mode 15 and none, hRule atLeast and omitted: 31.05pt with margins of 4 and 4pt stands 40.0pt between the rules and 26.2pt with them 35.0pt (0.5 to 1pt of rules), 26pt with 4.5 and 4.5pt 35.5pt, 18.4pt with 1.4 and 1.4pt 21.7pt, also where only the first of four cells has the margins; rows that their text makes taller are not changed. OpenDocument models are left out: in LibreOffice style:min-row-height holds the cell padding.',
});

export const WORD_ROW_SHARED_VERTICAL_CELL_MARGINS = defineCompatibilityRule({
  id: 'word-row-shared-vertical-cell-margins',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'row-cells-with-unequal-vertical-margins',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.68 (tcMar) gives the top and bottom margins of one cell and does not say what they do to the other cells of the row. In Word all cells of a row have the largest top margin and the largest bottom margin of its cells: the text of every cell starts below the largest top margin, and an automatic row is as high as the largest top margin, the tallest content and the largest bottom margin together, also where three different cells have them. Windows Word PDFs of 35 rows with unequal margins in each of the compatibility modes 14 and 15 (margins on one cell, on different cells, beside those of the table and on a vertically merged cell; automatic, atLeast and exact rows). Left and right margins stay those of each cell. OpenDocument models are left out: there the padding belongs to the cell.',
});

export const WORD_TABLE_BORDER_LAYER_CASCADE = defineCompatibilityRule({
  id: 'word-table-border-layer-cascade',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.169',
  },
  description: 'During per-side border acquisition, none falls through to a lower-precedence layer while nil remains authored and blocks fallback only on that side.',
});

export const WORD_SPACED_CELL_INSIDE_BORDER_CONFLICT = defineCompatibilityRule({
  id: 'word-spaced-cell-inside-border-conflict',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §§2.1.136, 2.1.138',
  },
  description: 'With non-zero cell spacing, Word retains the narrow conditional tcBorders insideH/insideV conflict against the corresponding table inside border.',
});

export const WORD_TABLE_ORIGIN_COMPATIBILITY = defineCompatibilityRule({
  id: 'word-table-origin-compatibility',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-origin-compatibility-and-occupied-grid',
    application: 'Microsoft Word', version: '16.113.2', platform: 'macOS 27.0' },
  description: '528 ordinary-table controls cover modes 11/12/14/15, LTR/RTL, leading/center/end, omitted/zero/positive/negative indentation, explicit zero/asymmetric cell margins, cell overrides, first-row exceptions, fixed/AutoFit, nested contents, borderless and full-band tables. For top-level body tables with positive dxa cell preferences, explicit legacy horizontal margins and zero spacing (fixed auto/dxa table width or AutoFit dxa table width), modes 11/12/14 hang the first cell left margin: leading placement only with authored indentation and anchored to the first row, end placement per row. Center and end ignore indentation in both placement and width fitting, as ECMA-376 §17.4.50 specifies (contrary to MS-OI29500 §2.1.155). Mode 15 removes the margin hang. Windows Word 16.0.20527 single-cell controls (5000-twip dxa table and cell, single borders, with no styles part, a styles part without a table style, or a default Normal Table style carrying tblInd 0 and 108-twip left/right margins; compatibility mode omitted, 11, 12, 14 and 15) extend this: an omitted compatibilityMode hangs exactly like mode 14 (style margins 108, tblCellMar 300/200, tcMar 400/100, tblInd 500, tblInd -300, tblInd 500 with tblCellMar left 200, right-aligned and bidiVisual tables all place text identically in both); a tblInd supplied by the table style hierarchy (the default table style\'s tblInd 0, or a basedOn style\'s tblInd 500) counts as authored indentation (modes 11 and 12 hang the style margin, tblCellMar 300 and tcMar 400 exactly like mode 14), while the same explicit margins without any tblInd in the hierarchy do not hang; a centered table never hangs; and a table nested in a cell keeps its edge at the containing cell\'s content edge in every mode (nested origins stay outside the hang). With horizontal margins omitted at every layer (cell, exception, table, style), the same top-level body structure in modes 11/12/14/15 was measured only on controls-1664 page 7 (fixed 108/180pt dxa tracks, 288pt dxa tblW, LTR and bidiVisual, justification omitted/start/end, tblInd 0 and +36pt): end justification places the table identically with tblInd 0 and +36pt in both directions, so ECMA-376 §17.4.50 ignores the indent there as well, while omitted/start justification applies it. Only that end class joins the observation; omitted-margin right/center rows, an omitted mode, mode 13, nonpositive or non-dxa cell widths and nested tables keep the previous origin behavior. Spaced tables remain unresolved and retain the previous origin behavior (the content inset of omitted margins is word-table-unspecified-horizontal-cell-margin); logical start/end margin spellings are taken as left/right in left-to-right tables only (word-table-margin-hang-scope); other compatibility modes are outside the measured scope. Border rasterization is separate from nominal grid geometry. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export const WORD_FIXED_UNUSED_LEADING_GRID = defineCompatibilityRule({
  id: 'word-fixed-unused-leading-grid',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-origin-compatibility-and-occupied-grid',
    application: 'Microsoft Word', version: '16.113.2', platform: 'macOS 27.0' },
  description: 'The original fixed gridBefore controls in modes 11/12/14/15 and 48 follow-ups in modes 14/15 show that a leading track skipped by every row has zero layout width. Fixed auto table width retains the occupied 108/180pt tracks; dxa 324pt scales them to 121.5/202.5pt. A preceding row occupying the 36pt track preserves it and ordinary skipped-row placement. wBefore of 0/18/36pt has no effect in either class. This refines ECMA-376 §§17.4.15 and 17.18.87 only for top-level body nonspaced fixed tables with auto/dxa table width and positive dxa cell preferences; nested and nonbody stories, percentage table width, AutoFit, trailing skips, spans, and nonpositive or missing cell preferences remain outside the observation. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

/**
 * ECMA-376 §17.4.50: tblInd applies only to a leading (left/start/omitted)
 * table justification. WORD_TABLE_ORIGIN_COMPATIBILITY enables this for its
 * measured origin classes; this rule extends only the indent part (not the
 * legacy margin hang) to the further measured table structures below.
 */
export const WORD_TABLE_NONLEADING_INDENT_SCOPE = defineCompatibilityRule({
  id: 'word-table-nonleading-indent-scope',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-nonleading-indent-classes',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'ECMA-376 §17.4.50 ignores tblInd unless the table justification is leading. Windows Word 16.0.20527 controls (one-row two-cell 4000-twip tables, LTR and bidiVisual, jc left/start/center/right/end, tblInd omitted, +720, -360 and a table-style tblInd 720; compatibility mode omitted, 11, 12, 14 and 15) place and size every center, right and end table identically for all four indents, while left/start tables move by the indent (mirrored under bidiVisual). This holds for omitted horizontal margins (fixed and AutoFit dxa tables), a right-only tblCellMar, explicit 108-twip margins with percentage, auto, nil, missing and zero-dxa cell widths, a percentage table width, an AutoFit auto-width table with dxa or auto cells, 60-twip cell spacing with explicit or omitted margins, tables nested once in a body table cell (explicit and omitted margins), and top-level tables in a header, a footer, a page-anchored text box and a footnote (explicit and omitted margins, LTR and bidiVisual). The indent rule alone extends to these classes; the legacy margin hang of word-table-origin-compatibility keeps its own measured scope. Horizontal margins must be omitted or authored as dxa legacy left/right elements at every layer (cell, exception, table, style), the kind resolved as §17.4.87 does (an omitted type is dxa, a percent measurement is pct); nil/auto/pct widths and logical start/end spellings were not measured. An adjacent-table (§17.4.37) group is one table and qualifies with a common frame and grid. An AutoFit table without any effective preferred table or cell width (tblW auto, tcW auto; zero, nil and auto widths count as absent, as in the column solver) also ignores the indent in these controls. It joins this rule within the class word-autofit-content-column-growth content-fits (two unspanned unpreferred tracks in a single top-level page-owned table), including a binding fit that keeps its previous width, since every measured class ignores the indent as §17.4.50 specifies; outside that class the width defect remains and it keeps the previous behavior. Leading tables move by their indent, except that word-nested-negative-indent ignores a negative indent on a once-nested fixed table. Compatibility mode 13 is not a value Word opens; other modes, row-level justification or table exceptions, authored gridBefore/gridAfter (including offsets the parser clears against the grid), floating or vertical-text tables, tables in a quarter-turned (vertical bodyPr) text box, deeper nesting and endnotes were not measured and keep the previous behavior.',
});

/** WORD_TABLE_NONLEADING_INDENT_SCOPE: the measured structures where a
 * nonleading table ignores its tblInd outside the origin observation. */
export function wordNonleadingIndentScope(input: Readonly<{
  compat: Pick<DocxCompatProfile, 'tableOriginPlacementMode'>;
  story: string | undefined;
  topLevel: boolean;
  tableCellDepth: number;
  verticalText: boolean;
  commonFrame: boolean;
  marginClass: boolean;
  outerEdgeIndent: boolean;
  ordinaryFlow: boolean;
  positioned: boolean;
  rowOverrides: boolean;
  gridSkips: boolean;
  /** AutoFit with no preferred table or cell width outside the content-fitted
   * scope (excluded, see the rule). */
  unfittedContentSizedAutoFit: boolean;
}>): boolean {
  const story = input.story;
  const measuredStory = story === 'body' || story === 'header' || story === 'footer'
    || story === 'footnote' || story === 'textbox';
  const measuredNesting = input.topLevel || (story === 'body' && input.tableCellDepth === 1);
  return input.compat.tableOriginPlacementMode && measuredStory && measuredNesting
    && !input.verticalText && input.commonFrame && input.marginClass && !input.outerEdgeIndent && input.ordinaryFlow
    && !input.positioned && !input.rowOverrides && !input.gridSkips && !input.unfittedContentSizedAutoFit;
}

/**
 * WORD_TABLE_ORIGIN_COMPATIBILITY measured the legacy left-margin hang for
 * top-level body tables with positive dxa cell and table widths. This rule
 * extends the same hang to the further structures measured below.
 */
export const WORD_TABLE_PERCENT_WIDTH = defineCompatibilityRule({
  id: 'word-table-percent-width',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word', version: '16.0.20625', platform: 'Windows' },
  description: 'ECMA-376 §17.4.63 takes a percentage tblW of the text extents and does not say whether the cell margins that hang outside them count, nor what limits it. In Windows Word, in every mode but 15, the percentage is a share of the text band plus the left margin of the first cell and the right margin of the last cell of the first row; in mode 15 of the text band alone. Controls (compatibility mode omitted, 14 and 15; 50, 100 and 110%; margins 0, 5.4 and 10/20pt; tcW pct, auto and dxa; AutoFit and fixed; borders of 0, 0.5 and 3pt; indents of -5.4, -0.25, 0 and 20pt; left, center and right; bidiVisual; margins of a later row, which do not count; a floating table; two columns; a header; a text box): 100% of a 468pt band is 478.8pt with 5.4pt margins and 498pt with 10 and 20pt ones, 110% is 526.7pt in mode 14 and 514.8pt in mode 15, past the container. A table inside a table cell takes the cell content width in every mode. With cell spacing the table is wider still before mode 15 (488.9pt at 2pt), which is left out.',
});

export const WORD_TABLE_MARGIN_HANG_SCOPE = defineCompatibilityRule({
  id: 'word-table-margin-hang-scope',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-margin-hang-classes',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'Windows Word 16.0.20527 controls (one-row two-cell 4000-twip-grid tables with 108-twip dxa tblCellMar left/right, LTR and bidiVisual, jc left/start/center/right/end, tblInd omitted, +720, -360 and a table-style tblInd 720; compatibility mode omitted, 11, 12, 14 and 15) hang the first cell left margin exactly as word-table-origin-compatibility does for its measured class: in every mode except 15, a leading table with an indent (direct or from the table style) moves left by the row left margin, and a right or end table moves right by it; center tables and mode 15 do not hang. In the body this holds whatever the widths: tcW pct, auto, nil, omitted and dxa 0; tblW pct and auto; fixed and AutoFit. Top-level tables of the explicit-margin class hang identically in a header, a footer and a footnote. In a page-anchored text box only the leading hang applies; right and end tables keep their trailing edge at the inner band. The width of a percentage tblW follows WORD_TABLE_PERCENT_WIDTH. The rule applies to single tables inside word-table-nonleading-indent-scope; multiple rows anchor and hang per row as word-table-origin-compatibility measured, while adjacent-table (§17.4.37) groups keep the previous behavior. The start and end spellings of the margins (tcMar, tblCellMar; ECMA-376 §17.4.41, §17.4.42) hang a left-to-right table as left and right do: Windows Word PDFs of a one-column table with start margins have its left rule at 30.5pt for a 36pt page margin in modes 12 and 14 and at 36.25pt in mode 15, and a real document in mode 12 moves the text of its tables from 46.0 to 40.8pt. Under bidiVisual start is still the left margin and end the right one: 24 pairs of start/end and left/right controls (modes 14 and 15; tblCellMar and tcMar; indent 0 and 15pt, jc right) put the text of both cells at the same place. Cell spacing (tracked separately), omitted or non-dxa margins, row-level justification or exceptions, authored gridBefore/gridAfter, nested, floating and vertical-text tables, quarter-turned text boxes, endnotes and other compatibility modes were not measured and keep the previous behavior.',
});

/** ECMA-376 §§17.4.43–45 establish separated edges and spacing precedence;
 * the following numeric geometry and compatibility-mode placement are observed
 * Word behavior, not a normative interpretation of the spacing measurement. */
export const WORD_TABLE_CELL_SPACING_GEOMETRY = defineCompatibilityRule({
  id: 'word-table-cell-spacing-geometry',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-cell-spacing-geometry',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'Windows Word controls use three 2000-twip tracks, tblW 6000, spacing 0/60/200 twips, omitted/zero/108-twip margins, no borders or uniform single borders sz4/sz24, fixed layout or content-sized AutoFit, left/center/right justification, no indent or +720, LTR/bidiVisual and omitted/14/15 modes; the blk-0898 table controls add one-row two-column fixed tables (60-twip spacing, 108-twip or omitted margins, single sz4 borders without insideH) in modes 11 and 12, which place exactly like mode 14, and with tblInd -360, which moves a leading table like a positive indent. Positive spacing s reserves 2s at every outer and shared boundary. Each cell contains its own full border width t before its margins. Fixed cell widths carve (n+1)*2s from the resolved grid proportionally; a horizontal span retains its interior gaps. Vertical extents include the outer table top/bottom border as well as both cell borders. Mode 15 LTR boxes move inward by half the aligned outer border (center stays centered); bidi boxes shift a further half border left. Omitted/11/12/14 modes have no border shift: leading tables with authored indentation and trailing tables hang the full 2s+t+margin content inset in LTR, or s+t+margin in bidi, leaving exactly s there. Unindented leading and centered tables do not hang. AutoFit content-sized tables fit all unspanned unpreferred tracks to their content maxima only when those maxima and all gaps fit the occurrence ceiling and text band together; binding multitrack distribution is not established and retains the complete previous geometry, including content constraints, width ceiling, origin and row heights. Omitted margins retain the library zero instead of approximating the observed Word half-point quanta. Fixed proportional widths were measured within 0.1pt at s=3/10pt; these are ideal geometry rules, not fits to raster/quantized offsets. A further set of controls (A4 with 465.3pt of text width, cells of 72 and 108pt or 60, 72 and 108pt with dxa tcW, single sz4 borders, mode 15, AutoFit) measures tables with preferred widths. With an automatic tblW the cell boxes keep the widths the table resolves to without spacing and the gaps are added outside them: 192pt at 2pt spacing, 210pt at 5pt, 256pt for three columns; a row spanning both columns, a vertically merged first column (drawn as one box from its first row to its last), a nested table, a 20pt tblInd, jc center and right, a two-column section and spacing set on the rows (trPr) instead of the table all keep that geometry. With a preferred table width the table keeps it and the cells are resolved in what the gaps leave of it; when that only scales the cells this is the proportional carving of tblLayout fixed: tblW 3600 gives 67.2 and 100.8pt, 4800 gives 91.2 and 136.8pt, three columns in 4800 give 56, 67.2 and 100.8pt, 50% gives 232.65pt with 88.3 and 132.4pt, and pct cells in a 100% table 181.3 and 272pt. A table whose border box would pass the text width (220 and 240pt cells) is held to it and resolved the same way (216.6 and 236.3pt). A spaced table of two 30pt cells nested in a plain cell without margins keeps its 72pt in a 144 or 216pt cell, takes the cell when its tblW is 100% (65.5 and 101.5pt cells) and is held to a 72pt cell (29.5pt cells); 5.4pt cell margins come off first and leave 24.3pt cells. The cell\'s collapsed side rules straddle its edges, and the nested table starts and ends inside them: each side gives up the half rule its margin does not cover (0.25pt for the sz4 rules without margins, nothing with the 5.4pt margins). Where the widths differ from Word, the same controls without spacing differ in the same way, so the difference belongs to the AutoFit resolution and not to this rule: pct cells under an automatic table width (Word sizes them from content), a cell without tcW beside one with it (content-sized), cells without tcW under a preferred table width (shared equally), a cell whose content is wider than its tcW (Word widens an automatic table by it and lets the cell keep its tcW under a preferred table width), and a preferred table width below the grid (tblW 3000 gives 60.5 and 89.5pt without spacing and 55.9 and 82.0pt with 2pt, against 60 and 90pt and 55.2 and 82.8pt here; Word takes the reduction from the width above each cell\'s content). The upright block table of a one-column tbRl section gives the same widths (192, 210 and 256pt automatic, 180pt with tblW 3600, and 50% of the 701.9pt band). In all these controls the outer rules of the table are centred on the edges of the grid, the width given above: with sz4 rules and 2pt spacing the outer rule is 4.2 to 4.4pt from the rule of the first or last cell, centre to centre, against 4.5 to 4.6pt between the rules of neighbouring cells, so the first cell box starts twice the spacing inside the grid edge and half the outer rule lies beyond the grid. Wider rules with spacing were not measured. Controls with tblInd of 20 and 40pt in one- and two-column sections (222pt columns): an automatic table ends where its column ends, so its border box is the column less the indent (72 and 108pt cells at 40pt in a 222pt column give 181.6pt between the outer rules; 220 and 240pt cells are held the same way in either section), and keeps its width while it fits (192pt at 20pt). A preferred table width is kept and moves with the indent, past the column: tblW 3600 stays 180pt, and 100% stays the column or text width (221.5 and 464.9pt between the outer rules from an origin 40pt in). With tblInd of -20 and -40pt the same holds: the automatic table still ends where its column ends, so 220 and 240pt cells keep their widths in a one-column section (472.1pt between the outer rules from an origin 40pt left of the text) and are held at the column end in a two-column section (261.6pt), and tblW 3600 and 100% keep their widths. ECMA-376 §17.4.43 keeps row-level (trPr) spacing inside the table width where §17.4.45 adds table-level spacing outside it. The control with tblW auto, dxa tcW of 72 and 108pt, no tblPr spacing and the same 2pt trPr spacing on every row is 192pt wide in Word, the width it has with tblPr spacing; that is the whole exception, and it is admitted for the preferred-width AutoFit form with one trPr value on every row and no tblPr or style spacing beside it (with a preferred table width the table keeps that width under either provision). Fixed and content-sized tables with trPr spacing, and tblPrEx spacing, retain their previous geometry even when all effective row values match. Scope by form, always one ordinary table with uniform positive spacing (tblPr, including style-inherited), uniform absent or single borders (an inside border a one-row or one-column table cannot show is ignored), legacy dxa or omitted margins and modes omitted/11/12/14/15: the fixed dxa-width form in a top-level single-column body table or the upright block table of a one-column vertical section, with horizontal spans; the content-sized AutoFit form in a top-level horizontal single-column body table, without spans; the AutoFit form with a preferred table or cell width in a top-level body table of a one- or multi-column section, as the upright block table of a one-column vertical section, or, in compatibility mode 15 and leading, left-to-right and unindented, nested one cell deep in a body table (the half-rule inset is established for collapsed rules only; a cell of a spaced table gives none), with horizontal spans, vertical merges and trPr spacing. Asymmetric borders, any cell border override, row exceptions/justification/skips, vertical merges and nested tables outside the preferred-width form, floating tables, other stories, content-sized tables and cells of vertical text, a spaced table nested more than one cell deep, gaps exhausting the fixed width or AutoFit band, authored row heights and other modes retain their previous geometry. Pagination of the measured automatic rows uses the same page-local outer gaps and border footprints; Office continuation placement was not separately measured.',
});

/** An independent border box is established only for the measured uniform
 * table-border class. A cell override, even one matching the table, is outside
 * the evidence; never infer its ownership from an equal effective width. */
export function wordUniformSpacedTableBorderPt(
  table: TableLayoutSource,
  /** Vertical merges and nested tables are measured for an AutoFit table
   * with preferred widths only. */
  mergedAndNestedCells = false,
): number | null {
  // An inside border a one-row (insideH) or one-column (insideV) table cannot
  // show has no geometry, so it does not break uniformity.
  const singleRow = table.rows.length <= 1;
  const singleColumn = table.rows.every((row) => row.cells.length <= 1);
  const widths = Object.entries(table.borders ?? {}).filter(([edge]) =>
    !(edge === 'insideH' && singleRow) && !(edge === 'insideV' && singleColumn)).map(([, border]) => {
    if (!border || border.style === 'nil' || border.style === 'none') return 0;
    return border.style === 'single' && Number.isFinite(border.width) ? border.width : null;
  });
  if (widths.some((width) => width === null || width !== widths[0])) return null;
  if (table.rows.some((row) => row.cells.some((cell) =>
    Object.values(cell.borders).some((border) => border != null)
    || (cell.textDirection != null && cell.textDirection !== 'lrTb')
    || (!mergedAndNestedCells
      && (cell.vMerge != null || cell.content.some((block) => block.type === 'table')))))) return null;
  return widths[0] ?? 0;
}

/** The shift of a mode 15 table by half the side rule at its aligned end, in
 * the signed logical axis of {@link wordSpacedTableTranslationPt}: with cell
 * spacing WORD_TABLE_CELL_SPACING_GEOMETRY, without it
 * WORD_TABLE_SIDE_RULE_SHIFT. */
export function wordMode15BorderShiftPt(input: Readonly<{
  justification: string | null | undefined; bidi: boolean; leftRulePt: number; rightRulePt: number;
}>): number {
  const { justification, bidi } = input;
  const leading = justification == null || justification === 'left' || justification === 'start';
  const towardsRight = leading !== bidi;
  const rulePt = towardsRight ? input.leftRulePt : input.rightRulePt;
  const physicalBorderShift = justification === 'center' ? 0 : (towardsRight ? 1 : -1) * rulePt / 2;
  const physicalShift = physicalBorderShift - (bidi ? rulePt / 2 : 0);
  return bidi ? -physicalShift : physicalShift;
}

/** Signed logical-axis displacement; alignedTableOrigin reverses it for bidi.
 * WORD_TABLE_CELL_SPACING_GEOMETRY keeps border placement and the legacy hang
 * separate, with no half-border shift in the legacy modes. */
export function wordSpacedTableTranslationPt(input: Readonly<{
  compat: Pick<DocxCompatProfile, 'tableMode15Geometry'>; justification: string | null | undefined; bidi: boolean;
  indentPt: number; indentAuthored: boolean; spacingPt: number; borderPt: number;
  leadingMarginPt: number; trailingMarginPt: number;
  hostRuleInsetPt?: Readonly<{ leftPt: number; rightPt: number }>;
}>): number {
  const leading = input.justification == null || input.justification === 'left' || input.justification === 'start';
  const center = input.justification === 'center';
  // A nested table, always leading and left-to-right in this rule, starts
  // inside the side rule of the cell around it.
  const indent = leading ? input.indentPt + (input.hostRuleInsetPt?.leftPt ?? 0) : 0;
  if (input.compat.tableMode15Geometry) {
    return indent + wordMode15BorderShiftPt({ justification: input.justification, bidi: input.bidi,
      leftRulePt: input.borderPt, rightRulePt: input.borderPt });
  }
  if (center || (leading && !input.indentAuthored)) return indent;
  const margin = leading ? input.leadingMarginPt : input.trailingMarginPt;
  const hang = (input.bidi ? input.spacingPt : 2 * input.spacingPt) + input.borderPt + margin;
  return indent + (leading ? -hang : hang);
}

/** ECMA-376 §17.4.50 lets tblInd move a leading table either way. */
export const WORD_NESTED_NEGATIVE_INDENT = defineCompatibilityRule({
  id: 'word-nested-negative-indent',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-nonleading-indent-classes',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'Windows Word 16.0.20527 controls nest one-row two-cell 4000-twip fixed tables once in a 9000-twip fixed body table cell (explicit 108-twip and omitted horizontal margins, LTR and bidiVisual, compatibility mode omitted, 11, 12, 14 and 15). A left or start table with tblInd -360 is placed exactly like its twin without tblInd, at the containing cell content edge (mirrored under bidiVisual), while +720 and a table-style tblInd 720 move it by 36pt. The negative indent is therefore ignored, not clamped to the cell edge. Center, right and end tables ignore every indent under word-table-nonleading-indent-scope. Scope: fixed tables without cell spacing inside the structures of word-table-nonleading-indent-scope, nested once in a body table cell; AutoFit or spaced nested tables, deeper nesting, other stories and other modes were not measured and keep the previous behavior.',
});

export type WordTableMarginHangScope = 'none' | 'leading' | 'all';

/** WORD_TABLE_MARGIN_HANG_SCOPE: which rows of a table outside the origin
 * observation hang the legacy left margin. */
export function wordTableMarginHangScope(input: Readonly<{
  compat: Pick<DocxCompatProfile, 'tableOriginPlacementMode'>;
  story: string | undefined;
  topLevel: boolean;
  verticalText: boolean;
  commonFrame: boolean;
  /** Every row has an authored legacy left margin and only dxa margins. */
  marginClass: boolean;
  spacing: boolean;
  outerEdgeIndent: boolean;
  ordinaryFlow: boolean;
  positioned: boolean;
  rowOverrides: boolean;
  gridSkips: boolean;
}>): WordTableMarginHangScope {
  const story = input.story;
  if (!input.compat.tableOriginPlacementMode || !input.topLevel || input.verticalText
    || !input.commonFrame || !input.marginClass || input.spacing || input.outerEdgeIndent
    || !input.ordinaryFlow || input.positioned || input.rowOverrides || input.gridSkips) return 'none';
  if (story === 'body' || story === 'header' || story === 'footer' || story === 'footnote') return 'all';
  return story === 'textbox' ? 'leading' : 'none';
}

// The table-origin observation is deliberately restricted to the exported
// mode boundaries (DocxCompatProfile.tableOriginMeasuredMode). Its placement
// scope adds an omitted compatibilityMode, which places tables like mode 14
// (tableOriginPlacementMode); WORD_FIXED_UNUSED_LEADING_GRID keeps the
// explicit modes only.

/**
 * ECMA-376 §17.4.34 / §17.4.11 give tables whose style hierarchy never
 * specifies a leading/trailing cell margin 115 twips. Word lays out 0. The
 * DOCX parser applies this fallback (parser/tables.rs, table cell margins), after
 * direct tblCellMar and the associated (or §17.7.4 default) table style.
 */
export const WORD_TABLE_UNSPECIFIED_HORIZONTAL_CELL_MARGIN = defineCompatibilityRule({
  id: 'word-table-unspecified-horizontal-cell-margin',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-cell-margin-default-and-origin',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'A left or right cell margin that neither tcMar, tblCellMar nor the table style hierarchy specifies is 0, not the 115 twips of ECMA-376 §§17.4.34/17.4.11. Windows Word 16.0.20527 controls (5000-twip single-cell tables with no styles part, or a styles part without any table style, in compatibility modes omitted/11/12/14/15): text starts at the table edge and ends at its trailing edge for default margins, tblInd 500, centered, right-aligned, bidiVisual, tblInd -300 and nested 3000-twip tables, while explicit tblCellMar 0, 300/200 and tcMar 400/100 apply as authored; a table with only tblCellMar left 200 keeps a 0 right margin. The same 0 margin (default and tblInd 500 tables, modes omitted and 15) holds in a header, a footer, an inline text box and a footnote, identically to a body control in the same document. A default Normal Table style carrying 108-twip margins supplies 108 as usual. A table style that exists but omits tblCellMar was not measured separately; it reaches the same fallback.',
});

export const WORD_EXACT_ROW_VERTICAL_CLIP_ONLY = defineCompatibilityRule({
  id: 'word-exact-row-vertical-clip-only',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/table.test.ts#clips an overflowing merged owner when every row in its span is exact',
  },
  description: 'Preserve the established exact-row overflow behavior that clips the owned vertical interval; the horizontal clip of a nested table is word-nested-table-cell-clip (a rotated cell is clipped to its edges as well: word-cell-content-clip). Library policy, no Office measurement: vertical-only clipping of exact-height rows; [MS-OI29500] §2.1.180(d) covers only the exact height.',
});

export const WORD_CELL_CONTENT_CLIP = defineCompatibilityRule({
  id: 'word-cell-content-clip',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-content-clip-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4 defines no clipping of cell content; an exact line (§17.3.1.33) or a run position (§17.3.2.24) can push an inline object past the cell. Windows Word 16.0.20625 controls (compatibility modes omitted, 12, 14 and 15; 40x30pt DrawingML pictures raised 5pt or lowered 10/15pt in exact 24pt lines; table borders none, 0.5pt and 3pt; cell margins 0 or 10pt top/bottom, table-level and tcMar; paragraph spacing 12pt before/after; atLeast 100pt rows with vAlign top/center/bottom; one, three and wrapped exact lines; a short cell beside a taller one; vertically merged, gridSpan and cell-spacing cells; exact 30/48pt rows; a row split across pages; a table in the header and in a text box; tbRl and bidiVisual cells) clip the paragraphs of each cell to one box: horizontally the cell from its left rule to its right edge (left and right margins included; a 300pt picture in a 144pt cell is cut at the cell edge, on the trailing side in a bidiVisual table too), vertically from below the top rule and top margin to above the bottom margin (paragraph spacing and vAlign slack included). The box is the cell, not the line: a picture overlapping a neighbouring line inside the cell is drawn whole, and one crossing the cell edge is cut there whichever line holds it. The same box clips text, DrawingML pictures (a 60pt picture in a 24pt line), WPS shapes, a merged cell over its whole span, a row fragment at its page top, and an exact row (to the row box). VML pictures are not clipped and overlap the table rules; floating wrapNone pictures (layoutInCell on or off) are not clipped; a nested table is clipped by its own rule (word-nested-table-cell-clip). Library scope: the left edge is the cell grid edge, because this layout paints a cell rule centred on that edge rather than inside the cell; an exact row keeps its established clip (word-exact-row-vertical-clip-only: the exact row interval, bounded horizontally by the containing flow band widened to the cell, wordExactRowVerticalClipBounds), under which its nested tables and every other drawing still paint; its paragraphs gain the horizontal cell edges for text and inline content, and a layoutInCell member of a DrawingML wp:anchor group takes only the vertical interval of that clip (wordExactRowDrawingKeepsBlockIntervalOnly, wordExactRowLayoutInCellDrawingClipBounds, applied in the page paint plan, page-layers.ts, which paints every anchored drawing of a body, header, footer or note table and which the element index follows; the story anchors of its text boxes keep the whole clip; a table in a text box story is painted directly and holds no such drawing, its anchors being inline, word-story-anchor-inline, or page-positioned, word-story-vml-page-position; Windows and Mac Word 16 PDFs of the docx-048 specimen, section B: a page-wide behindDoc layoutInCell group in an exact row runs past the cell right edge to the page edge; the row interval was not tested, the band fills it exactly; a single DrawingML picture or shape anchor, VML shapes, whose allowincell defaults to true, and anchors without layoutInCell were not measured and keep the clip); rotated cells clip all their content to the cell (exact rows to the row height within the cell edges); paint widens the clip to whole device pixels so content flush with the cell edge is not faded by a second fractional edge; hit testing, comment and find highlights and the text layer honour the same clip; VML shapes, VML text boxes and picture bullets were not measured and follow the clip (only VML pictures escape).',
});

/** WORD_CELL_CONTENT_CLIP: the box clipping a cell's paragraphs. `cell` is the
 * cell box (grid edges, top below any cell spacing); `insets` are its top and
 * bottom rules plus margins. */
export function wordCellContentClipBounds(input: Readonly<{
  cell: LayoutRect;
  topInsetPt: number;
  bottomInsetPt: number;
  exactVerticalClip?: LayoutRect;
}>): LayoutRect {
  void WORD_CELL_CONTENT_CLIP;
  const { cell } = input;
  if (input.exactVerticalClip) {
    return Object.freeze({
      xPt: cell.xPt,
      yPt: input.exactVerticalClip.yPt,
      widthPt: cell.widthPt,
      heightPt: input.exactVerticalClip.heightPt,
    });
  }
  return Object.freeze({
    xPt: cell.xPt,
    yPt: cell.yPt + input.topInsetPt,
    widthPt: cell.widthPt,
    heightPt: Math.max(0, cell.heightPt - input.topInsetPt - input.bottomInsetPt),
  });
}

/** WORD_CELL_CONTENT_CLIP: the clip of a layoutInCell floating drawing
 * anchored in an exact-row cell (page-layers.ts): the block interval of the
 * exact clip only, unbounded horizontally (Word draws a layoutInCell band past
 * the cell edges). Inline content and other anchors keep the whole exact clip. */
export function wordExactRowLayoutInCellDrawingClipBounds(exactClip: LayoutRect): LayoutRect {
  void WORD_CELL_CONTENT_CLIP;
  return Object.freeze({
    xPt: -UNBOUNDED_CLIP_HALF_WIDTH_PT,
    yPt: exactClip.yPt,
    widthPt: 2 * UNBOUNDED_CLIP_HALF_WIDTH_PT,
    heightPt: exactClip.heightPt,
  });
}

/** WORD_CELL_CONTENT_CLIP: the one measured class that takes
 * {@link wordExactRowLayoutInCellDrawingClipBounds}: a layoutInCell member of
 * a DrawingML group anchored by wp:anchor (docx-048 B). A single DrawingML
 * picture or shape and every VML shape (whose allowincell defaults to true)
 * were not measured and keep the whole exact clip. */
export function wordExactRowDrawingKeepsBlockIntervalOnly(input: Readonly<{
  layoutInCell: boolean;
  drawingMlGroupMember: boolean;
}>): boolean {
  void WORD_CELL_CONTENT_CLIP;
  return input.layoutInCell && input.drawingMlGroupMember;
}

/** Half-extent of a clip rectangle on a side that it does not bound. */
const UNBOUNDED_CLIP_HALF_WIDTH_PT = 1e6;

export const WORD_NESTED_TABLE_CELL_CLIP = defineCompatibilityRule({
  id: 'word-nested-table-cell-clip',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'nested-table-cell-clip-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.37 lets a cell hold a table wider than the cell and does not say whether the cell cuts it. Windows Word controls (180pt fixed tables in 100pt cells; 24 cases in modes omitted, 14 and 15 and 36 more in modes 14 and 15, all modes alike): a nested table that is the first block of its cell is painted past the cell, over the next cell or the page margin; one that follows anything in the cell, an empty paragraph or an earlier table included, is cut at the left and the right cell edge (left, centered and right aligned). It is decided for each table (in table, paragraph, table the first runs over and the second is cut) and for each page: a table after a paragraph is cut on the page where the row starts and runs over on the next page, which the rest of the table opens. A paragraph whose text and mark are both hidden does not count, as word-hidden-cell-paragraph-joins-next lays it out nowhere; hidden text with a visible mark, a 1pt high empty paragraph and a paragraph with only a floating shape do. In a row of exact height the first table is cut as well. First, middle and last cells, atLeast rows, cell margins 0 and 5.4pt, a content control around the table, a floating outer table, a text box, two columns and tables nested twice agree. The library cuts only the side the table passes, so a table inside its cell keeps the whole of a rule that lies on the cell edge. Not covered: a nested floating table (Word cuts one after a paragraph; the library paints it whole). An anchored drawing inside a cut table is not cut.',
});

/** WORD_NESTED_TABLE_CELL_CLIP: the clip of a nested table that spans
 * `leftPt` to `rightPt`, from the left cell edge, or undefined where the cell
 * does not cut it. `opensCell`: no block with flow of this page precedes it. */
export function wordNestedTableCellClipBounds(input: Readonly<{
  cellWidthPt: number;
  leftPt: number;
  rightPt: number;
  opensCell: boolean;
  exactRow: boolean;
}>): LayoutRect | undefined {
  void WORD_NESTED_TABLE_CELL_CLIP;
  if (input.opensCell && !input.exactRow) return undefined;
  const cutsLeft = input.leftPt < 0;
  const cutsRight = input.rightPt > input.cellWidthPt;
  if (!cutsLeft && !cutsRight) return undefined;
  const xPt = cutsLeft ? 0 : -UNBOUNDED_CLIP_HALF_WIDTH_PT;
  return Object.freeze({
    xPt,
    yPt: -UNBOUNDED_CLIP_HALF_WIDTH_PT,
    widthPt: (cutsRight ? input.cellWidthPt : UNBOUNDED_CLIP_HALF_WIDTH_PT) - xPt,
    heightPt: 2 * UNBOUNDED_CLIP_HALF_WIDTH_PT,
  });
}

/** WORD_CELL_CONTENT_CLIP: a VML inline picture (an image run without
 * DrawingML provenance) is painted outside the cell clip. */
export function wordCellContentClipEscapesInlinePicture(input: Readonly<{
  chart: boolean;
  listLabel: boolean;
  inlineObjectOrigin: 'drawingml' | 'vmlStaticTextbox' | undefined;
}>): boolean {
  void WORD_CELL_CONTENT_CLIP;
  return !input.chart && !input.listLabel && input.inlineObjectOrigin === undefined;
}

export const LIBREOFFICE_KEPT_ROW_OVER_PAGE = defineCompatibilityRule({
  id: 'libreoffice-kept-row-over-page',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'libreoffice-kept-row-over-page',
    application: 'LibreOffice',
    version: '26.8.2.2',
    platform: 'macOS (headless PDF export)',
  },
  description: 'A producer whose rows keep together (ProducerDocumentSettings.__plainTableRowPagination) keeps a table row on one page, and its format does not say what happens when no page holds it. LibreOffice moves the row to the next page and cuts it there between its lines, below repeated header rows too: after 20 lines and a row, a row of 100 lines of 10pt on a page of 742pt holds 74 of them on the page after and 26 on the next one. In docx-146 converted by LibreOffice a row of 63 lines leaves 60 on the first page and 3 below the header of the second. A header row that no page holds and that may break is not moved first: after 20 lines, one of 100 lines holds 52 on that page and 48 on the next. A row of a floating table keeps the clip.',
});

export const WORD_OVER_PAGE_CANT_SPLIT_CLIP = defineCompatibilityRule({
  id: 'word-over-page-cant-split-clip',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.120',
  },
  description: 'A cantSplit row (§17.4.6) taller than a page band cannot be kept on one page. The Microsoft note states that Word then cuts the row off instead of continuing it; Windows Word (16.0.20625) PDF controls measure what that means by compatibility mode (#2505): a 200x140pt page with 20pt margins, exact 10pt lines, cantSplit rows of automatic height with 11 and 25 lines. In both modes the row first moves to a fresh page when it does not start one. Compatibility mode 15: cantSplit is then ignored; the row is fragmented line by line exactly as the same row without cantSplit (10 + 1 lines, 10 + 10 + 5 lines; with a header story covering every later band, 15 lines flow as 10 then one per page below the story), below a repeated header row and inside a nested table as well, and nothing is cut off. Without a compatibility setting (an earlier mode): the row is placed whole, once, from the band start past the band end; it is not clipped at the band end (the 11-line row shows all its lines, 10pt into the bottom margin; the 25-line row runs to the page edge, and its remaining lines are on no page); it has no continuation and its overflow takes no page, so the next row starts the next page. Below a repeated header row the header is kept and the row is placed whole under it. A nested cantSplit row that no band holds makes the row that holds it one whole fragment in the same way, the rows of the nested table after it included. atLeast rows behave as rows of automatic height. Rule (table-pagination.ts takeTableFragmentPass, materializeFragment; DocxCompatProfile.overBandCantSplitRow): for an ordinary in-flow body table and the tables nested in it, a cantSplit row of automatic or atLeast height that a band no fresh page enlarges does not hold is fragmented as a splittable row in mode 15, and before mode 15 placed whole and unclipped in a fragment that charges its band. A row of exact height in either mode is decided by word-over-band-exact-row where that rule applies, and otherwise kept as before (clipped at the band end). Unmeasured, kept as before (the row clipped at the band end): a table in a header, footer, note or text box story and a floating or vertical upright table; before mode 15, a row that holds such a nested row and was already continued from an earlier page. Authored modes 11, 12 and 14 are not measured and follow the omitted mode. The part of a whole row that lies past the band still counts one continuation page before a following authored page break (word-over-page-cell-break-occupancy) and never more than one, so the rows and paragraphs after it start on the next page however far it runs past the band, as measured; how many pages an authored page break then skips when the row runs more than one band past the page is not measured.',
});

/** Consumed by table-pagination.ts takeTableFragmentPass (the row) and
 * holdsOnlyHeaderRows (the rows before it). */
export const WORD_HEADER_ROW_KEPT_WHOLE = defineCompatibilityRule({
  id: 'word-header-row-kept-whole',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-177-positioned-tables-mode-14',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.49 repeats a header row on each page and §17.4.6 lets a row without w:cantSplit break across pages; neither says whether the first occurrence of a header row breaks. Word for Windows never breaks one that a fresh page holds (docx-177, mode 14: a header row of four lines with room for two starts the next page; PDFs of ten synthetic tables in modes 14 and 15, 19 lines a page). A header row of 12 lines with room for 7 starts the next page, where the same row without w:tblHeader has 7 lines on the first page and 5 on the next. Of two header rows of 4 and 8 lines with room for 8, mode 14 leaves the first at the foot of the page and mode 15 moves both. A header row of 26 lines, more than a page holds, starts a fresh page too; mode 15 continues it there as an ordinary row (19 and 7 lines), mode 14 places it whole and what the page does not show is on no page. That is what a w:cantSplit row does (word-over-page-cant-split-clip). A body row below a header row that fits still breaks. The other header rows do not matter to this: in mode 15 the whole table moves also where no page holds its header rows together (4 and 8, 8 and 4, 2 and 14 lines or 14 rows of one line, on pages of 10 lines), and header rows alone fill the rest of the pages (Windows PDFs of 12 tables in both modes). Rule: a header row at the start of the table of automatic or atLeast height is kept as a w:cantSplit row is, in body tables that are not nested. Word keeps the header rows of a nested table whole too (one of 5 lines and two of 2 and 4 lines, both modes), which is not reproduced. Modes 11 and 12 and an omitted mode are not measured and follow mode 14.',
});

/** Consumed by table-pagination.ts takeTableFragment
 * (repeatedHeadersLeaveNextUnitOut) through
 * TableFragmentContext.repeatedHeaderRowAdmission. */
export const WORD_REPEATED_HEADER_ROW_ADMISSION = defineCompatibilityRule({
  id: 'word-repeated-header-row-admission',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2505-repeated-header-row-admission',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.49 repeats the header rows of a table at the top of each page it continues on, and does not say what happens when they leave no room for the content below them. Windows Word PDF controls (#2505; a 200x140pt page with a 100pt body band of exact 10pt lines) show that the repeated header rows are all or nothing on each page, never split, shortened or clipped, and that the test differs by compatibility mode. In compatibility mode 15 they are repeated only when the next unit of the table fits below them: the next line of a row that may split, or the whole rest of a cantSplit row, also of one that is itself being fragmented because no band holds it. Otherwise that page is laid out without them from the band start (a 61pt header row above a 40pt cantSplit row, 101pt in a 100pt band, is left out; a 60pt one is kept), and they return on a later page as soon as the test passes. Before mode 15, or with no compatibilityMode, they are repeated whenever the header rows themselves fit the band, and the row below them is placed there and runs past the band. The first header rows, where the row below them starts on the next page, go there with it in mode 15 and stay alone at the end of the page in modes 12 and 14 (Windows Word 16.0.20625, 85 cases per mode: one, two and tall header rows above a row with an atLeast or automatic height, cantSplit or longer than a page; in mode 15 they move once, also where the next page does not hold them and the minimum of the row, and then stay alone). Rows that are no header rows do not move, nor do header rows above them. An automatic header row taller than the band is fragmented there like a body row in mode 15 (before: word-header-row-kept-whole) and not repeated afterwards. Rule (table-pagination.ts takeTableFragment), for an ordinary in-flow body table (the tables nested in it repeat no header rows: word-nested-table-header-rows-once), on a band the next page does not enlarge: in mode 15 the fragment selected with the repeated header rows is replaced by the one without them when the first source row below them is clipped at the band end, exceeds the band, or is a cantSplit row whose rest the fragment does not complete. Before mode 15 the header rows are kept as selected, and library-over-page-table-cell-unit-clip keeps leaving them out only where the content below them would start at or past the clip and be painted on no page (Word paints it past the band; the clip is library policy; without compatibilityMode a band-filling 100pt header repeats with one whole row of 2, 4 or 1 lines below it per page, provided that row starts on the page). Round 3 (#2505): for a 110pt line with a footnote reference below an 84pt header row, mode 15 drops the repeated header, paints the line from the band top and places the note alone on the next page. Without a mode the header stays, the line runs past the page edge, and the note starts on the following page, but not alone as in mode 15: that page goes on with the body, without the header rows (the next row at the band start, the paragraph after the table below it), and has the note at its foot. Public specimen docx-145 (Word for Windows), where the line ends the document, has the note on the next page too, with nothing above it; Word draws the continuation separator there, the library the ordinary one. Not measured without a mode: a note longer than the following page, which the ordinary footnote queue continues as any carried note, and several footnoted rows of this kind in a row. An exact row that word-over-band-exact-row places past the band below repeated header rows is a next unit that does not fit below them, so in mode 15 they are left out (Windows Word controls of an exact 120pt and 250pt row below a 20pt header row on a 100pt band, in the outer table and nested); before mode 15 they are kept above it. Unmeasured, kept as before in every mode: an exact row below repeated header rows that the over-band exact-row rule does not place (a vertically merged row, a row that refers to a footnote), and every other table context (floating, note, story-narrowed page start).',
});

/** Consumed by table-pagination.ts takeTableFragmentPass (the row's
 * placement), partialRow (a row holding such a nested row) and
 * repeatedHeadersLeaveNextUnitOut, through
 * TableFragmentContext.overBandExactRow. */
export const WORD_OVER_BAND_EXACT_ROW = defineCompatibilityRule({
  id: 'word-over-band-exact-row',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2505-over-band-exact-row',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.80 gives a row of exact height that height whatever its content, and does not say what happens when a page band does not hold it. Windows Word PDF controls (#2505; a 200x140pt page with a 100pt body band of exact 10pt lines, each in compatibility mode 15 and with no compatibilityMode) show that Word keeps such a row as one unit and never cuts it between its lines as it cuts a row of automatic height. A row that fits a fresh band moves there whole (an exact 20pt row with 10pt left). A row that no fresh band holds (exact rows of 20pt in a 10pt band, 120pt and 250pt in the 100pt band, with or without cantSplit) moves to a fresh band when it does not start one (after three 10pt paragraphs it starts page 2) and is placed whole there, once: it has no continuation and its overflow takes no page, so the next row starts the next page. Compatibility mode 15 paints it unclipped past the band to its exact height or the page edge (the 120pt row 20-140pt with all 12 lines; the 250pt row to the page edge, its later lines on no page). Without compatibilityMode it is clipped at the band end (the 120pt row shows lines 1-10), except a row of the outermost table placed below repeated header rows, which is painted past the band end from its top for the height of a band (a 40pt row below a 61pt header row at 81-121pt, whole; 120pt and 250pt rows below a 20pt header row at 40-140pt, to the page edge; on a 720pt band, an exact 840pt row below a 12pt header row shows its first 720pt, 60 lines, and not the four more lines the page would hold below the bottom margin, in Windows and Mac Word PDFs of the docx-115 specimen). Repeated header rows (§17.4.49) follow word-repeated-header-row-admission with the exact row as the next unit at its exact height: mode 15 leaves them out on the page where the row does not fit below them (the 40pt row below the 61pt header row, the 120pt and 250pt rows below the 20pt one: those pages start with the row, and the header rows return on the next page), and without compatibilityMode they are kept above the row. In mode 15 a table that ends on such a page ends the page, and what follows starts the next page (the 40pt row and the last row on page 2 without the 61pt header row, the paragraph after the table alone on page 3). Word does the same after every page whose header rows mode 15 leaves out (a paragraph, an empty 1pt paragraph or a second table after the table, below cantSplit and auto rows as well); here it is applied only where an exact row left them out, and the other admissions keep the boundary they had. A nested exact row is a unit of the row that holds it: in mode 15 an exact 120pt nested row is placed whole and unclipped to the page edge and the next nested row, the rest of the outer row and what follows start the next page; a nested exact 90pt row that does not fit below a 20pt outer header row leaves the outer header row out in mode 15. Without compatibilityMode a nested exact row past its band is clipped at the band end, below an outer repeated header row as well (40-120pt, the ninth line hidden). Rule (table-pagination.ts takeTableFragmentPass, partialRow, materializeFragment, repeatedHeadersLeaveNextUnitOut; DocxCompatProfile.overBandExactRow): for an ordinary in-flow body table and the tables nested in it, a row of exact height that the band left does not hold asks for a fresh band while one can give it more room, and on a band no fresh page enlarges is selected whole: `unclipped` (mode 15) charges the band and paints past it, and the row holding a nested one continues on the next page with the unit after it; `band-clip` (an earlier or omitted mode) clips at the band end with no further page, except a row of the outermost table below repeated header rows (`clip-from-row-top`), which charges the band and is painted from its top for the height of a fresh band. A nested row is clipped at its own band end, which ends where the row that holds it is cut at the outer band end (40-120pt below a 20pt outer header row). Kept on the earlier path, outside this rule: a row any of whose cells opens or continues a vertical merge (§17.4.84; Word continues the merged content the row does not show in the following rows of the merge, and where that continuation starts for a row taller than the page is not yet measured), and, in every mode, nested or not and below repeated header rows or not, a row whose content refers to a footnote: the rule asks this first (an early-exit walk with a cached answer per table) and decides nothing for such a row, nor for anything it holds. Any row, of any height and at any depth, whose content refers to a footnote (the blocks of its cells and the positioned tables they host, and what those hold at any depth: nested and positioned tables, text boxes, drawings) is taken with the rule off for everything it holds (every cell and nested table, at any depth, on every page of the row; table-pagination.ts exactRowSubtreeContext), so the outermost row that holds a reference decides, and an exact row in a sibling cell of a footnoted one keeps the earlier path as well. Word places those notes in ways the note admission does not model yet, and they are left to a follow-up: in mode 15 it moves the note to the foot of the next page; without compatibilityMode, with a footnote on the first line of a nested exact row, it keeps the note at the foot of the band on that page and still clips the row at the band end, painting the note over the row (lines 1-10 of 12 shown, line 10 under the note). A row at a story-narrowed page start before mode 15 follows word-story-narrowed-band-row-first-unit as before. Every other table context (floating, note, header and footer stories) and a model under the producer setting __plainTableRowPagination are unmeasured and keep the earlier path. Authored modes 11, 12 and 14 are not measured and follow the omitted mode.',
});

/** Consumed by table-pagination.ts partialRow. */
export const WORD_OVER_BAND_AT_LEAST_ROW = defineCompatibilityRule({
  id: 'word-over-band-at-least-row',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-127-adjacent-tables-over-page-row',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.37 makes an atLeast row height a minimum and does not say what happens when no page holds it. Word for Windows (public specimens docx-127 and docx-125, compatibility mode 15: rows of at least 840pt on a 720pt band, without cantSplit) starts such a row on a fresh page and gives it the height of the band: its bottom rule is drawn at the band end, its content is aligned (§17.4.83, bottom measured) in that height, and the next row starts the next page. The second of two vertically merged rows ends the same way. The first one, whose merge goes on in the next row, does not: its side rules run past the page edge with no rule at the band end; the library keeps the band-end clip there (library-over-page-table-cell-unit-clip). Rule (partialRow): an ordinary in-flow body table on a page of one column in mode 15, a row whose content the band holds. Two cases take the rule and are not measured: a cantSplit row, which mode 15 fragments as a splittable one (word-over-page-cant-split-clip), ends at the band as well; a row below repeated header rows does not fit below them, so they are left out (word-repeated-header-row-admission) and the row ends at the band of that page. Not measured and kept on the clip: the other modes and a row that refers to a footnote.',
});

/** Consumed by table-pagination.ts partialRow (the selection),
 * selectCell (a nested unit ends its cell), materializeFragment (the
 * unclipped paint) and repeatedHeadersLeaveNextUnitOut, through
 * TableFragmentContext.overBandCellUnit. */
export const WORD_OVER_BAND_CELL_UNIT = defineCompatibilityRule({
  id: 'word-over-band-cell-unit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2505-over-band-cell-unit',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.6 lets a row continue across pages and defines nothing for a row whose next unit (a line, the first row of a table nested in a cell) no page band can hold. Windows Word PDF controls (#2505; a 200x140pt page with 20pt margins, exact 10pt lines, each case in compatibility mode 15 and with no compatibilityMode) show that Word clips none of it at the band end. Compatibility mode 15, a 4pt band (a header and a footer story narrow the 100pt margin band, and margins alone as well): each unit is placed alone at the band start, painted unclipped past the band over the footer story and charging the band, and the next unit starts the next page: three one-line rows on three pages, the paragraph after the table on the fourth; a row of three or five lines one line a page, with or without cantSplit; a row of three lines in a cell with a 5pt bottom margin one line a page, each fragment 15pt (the margin repeats on every fragment); cells with 4pt top and bottom margins 18pt; a nested table of three one-line rows one nested row a page, the paragraph that ends the outer cell on a page of its own, and the next outer row on the page after; the same after a nested exact row painted past the band (word-over-band-exact-row) with outer top margins of 0, 3, 4 and 5pt. A single 150pt line on a 100pt band is painted 20-140pt and the next row starts page 2, in both modes. A cell of lines of 10, 150 and 10pt (or 150 then 10pt) below exact header rows of 60, 95 and 100pt (round 6, all with repeated header rows): in mode 15 each line is placed on its own, the 150pt line alone and unclipped to the page edge, without the header rows where it does not fit below them (word-repeated-header-row-admission), the 10pt lines with them where they fit. Without compatibilityMode Word places such a row differently: a row that starts at such a band and whose next unit it does not hold is placed whole, once, unclipped, its lines past the page edge on no page, the next row on the next page; below repeated header rows (§17.4.49) a 100pt auto header row is repeated with one row of 2, 4 or 1 lines below it a page, exact 95pt and 100pt header rows with the whole row of 10, 150 and 10pt lines below them, and below a 60pt header row the rest of the row after the 10pt line that fits is placed whole on the next page. What follows such a row (round 6, a one-line or three-line row on a 4pt band and a 150pt line on a 100pt band): in mode 15 a paragraph holding w:br type="page" and an empty paragraph ending a nextPage section each give the text after them the second page after the last unit, pageBreakBefore the next; without compatibilityMode, after a row placed whole, the w:br gives the second page, pageBreakBefore and the section mark the next. Rule (table-pagination.ts partialRow; DocxCompatProfile.overBandCellUnit): for an ordinary in-flow body table on a page of one column, a row whose next unit the band does not hold, on a band no fresh page enlarges (a fresh page with the header rows that repeat there), is selected as follows instead of the band-end clip of library-over-page-table-cell-unit-clip. Mode 15 (`unclipped`): that unit is retained alone, painted unclipped past the band, the fragment charging the band and its overflow one continuation page at most, so the next unit starts the next page and an authored break or a nextPage section mark right after it starts the page after that continuation page (word-over-page-cell-break-occupancy); a unit of a nested table, or a nested exact row painted past the band, ends the outer cell on its page. Except for word-repeated-header-row-admission, without compatibilityMode the placement Word makes is not reproduced yet: the row keeps the band-end clip of library-over-page-table-cell-unit-clip. The rows that take the rule are decided once per row, for its first fragment and every continuation: rows of one cell, no cell spacing, no vertical merge and top alignment, whose every unit, from the first, is taller than the content band a fresh page gives the row alone, or, in a table whose leading rows repeat as header rows, whose cell is laid out as the controls are (paragraphs only, each with lines, no space before or after, no hidden paragraph, no top or bottom cell margin). Kept on the earlier path, the clip: a row any unit of which a fresh band holds (a 150pt line among 10pt lines: the mixed-height controls all have header rows); below them, a cell with a top or bottom margin, space before or after, or a hidden paragraph; a cell holding a nested table among units a fresh band holds, a row of several cells, with cell spacing or a cell aligned other than at the top, a layoutInCell drawing taller than the band that the recovery leaves out (Word clips the row there, docx-085), a row that opens or continues a vertical merge, a row whose content refers to a footnote and all it holds (except the single over-page line under word-repeated-header-row-admission), a page that holds a section of several columns, a page that holds a committed footnote reserve (the note band begins below the row), every other table context, and every row before mode 15 (a story-narrowed page start places those by word-story-narrowed-band-row-first-unit). Not reproduced: in mode 15, the paragraph after a table whose last page left the header rows out is on a page of its own in Word, here below the last row. A model under the producer setting __plainTableRowPagination keeps the clip. Every control without compatibilityMode has none authored (no settings part, or one without the setting); an authored mode other than 15 (11, 12, 14: unmeasured) keeps the clip as well.',
});

/** Consumed by table-acquisition.ts acquireRetainedTable (the row inputs of
 * a cell-owned table) through DocxCompatProfile.nestedTableHeaderRows. */
export const WORD_NESTED_TABLE_HEADER_ROWS_ONCE = defineCompatibilityRule({
  id: 'word-nested-table-header-rows-once',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2505-nested-table-header-rows',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.49 repeats the rows marked tblHeader at the top of each page a table continues on and does not except a table nested in a table cell; [MS-OI29500] has no note on it. Windows Word PDF controls (#2505; a 200x140pt page with a 100pt body band of exact 10pt lines, each in compatibility mode 15 and with no compatibilityMode, with identical results) show that a nested table never repeats them: a nested table of one header row and 30 one-line rows in a table without header rows shows the header row once, where the nested table starts, and ten rows on each later page; so does one with two header rows; in a table whose own header row repeats on all five pages, the nested header row is shown once, on the page where the nested table starts in the middle of its cell, and nine nested rows follow below the outer header row on each later page; of two nested tables in cells side by side, one with a header row and one without, the rows stay level on every page; a nested cantSplit row that would fit below one of an outer and a nested header row but not below both is placed whole below the outer one alone. A header row of the outermost table repeats with everything it holds, a nested table and that table\'s own header row included. Rule (table-acquisition.ts acquireRetainedTable): the rows of a table owned by a table cell, at any depth and in every story, are never repeated header rows; where the nested table starts they are laid out as its ordinary rows. Only the outermost table of a cell hierarchy repeats header rows, which is what word-repeated-header-row-admission and word-over-page-cant-split-clip decide for. A table that is the root of a text box story inside a cell is not cell-owned and is unmeasured.',
});

/** Consumed by table-pagination.ts partialRow (the re-selection, the
 * over-band authored track, and the selection every enclosing row keeps:
 * TableFragmentResult.wholeSource), takeTableFragment (header rows taller
 * than a fresh band),
 * nestedTableFragmentContext (a nested table's own fresh band) and by the
 * containment limit of table.ts measureTableCellBlockFlowHeightPt. */
export const LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP = defineCompatibilityRule({
  id: 'library-over-page-table-cell-unit-clip',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/table-pagination.test.ts#clips an over-page first cell line on a fresh page and continues the cell on the next page',
  },
  description: 'Library policy, applied in every compatibility mode (the row growth is Office-evidenced, the rest is not measured): ECMA-376 §17.4.6 lets a splittable row continue across pages but defines nothing for a cell unit that no page can hold. When a row fragment on a fresh band (nothing but repeated header rows above it, so relocating cannot gain space) would otherwise select nothing, whether because no cell progresses or because word-parallel-paragraph-row-cut rejects a cut that leaves a blocked paragraph cell behind, the row is re-selected once: a layoutInCell containment interval (§20.4.2.3) whose own extent exceeds the fresh content band stops charging admission, so the text around its drawing keeps flowing, and a first line or block still taller than the band is retained alone. The recovered cells are materialized as admitted: a left-out containment interval does not offset the text below a drawing that starts above it, but grows the row to the band when the own height of the drawing exceeds the band (a small drawing placed far down does not), as Windows and Mac Word 16 PDFs of the docx-085 specimen show (a 66-line cell float on a 60-line page fills the page band and is clipped there), and the cells are laid out from their top because a centered or bottom vAlign (§17.4.83) would align against the over-band row, so every admitted line is painted inside the band. The fragment is clipped at the band end and its remaining content continues on the next page; for an ordinary in-flow body table on a page of one column in compatibility mode 15, word-over-band-cell-unit replaces that clip (Word controls). The same holds at every nesting depth: the fresh band of a nested table is the content band of its cell on a fresh page (the page band less every enclosing cell margin, row rule, cell spacing and repeated header row), the re-selection governs only the cell units of the row itself, so a table nested in a recovered cell recovers in its own band, and every enclosing row and table materializes a recovered or clipped fragment exactly as selected instead of its source layout, whether or not the row completes; floating-table anchors are resolved against the same placement. Content below the band end (part of an over-band unit, or of a drawing) is not painted. This is a recovery from an otherwise non-converging pagination, not a claim about Word or the specification beyond the row growth for a downward-extending anchor that docx-085 shows (growth for an anchor reaching above its paragraph is library policy); the warning channel is reserved for caller opt-outs, so it reports nothing. In an exactly empty body interval (a header or footer covering the body area leaves the page zero extent, #2443; the next page decides for itself; a positive extent, however small, keeps the clipped pagination above) a clip would paint nothing and the hidden overflow could be charged to no page, so an ordinary in-flow body table there is placed one whole row per page: the row is selected against a band equal to the retained table extent plus the current row height, so it and every table nested in it are laid out as on a page with room, and it is painted unclipped at the interval start with no flow extent, as a body paragraph line there is. Each fragment holds exactly one logical row: a row continued from an earlier page with a band ends its page, and a zero-height row takes its own. Header rows are not repeated (a repeated header would be the one unit of every page); a table reached on a page that already holds content, or continuing after a row, starts the next page, never the next column (every column shares the empty interval); the content after the table starts on the next page. The interval start can lie at or below the page bottom (a header taller than the page), where the row, like a body paragraph line there, is not visible; the docx-095 Windows Word PDF draws no body text in that case either. The hidden overflow of a fragment clipped on a page that has a body band (word-over-page-cell-break-occupancy) stops being charged at a page whose body interval has zero extent, and the content after the table continues from the last page with a band. That placement is library policy chosen to match the paragraph case (pinned by header-footer-frame.test.ts, body tables under headers and footers taller than the body area). Related Windows Word controls do not cover an empty interval but agree with the whole-row choice: a positive band that a header or footer narrows below a row is word-story-narrowed-band-row-first-unit. The same recovery covers two inputs that no page could otherwise place (#2495), for an ordinary in-flow body table in every mode: a row whose content a fresh band holds but whose authored atLeast track (§17.18.37) does not, or an exact one (§17.4.80) that word-over-band-exact-row leaves on this path, is clipped at the band end like an over-band unit (its cells laid out from their top) but charges the flow only that band, as at a story-narrowed page start: its overflow takes no further page; beside footnotes it is clipped again at the band its notes leave; and leading header rows (§17.4.49) taller than the margin band of the section (which a header or footer only narrows, so no page offers more) by their authored exact or atLeast heights alone (which no width or page changes) are not repeated, so the rows after their first occurrence are paginated without them; other header rows that the band does not hold ask for a fresh page only while the next page offers a taller band, as a source row does, and are otherwise left out of that one fragment, in every table context (#2501): an auto header row whose content exceeds every band, or a header row that fits the margin band but not the band a header or footer leaves, so every page places a source unit and the pagination ends. On such a band, header rows that crowd out the source content below them are left out of the fragment as well: content selected against the space they leave that would start past the clip end in some cell, at any nesting depth, and never be painted, or a fragment advancing past the band (header rows above a unit they leave partly painted, clipped, are kept). A table nested in an ordinary in-flow body table on a page no story narrows at its start clips an over-band authored track in its own fresh band in the same way, and its body row, beside footnotes, is clipped again at the band its notes leave (#2501). In compatibility mode 15 word-over-band-at-least-row replaces the clip of an atLeast row.  The band-end clip itself is decided in one place, when the page-local geometry of a fragment is materialized (table-pagination.ts materializeFragment), for every selection path: an ordinary in-flow body fragment that would still exceed a band no fresh page enlarges (cell margins of §17.4.68 taller than the band, a vertically merged continuation whose track is resolved only in the fragment, a spanned, exact, atLeast or cantSplit row) is clipped there after trailing whole rows were given back, and its hidden extent takes no further page; only a recovered unit taller than the band, in a row whose own box fits the band, keeps its hidden overflow.',
});

/** Consumed by body-paginator.ts (storyNarrowedPageStart, and the page end
 * after AcquiredTableBlock.endsPhysicalPage), body-table-measurement.ts
 * (TableFragmentContext.narrowedBodyBand) and table-pagination.ts
 * takeTableFragment. */
export const WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT = defineCompatibilityRule({
  id: 'word-story-narrowed-band-row-first-unit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2483-header-footer-narrowed-band-table',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0)',
    platform: 'Windows',
  },
  description: 'A header or footer that extends past its margin narrows the page body interval (§17.6.11). Before compatibility mode 15, at the start of a page with such a narrowed but positive interval, Word places a body table row that the interval does not hold whole at the interval start, in the first column, unclipped and past the band; its overflow takes no further page, and the page ends there: the next row, or the content after the table, starts the next page, and the remaining columns of the page stay empty. Evidence (#2491): Windows Word PDF controls without settings.xml, a 140x200pt page with 10pt top and bottom margins, 5pt header and footer distances, Arial 10pt auto-spaced lines, an 8-line header and an 8-line footer (both shown whole, word-header-footer-displayed-extent) leaving a band of about 6pt from y 97.8pt, and a body of a 3-row bordered table then a paragraph. One-line rows: each row whole at the band start, one per page, the paragraph on page 4. First row a header row (§17.4.49): the same pages; the header row is not repeated above the second and third rows. First row of three paragraphs: its three lines on page 1 at 97.8pt, 109.4pt and 120.9pt, then one row per page. Two 55pt columns and a 50pt table: every row in the first column, one per page; the second column is never used, and the two lines of the paragraph that follows are one per page in the first column as well. Exact rows of 150pt and of 250pt (the second taller than the page): each whole at the band start, one per page. Rule (table-pagination.ts takeTableFragment), for the fragment of an ordinary in-flow body table that starts a physical page in the first column the page populates (nothing is placed on the page, the cursor is at the start of the body interval, no column of the page is left behind: body-paginator.ts storyNarrowedPageStart) whose interval the header or footer that page shows narrows below the margins of the section that owns the page, where the next page offers no taller band: the ordinary pagination stands whenever its fragment lies within the band unclipped (rows that fit, a row cut at a line the band holds, repeated header rows above them). When it does not, the repeated header rows are left out and the question is asked again. When the band still does not hold the first unit of the row, the whole logical row is placed alone at the band start, of any height and line count, laid out as on a page with room, unclipped; it charges the flow the band, and the page ends with it. Body paragraph lines in such a band are already placed one per page in the first column by the ordinary pagination, in every mode. Unmeasured, chosen here: a band that holds some rows or lines keeps the ordinary pagination for them (the controls measure only a band that holds no row); header rows the band holds are left out only above a row whose first unit the band does not hold below them; a cantSplit row is placed whole as any row is. Unmeasured, kept exactly as the ordinary pagination (clipped at the band, hidden overflow charged to the following pages, or, in mode 15 on a page of one column, placed by word-over-band-cell-unit): a table that starts a later column of the page (after a column break or a nextColumn section start); a table reached below other content of its page or pushed down by a float (it starts the next page, where the rule applies); a fragment that admits footnotes, or a page that already holds some (their area starts at the band end, where a row painted past the band would lie over them): it keeps the clip, but like the whole row it charges no hidden continuation page, repeated header rows that leave the band no room to paint the row below them stay left out, a row whose authored track exceeds the band is clipped at the band end, and a fragment whose notes do not fit beside it is clipped again at the band the notes leave, when they leave one; a page followed by a page with a taller band (the table moves there); a floating, vertical upright or owner-segmented table; a row that begins with a nested table (the nested table is clipped in its own cell band, one nested row per page); compatibility mode 15, whose ordinary pagination places such rows by word-over-band-cell-unit, and a producer that shows stories whole (compat-profile.ts storyNarrowedBandRowFirstUnit). Every path of this rule runs only at such a page start; any other page, in every mode, keeps the ordinary pagination. The reserve-free first layout pass, which opens every page with the band of its margins, recognises the page by measuring its stories, and only for a fragment that band cannot place. An exactly empty interval keeps library-over-page-table-cell-unit-clip, which places its rows the same way.',
});

/** Gated by DocxCompatProfile.repeatedHeaderRowFields and applied by
 * table-pagination.ts takeTableFragment (TableFragmentCursor.headerPages),
 * rowForOccurrence and layoutNestedWholeAt (tables nested in the row),
 * materializeFragment and table-acquisition.ts layoutTableFragment (rotated
 * cells),
 * body-table-measurement.ts measureOwnerSegmentedTable (owner segments) and
 * production-body-layout.ts reacquireBodyTableBlock. */
export const WORD_REPEATED_HEADER_ROW_FIELD_COPY = defineCompatibilityRule({
  id: 'word-repeated-header-row-field-copy',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2505-repeated-header-row-page-field',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'A table header row (w:tblHeader, §17.4.49) repeated at the top of a later page shows the PAGE field (§17.16.5.44) result of the page the table starts on: Word repeats the row as first laid out and does not evaluate the field again for the page of the repetition, so the row has the same lines and height on every page. Evidence (#2505): Windows Word PDF controls on a 200x140pt page with 20pt margins, page numbering started at 9 (w:pgNumType), Noto Sans 8pt on exact 10pt lines, a fixed table whose header row holds "Pg " and a PAGE field in a column that "Pg 9" fits and "Pg 10" does not. In compatibility mode 15, header rows of 80pt, 90pt and 100pt: every repetition prints "Pg 9" on one line, on pages numbered 10, 11 and 12 as well, and the header height never changes (two body rows per page below the 80pt header, one below the 90pt header). Without compatibilityMode the 80pt and 90pt rows give the same pages (controls 016, 017). With the field in a one-row table nested in a 70pt header row, every repetition prints "Pg 9" and the table takes three pages, in mode 15 and without compatibilityMode alike (controls 018, 019). Specimen docx-110 (Word for Windows and Mac): the header row reads "starts on page 9" on all three pages. Rule: a paragraph of a repeated header row, and every paragraph of a table nested in flow at any depth in it, is laid out with the page number and number format of the physical page that holds the first occurrence of that header row (chosen here, unmeasured: when the leading header rows start on different pages, each row keeps its own page, the page it first showed); the first occurrence, and a PAGE field in any row that is not a repeated header row, take the number of their own page. A rotated cell laid out again at the line length of a fragment keeps the page of its row. A table split into owner segments carries the pages from segment to segment, and so does a group of adjacent tables (§17.4.37). Fields whose result is the same on every page of the document or section (NUMPAGES, SECTIONPAGES) are unaffected either way. Only the outermost table repeats header rows (word-nested-table-header-rows-once). Not applied, unmeasured: a positioned table (§17.4.57) anywhere inside a repeated header row, which its final frame resolves for the page of the repetition, with the fields of that page; a table in a footnote or endnote; and a model under the producer setting __plainTableRowPagination (the OpenDocument reader: OpenDocument 1.3 part 3 §9.1.7 repeats header rows and §7.3.4 shows the current page number, with no copy).',
});

export const WORD_OVER_PAGE_CELL_BREAK_OCCUPANCY = defineCompatibilityRule({
  id: 'word-over-page-cell-break-occupancy',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'over-page-cell-followed-by-authored-break',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'A table-cell paragraph taller than the body band counts its invisible continuation page before a following authored page break. A fitting paragraph does not. This holds with and without cantSplit; without the authored break, the next paragraph starts at the top of the continuation page. Tested at 500pt and 800pt against a 648pt body band, so farther overflow remains an inferred geometric extension.',
});

/** Consumed by body-table-measurement.ts keptTableLead. */
export const WORD_KEEP_NEXT_BEFORE_TABLE = defineCompatibilityRule({
  id: 'word-keep-next-before-table',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-keep-next-rows',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.15 keeps a paragraph on the page of the next paragraph and does not say how much of a table that is. Word keeps it with the part of the first row that the page takes: 34 cases per mode (12, 14, 15), one or two such paragraphs with 5 to 80pt left below them, above rows of automatic and atLeast height, exact, cantSplit, longer than a page, and below repeated header rows. The paragraph stays above one line of a row that is cut, and moves where the page takes nothing of the row: a cantSplit or exact row that does not fit, an atLeast minimum that does not fit, no room for a line, or in mode 15 no more than the header rows. Not measured, kept as before (the whole first row): a first row that refers to a footnote, floating tables and tables of vertical sections.',
});

/** Consumed by table-pagination.ts takeKeptTableFragment and, at the end of a
 * table, by body-paginator.ts nextBlockStartsBelow. */
export const WORD_KEEP_NEXT_ROW = defineCompatibilityRule({
  id: 'word-keep-next-row',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-keep-next-rows',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.15 does not say what w:keepNext means for the paragraphs of a table row. In Word the first paragraph of the first cell decides for its row: such a row is not cut, and the next row, or the paragraph after the table, starts on its page. 39 cases per mode (12, 14, 15), equal: with w:keepNext on that paragraph alone the row moves as with it on every paragraph; with it only on the last paragraph of the cell, or only in the second cell, the row is cut as any other. Rows that follow one another this way move together to a page that has more room, the rows above them stay, and rows that no page holds start on a page of their own and are cut there. The paragraphs kept with the table stay together above it: with one, two or three headings above 70 such rows, with and without text before them (22 files), modes 12 and 14 cut the rows below the headings where these start a page, and in mode 15 the headings end that page and the rows start on the next (two headings: 49 rows stay below them, 50 to 52, which one page holds, do not). On a page in two or three columns (18 files) rows that a column holds with their heading move to the next column; for longer ones the next column takes the place of the page in modes 12 and 14, but mode 15 leaves the other columns empty: headings and rows start on the next page and the rows go on there from page to page (it treats kept paragraphs without a table the same way, not implemented). Columns of equal height before a continuous section break are as high as such rows need (6 files, 6 and 12 rows, modes 12 and 15). Where the paragraph after the table is itself kept with the next one (w:keepNext), the table moves with all of them (modes 14 and 15, 6 page ends), unless no page holds them (not measured). One line of the next row, or its atLeast minimum, is enough. Mode 15 alone also keeps the paragraphs of another cell together (one case, not implemented). Applied to tables in the text flow of the body. Not measured, and cut as other rows: rows that refer to a footnote, tables in cells and notes, floating tables.',
});

export const WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY = defineCompatibilityRule({
  id: 'word-authored-row-height-page-boundary',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'ordinary-table-row-height-boundary-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'Word relocates an ordinary splittable exact-height or atLeast row when its authored height exceeds the remaining page band and the row fits a fresh page. An atLeast minimum that fits the band permits content fragmentation; an auto row may fragment. Tested with cantSplit on/off, fitting/overflow bands, and keepLines/widow controls. An atLeast row that its content makes higher than the minimum moves too when the minimum does not fit, and is cut between its lines when it does: Windows Word 16.0.20625, modes 14 and 15 with equal results, 70 cases each, a row of six 12.65pt lines as the first or second row, minimum none, 50, 60, 70 and 90pt, 30 to 72pt left. With 58pt left the row with a 60pt minimum moves whole and the one with 50pt keeps four lines. The header rows above such a row: WORD_REPEATED_HEADER_ROW_ADMISSION. Windows Word also shows, for a row of six lines with a 60pt minimum and 50 or 62pt left that is the row of a table nested in an auto row: mode 15 moves the outer row with it, and modes 12 and 14 cut both. A row that refers to a footnote is cut where its minimum fits the band but not beside the whole note, and the note continues (six documents, mode 15). Beside the start of a note: WORD_ROW_FOOTNOTE_START. A row longer than a page moves too when its minimum does not fit, and is cut on the page it moves to: modes 12, 14 and 15, 70 lines with a 60pt minimum as the first row and below another row with 50pt left (with 62pt left the first row starts there), and 60 lines with a 700pt minimum and 600pt left. Each part of a row that is cut is at least the minimum high, the first and the ones on the pages after it: in 36 of these cases (minimum 50, 60 and 70pt, two to five of the six lines on the first page) the bottom rule of the second part, which holds one or two lines, stands 50, 60 and 70pt below its top rule. Eight more cut rows (modes 14 and 15) show the same with cell margins, a minimum of 400pt, a row of a vertical merge and a row of a nested table; a cell aligned to the bottom (§17.4.83) is aligned in the first part, and stands at the top of the part on the next page. Rows that refer to a footnote are not measured and keep parts as high as their content. Under the producer setting `__plainTableRowPagination` the minimum counts once: the first part is at least that high, and later parts are as high as their content. LibreOffice 26.8.2.2 (headless PDF exports, 18 cut rows, minima of 50, 70 and 120pt, cells aligned to the top and the bottom) does so where the minimum fits the first page. Where it does not, LibreOffice still cuts the row there and gives the next part the rest of the minimum (72 and 48pt of 120pt), which is not followed.',
});

/** ECMA-376 §17.4.84 joins the cells of a vertical merge into one, and
 * §17.4.6 lets a row go on to the next page; neither says which rows a page
 * takes when the merged cell does not fit it. */
export const WORD_MERGED_CELL_PAGE_CUT = defineCompatibilityRule({
  id: 'word-merged-cell-page-cut',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'merged-cell-page-cut-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The rows of a vertical merge stay on a page as long as their own cells fit it, however long the merged cell is. The merged cell runs on beside them and is cut where the page ends, or where its last row on the page ends when the next row moves whole. The last row of the merge holds what the cell has left below the rows above: it is cut there, goes on over further pages, and moves whole with cantSplit. A merge that ends on the page takes no more of it than its rows. A merged cell also stands on the rules between its rows: its last row grows only by what its content exceeds the rows and those rules. Windows Word, modes 14 and 15 with equal results: 20 cases, a merged cell of 6 to 45 lines of 20pt beside two or four rows of one, two or six lines, 1 to 8 lines left on the page: auto and atLeast rows (40 and 60pt), cantSplit on every row and on the last one, a second merge over the first two rows, a repeated header row, vAlign center, one paragraph of ten lines, a row after the merge; and merges of 3 to 20 rows with 4 to 30 lines, alone, one after another and with 40 or 60 rows after them, rules of 0.5 and 3pt. The same 20 cases as floating tables (§17.4.57) in both modes are cut alike, but for cantSplit in mode 15 (word-floating-table-cant-split). Library limits: a merge with an exact row, cell spacing, rotated text, a nested or positioned table or a page field in the merged cell keeps the cut of the row that opens it, and such a merge is charged in that row also where it ends on the page.',
});

/** Whether a table context cuts merged cells by WORD_MERGED_CELL_PAGE_CUT:
 * the flow of a page and floating tables. An empty body interval takes one row
 * a page, and notes admit their own units. */
export function wordCutsMergedCellsBetweenRows(context: Readonly<{
  compatibility: 'word' | 'standard';
  oversizedCellPolicy?: 'overflow-first-unit';
  noteContinuation?: boolean;
  emptyBodyBand?: true;
}>): boolean {
  return context.compatibility === 'word'
    && context.oversizedCellPolicy === undefined && context.noteContinuation !== true
    && context.emptyBodyBand !== true;
}

/** ECMA-376 §17.11 places a footnote on the page of its reference, and
 * §17.4.80 gives the row a least height; neither says what gives way where the
 * row, its minimum and the whole note do not fit the rest of the page. */
export const WORD_ROW_FOOTNOTE_START = defineCompatibilityRule({
  id: 'word-row-footnote-start',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'row-minimum-beside-footnote-start',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Compatibility mode 15: an atLeast row that refers to a footnote stays on the page when its minimum height fits beside the note separator and the start of the note, which is its first line, or the first two lines of a paragraph of several. Where the whole note does not fit too, the row is cut at its minimum and the note takes the rest of the page and continues on the next one. Where a note cannot start there, the row is cut above its reference, and moves when nothing stands above it. Modes 12 and 14: the row stays only when the whole note fits beside the minimum. In every mode a reference on a line below the minimum does not count for that: the row is cut below the line of the reference where the note can start there, and above it otherwise. Windows Word, 229 cases per mode: a row of 12.65pt lines with a minimum of 60, 120, 200, 400 and 650pt and up to 130pt more than that left on the page, notes of 1, 2, 3 and 8 lines in one or several paragraphs, the reference in line 1, 5, 15, 17 or 21 or in the other cell, two notes in one row, and a row before it. The borders of the row count with its minimum, also where its text ends above it, and the rows above it stay where it moves: 288 cases per mode (14 and 15), minimum 60, 200 and 400pt, text of 30 to 90% of it, borders of none, 0.5, 3 and 6pt, no, one or three rows above. Where no minimum decides it: WORD_FOOTNOTED_LINE_KEPT. Library limit: on a page that the row fills, Word leaves the row whole and starts the note on the next page.',
});

/** ECMA-376 §17.11 places a footnote on the page of its reference; it does not
 * say how much of a table row stays where the page cannot hold the note. */
export const WORD_FOOTNOTED_LINE_KEPT = defineCompatibilityRule({
  id: 'word-footnoted-line-kept',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'row-keeps-footnote-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The first line of a table row whose footnote the rest of the page does not hold whole stays on the page with the start of the note, which takes the rest of the page; nothing below the line stays. The notes of the lines above it are not cut for it. In mode 14 the line stays also where those notes leave its own note no room, which then starts on the next page (17 cases). A cantSplit or exact row stays whole. A repeated header row stays alone in modes 12 and 14, and with the first line of the row below it (its minimum height, or all of a cantSplit row) in mode 15. Where the note cannot start there, the lines above the reference stay; in modes 12 and 14 the last of them moves too when the table has horizontal rules, since the rule that ends the cut row has no room above the line of the reference. Windows Word, 911 cases per mode (14 and 15): rows of one to eight 12pt lines, auto, atLeast 12 to 48pt, exact and cantSplit, with 1 to 14 lines left on the page, the reference in line 1, 2, 3 or 5, notes of 1, 2, 3 and 8 lines, two notes in a row, a repeated header row with and without the note, a row above, table rules of none, 0.5 and 3pt. Mode 15 agrees in every case. Library limits, mode 14: an atLeast row whose minimum reaches exactly to the line of the reference is cut although Word moves it (5 cases), a single first line of a paragraph with manual breaks stays (5 cases), and a header row above an atLeast row moves where only two lines of the note have room (1 case). 291 more cases in each of the modes 12, 14 and 15, where modes 12 and 14 agree in all: a row beside an upright cell is cut like any other (107 cases, rows of 6, 15 and 23 lines with up to three notes); a table that starts the page (24 cases; library limit: in modes 12 and 14 one line more stays above a first reference near the end of the page, 2 cases); references in both cells of a row (160 cases): the notes come in the order of the cells, so the line of the left cell keeps the start of its note and the note of a line above it in the right cell waits for the next page. Library limit: in 52 of these cases Word gives up the note, or the line, that stands higher in the right cell, and here it stays with its line. 204 more cases in each of the modes 14 and 15, which agree in all: an exact row of 24 or 60pt with nine lines counts as a whole for the note of any of its lines, shown or hidden: it moves when the page has no room for the start of the note, and in mode 14 the last row above moves with it when the table has horizontal rules and the page has room for the exact row alone. A positioned table (w:tblpPr) anchored to the text in one column, notes of 2, 8 and 24 lines, no reference or one in line 1, 3 or 5 of the row: mode 15 divides it like any other table (80 cases, auto and atLeast rows; an exact row is not measured, Word fails on these files). Mode 14 does not divide its note: the table takes the lines that the whole note leaves, also where the line of the reference then goes on, and moves where that is none; each row counts with the notes of its lines that reach into the room beside the rows above it (92 cases with notes of up to 8 lines; with longer ones Word prints the note over the table, which is not copied). A row that starts a page goes on in the same way, page after page beside room for the whole note until its reference has come (modes 12 and 14 alike, 12 cases of 14 and 30 lines, notes of 8 to 16). Where the notes leave no room for a line there, Word leaves the row whole and prints them over it, and drops the lines past the end of the page (53 cases, rows of 5 to 40 lines), which is not copied: library policy, also where they leave one line and for a row that starts one of several columns, the row is cut like one of any other table, note divided. In two columns Word moves or leaves a positioned table whole (2 of 372 cases divided); here it goes on in the next column, or on the next page where its place does not follow the column and it would print over its last part, a library policy, and before mode 15 its note is not divided there, also where the table is positioned at the margin (in one column Word divides the note of such a table). Two columns, mode 14, 249 cases: each column, whose notes stand under it, is a page of its own to the rule. Not copied: beside a note longer than a page Word lets the note cover lines of an atLeast row past its minimum (9 cases). Library limit: in several columns in mode 15, where one note area runs through the columns, the rows keep their earlier cut.',
});

export const WORD_CELL_OWNED_ANCHOR_PAGE_CUT = defineCompatibilityRule({
  id: 'word-cell-owned-anchor-page-cut',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-owned-anchor-page-band-boundary',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A picture that a table cell owns (layoutInCell, allowOverlap, wrapNone) never moves its row to the next page: the text of the row alone decides whether the row is cut and where, and the picture is painted whole, past the row border, past the end of the page band and past the sheet. Windows Word controls, modes 14 and 15 with equal results, 76 cases, the first or second row of a table, atLeast 42.3pt and auto: a cell with a 70.9pt picture 10.3pt below its top and five empty paragraphs below its anchor (six lines of 14.55pt), with and without contextualSpacing, 40 to 100pt left on the page, and pictures of 110.2 and 141.7pt. Every row is cut between its lines as without the picture. A row moves only where its atLeast minimum does not fit (40pt left); the auto row is cut there too. Word for Mac 16.113.2 differs: its row stayed with 0 and 40pt of space before it and moved with 80pt. The viewer follows Windows. Other wrap modes and cantSplit rows with a picture were not measured.',
});

export const WORD_PARALLEL_PARAGRAPH_ROW_CUT = defineCompatibilityRule({
  id: 'word-parallel-paragraph-row-cut',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'parallel-paragraph-row-cut-boundary-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'When a page cut crosses a row containing parallel paragraph content, Word emits no cell content unless every unfinished paragraph cell can reach at least its first legal line or block boundary in that page band. The observed rule does not cover nested-table child boundaries.',
});

export const WORD_POSITIONED_TABLE_ADJACENCY_EXCLUSION = defineCompatibilityRule({
  id: 'word-positioned-table-adjacency-exclusion',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.149(a)',
  },
  description: 'Word excludes effectively positioned tables from the logical adjacent-table sequence before retained layout consumes the parser-owned sequence identity.',
});

export const WORD_TABLE_BORDER_WEIGHT_PRECEDENCE = defineCompatibilityRule({
  id: 'word-table-border-weight-precedence',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.169',
  },
  description: 'Use the documented Word border numbers for shared-cell conflict weight and force dotted and dashed borders to a complete weight of one.',
});

export const WORD_OMITTED_ROW_HEIGHT_RULE_AT_LEAST = defineCompatibilityRule({
  id: 'word-omitted-row-height-rule-at-least',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.180',
  },
  description: 'Treat an omitted trHeight hRule as atLeast while retaining an explicitly authored auto rule as authored input.',
});

export const WORD_COLLAPSED_BORDER_ROW_TRACK_FOOTPRINT = defineCompatibilityRule({
  id: 'word-collapsed-border-row-track-footprint',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-1904-table-rule-extent',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'With collapsed cell boundaries each horizontal rule counts once, at its full width, inside the table box: a row\'s top rule (the table top rule for the first row, the winning inside rule otherwise) lies at the top of that row and its cell content starts below it, and the table\'s bottom rule is appended below the last row with the content ending above it. An automatic or at-least row adds its top rule to its content or minimum height; an exact row\'s authored height already holds its top rule, and its content is clipped to that authored box. Page-local slices treat their first and last rows as the table\'s. Cell spacing keeps independent edges out of this footprint. Evidence: issue #1904 Windows controls (body and full-width page-anchored floating tables; two exact, at-least and automatic rows; no borders, all 0.5/3/6pt, outer-only 3pt and inside-only 3pt; modes 14 and 15): all 38 match within 0.3pt. Word 16.111.1 on macOS had been observed charging half of each adjacent rule to automatic and at-least rows and none to exact rows; the Windows behaviour is followed where the two differ.',
});

export const LIBREOFFICE_BREAKING_FRAME = defineCompatibilityRule({
  id: 'libreoffice-breaking-frame',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'odt-breaking-frames',
    application: 'LibreOffice',
    version: '26.8.2.2',
    platform: 'macOS (headless PDF export)',
  },
  description: 'ODF 1.3 has no text frame that breaks between pages; LibreOffice writes loext:may-break-between-pages="true" on the frame it makes of each floating table of a Word file. The OpenDocument reader gives such a frame of the body as a floating table (DocumentSettings.__plainTableRowPagination; DOCX never sets it). It is cut at the bottom margin wherever it is anchored: one placed 353pt below the page top with 30 rows holds 18 of them on that page and 12 on the next, one anchored to the page 650pt below its top with 20 rows holds 5 and 15, where Word moves a page-anchored table whole (word-page-anchored-table-text-area-move). Where settings.xml has TabOverMargin (DocumentSettings.__pageTablesPassMargin; LibreOffice writes true on a Word file of compatibility mode 14), a frame placed from the page itself passes the bottom margin, down to the page end and by no more than the height of the page body from its own top: on a page of 842pt with 50pt margins, 36 rows of 20pt from 100pt down and 16 from 500pt stay whole, 60 rows from 100pt hold 37 on that page and 23 on the next, 10 rows from 700pt hold 7 and 3, and 40 rows from 10pt end at the margin (39 and 1); false, or a frame placed from the page content or its paragraph, is cut at the margin. A frame in a page margin is placed from the page. The edge of its table stands at that place, whatever the cell margins (word-positioned-table-margin-hang does not apply). Text runs through a frame of style:wrap="run-through", which stays a drawing and is not cut. A first row of which only the height passes the bottom margin, or of which nothing fits above it while its content still fits the page, stays at the place of the frame, past the page end too, and the rows after it start the next page (a row of 20pt placed 785pt down that page; a row of 72pt pushed to 779pt on a page of 792pt with a margin of 54pt, the text around it unmoved: controls-1902). LibreOffice keeps every first row there and does not show what lies below the page or starts below the margin, so a first row whose content passes the page end moves on here instead. A row or a frame of paragraphs taller than a page is cut between its lines instead of being placed once past the page end. Evidence: odt-breaking-frames controls with frames at the page foot, taller than a page and on top of it, of tables, paragraphs and both, in each wrap mode, and with first rows of 300 to 900pt. A frame with loext:allow-overlap="false" goes straight down below the frames it meets and is cut there, however much room there is beside them: 14 of 20 rows below a frame 400pt down the page, 100 or 430pt wide. Its own setting alone counts: a later frame that may overlap stays over an earlier one that may not (24 controls: each pair of settings, the later frame above or below, placed from the page or the paragraph).',
});

export const WORD_EFFECTIVE_FLOATING_TABLE_POSITIONING = defineCompatibilityRule({
  id: 'word-effective-floating-table-positioning',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.162',
  },
  description: 'Use parser-retained effective positioning status rather than lexical tblpPr presence to decide whether a table leaves ordinary flow.',
});

export const WORD_HEADER_FOOTER_POSITIONED_TABLE = defineCompatibilityRule({
  id: 'word-header-footer-positioned-table',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'positioned-header-footer-tables',
    application: 'Microsoft Word for Microsoft 365',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.4.57 positions a table and does not say how one directly in a header or footer acts on the story and the page body. PDF controls (compatibility modes 14 and 15, header and footer, each pair of the horizontal and vertical anchors page, margin and text, and 14 flow cases each) show: (1) The table stands where §17.4.57 puts it on the destination page; vertAnchor="text" counts from the end of the content before it. It adds nothing to the extent of the story. (2) In mode 15 the text of the story keeps clear of the table, the text before it included, and the lines this adds count in the story extent; in mode 14 the story text is laid out as if the table were not there. (3) In both modes the body text of the page keeps clear of it, as of a positioned table of the body. (4) A text-anchored table that would pass the bottom edge of the page is moved up to it. A footer is placed by its layout before that move. (5) Two tables at one place overlap (tblOverlap omitted). (6) jc center and right align the table in its anchor frame and win over tblpX; tblInd adds to tblpX in mode 14 and counts for nothing in mode 15 (tables with bidiVisual or tblpXSpec: not measured, neither is applied). An omitted mode and modes below 14 follow mode 14 without a measurement. Not measured: vertical sections, whose body does not avoid the table here. WORD_BODY_TABLE_AT_STORY_TABLE holds the rules for flow tables and notes of the body.',
});

export const WORD_BODY_TABLE_AT_STORY_TABLE = defineCompatibilityRule({
  id: 'word-body-table-at-story-table',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'body-flow-beside-header-footer-tables',
    application: 'Microsoft Word for Microsoft 365',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'What a flow table and the footnotes of the body do at a positioned table of the header or footer (word-header-footer-positioned-table). PDF controls in compatibility modes 14 and 15 with 28 cases for each of header and footer show: (1) A body table that meets it and fits at its right within the text area stands there, at the end of its distance to the text. In mode 14 the rows that end above it stay and only the rest moves. (2) Otherwise the body table goes below it. Where nothing fits below, the rows that end above it stay and the rest starts the next page. Between a header and a footer table the rows, or the lines of one row, fill the room from the one to the other on every page. Of several rooms none of which holds the rest of the table, mode 15 takes the last, even where the one above it is larger, and mode 14 each in turn. Where the last holds no row, this library takes the first that does (not measured). Two differences of this library in those controls: in mode 15 Word ends the room three lines earlier; in mode 14 Word starts a row taller than the room on the next page and divides it there, and this library divides it at once. In mode 14 the rows above come first and the rest goes on below it on the same page. (3) Where no row fits above, between or below, a page start takes the table anyway: below the story table where that ends inside the body, one row a page, past the end of the body; else at the right of the story table while the text area reaches past it (in mode 15 with all rows, past the text area; in mode 14 one row a page), else over the story table, one row a page. The page ends with such a row: the content after the table starts the next one. (4) In mode 15 the footnotes and their separator take the room beside a story table that reaches them, and end above footer tables that leave no room beside them (library policy: not where the page then has no room for its content); in mode 14 they lie over it. (5) A positioned body table overlaps it unless tblOverlap="never" stands on the body table or, in mode 15, on either; it then moves to its right. Differences kept: Word keeps the text distances of both tables between them there and this library none; Word applies jc and tblInd as in word-header-footer-positioned-table (6) to positioned body tables too, which keep the placement they have without header and footer tables. Not measured, library policy: in mode 14 a row of several lines may be divided at the top of the story table; right-to-left tables and tables divided by cell owners do not move beside it; footnotes continued from an earlier page or in several columns do not avoid it; a note band partly beside it is narrowed whole, but notes committed to the page before a later one pushes them up beside the table keep their width; less room than word-vertical-section-upright-footnote-band asks for, or notes that the page cannot hold in that room, leave them over a table that ends before the body does; a row with footnotes, or an undivided one taller than a page, is laid over the story table and not below it.',
});

export const WORD_TABLE_CELL_SPACING_SCOPE_SHADOW = defineCompatibilityRule({
  id: 'word-table-cell-spacing-scope-shadow',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §§2.1.152, 2.1.153, 2.1.154',
  },
  description: 'At each table-cell-spacing precedence scope, pct, auto, and nil resolve to zero and shadow lower scopes instead of being treated as absent.',
});

export const WORD_TABLE_MARGIN_SCOPE_SHADOW = defineCompatibilityRule({
  id: 'word-table-margin-scope-shadow',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §§2.1.116, 2.1.125, 2.1.146, 2.1.177',
  },
  description: 'Preserve the documented scope-specific treatment of non-dxa table cell margins: leading/trailing defaults may resolve to zero while cell/exception and nil top/bottom values remain ignored.',
});

export const WORD_TABLE_CELL_ZERO_NIL_WIDTH_AUTO = defineCompatibilityRule({
  id: 'word-table-cell-zero-nil-width-auto',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.171(a-b)',
  },
  description: 'Interpret tcW with a zero w attribute, including dxa and pct, or nil type as auto. Intrinsic measurement and column constraints share the effective cell preference; noWrap uses an unbroken content minimum for these automatic cells instead of dxa width protection.',
});

export const WORD_FIRST_ROW_TABLE_EXCEPTION_SCOPE = defineCompatibilityRule({
  id: 'word-first-row-table-exception-scope',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §§2.1.156, 2.1.158, 2.1.167',
  },
  description: 'Apply the supported first-row table-property exception facts at table scope. An authored first-row tblPrEx/tblW shadows the body width, including auto/nil/zero clearing it; width ceiling selection and column fitting share this effective preference.',
});

export const WORD_HIDDEN_CELL_PARAGRAPH_JOINS_NEXT = defineCompatibilityRule({
  id: 'word-hidden-cell-paragraph-joins-next',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'hidden-cell-paragraph-controls',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A table-cell paragraph whose paragraph mark is vanished (ECMA-376 §17.3.1.29 mark run properties, §17.3.2.41 vanish) and which holds no ink lays out nothing in the cell: no line, no stored or automatic spacing, and it is no neighbour of the blocks around it, as in body flow. The cell\'s last paragraph carries the end-of-cell mark and is kept as an ordinary line even when vanished. ECMA-376 does not describe the join; this is observed Word behaviour. Evidence: Windows Word 16.0.20527 PDFs of synthetic cells (Arial, exact 12pt lines, stored before/after 3/8pt, compatibility mode 15) with doNotUseHTMLParagraphAutoSpacing off and on, one variant per row between plain reference rows. Dropped: one and three leading vanished empty paragraphs before an automatic paragraph (it then opens the cell: its automatic before is dropped without the setting, its stored 3pt kept with it); a leading one whose own stored before/after is 5/11pt (its spacing is dropped too); one between two automatic paragraphs (gap 14pt without the setting, 8 + 3pt with it) and between two stored 3/8pt paragraphs (8pt, 11pt); one between an automatic paragraph and a nested table (the paragraph keeps its after before the table); and a leading one before a nested table (the table opens the cell). Kept as a 12pt line: a trailing vanished empty paragraph (the paragraph before it keeps its after) and the sole vanished paragraph of a cell; control 052 of the automatic-spacing matrix agrees. Not covered by this rule: a paragraph with visible text and a vanished mark, which Word joins onto the next paragraph\'s line; which paragraph\'s properties govern that joined line is not measured, so it keeps its own line here, as in body flow.',
});

export const WORD_TRAILING_STRUCTURAL_CELL_MARKER = defineCompatibilityRule({
  id: 'word-trailing-structural-cell-marker',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/compatibility.test.ts#drops only an empty trailing paragraph after a non-paragraph cell block',
  },
  description: 'Exclude the required empty trailing cell paragraph from row-height and vertical-alignment measurements when it follows a visible non-paragraph block. Library policy, no Office measurement: structural trailing cell marker inventory (801aa7986); no evidence.',
});

export const WORD_CELL_VERTICAL_ALIGNMENT_INK_BLOCK = defineCompatibilityRule({
  id: 'word-cell-vertical-alignment-ink-block',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/cell-valign-leading-spacing.test.ts#inked block is vertically centred in the cell (midpoint = cell midpoint)',
  },
  description: 'Center or bottom-align the visible cell ink block without charging the first paragraph spaceBefore or final paragraph spaceAfter at the cell edges. Evidence (observed Office behaviour): Word PDF of a corpus document in PR #552 (midpoint placement); ECMA-376 §17.4.83 vAlign does not define the ink block.',
});

/** ECMA-376 §17.4.42/§17.4.72 define cell margins and text direction but
 * not where a margin is measured from when the cell edge carries a rule. */
export const WORD_ROTATED_CELL_RULE_INSET = defineCompatibilityRule({
  id: 'word-rotated-cell-rule-inset',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rotated-cell-rule-inset',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In a btLr or tbRl cell of a collapsed-border table, the physical left and right content edges (across the turned lines) lie max(margin, w/2) inside the centre of the winning vertical rule of width w, the rule centre being half its width to the right of the cell edge this layout uses (the left rule lies inside the cell box, the right one outside it). So with zero margins a btLr cell\'s first column starts the full left rule width in from the cell edge and a tbRl cell\'s first column stays at it, and with a 5.4pt margin and a 0.5pt rule both move a quarter point to the right. Evidence: Windows Word 16.0.20625 PDF exports (vert3 set) of one 250 x 300pt cell with btLr or tbRl, MS Mincho and Times New Roman/MS Mincho 10.5pt East Asian, Latin and mixed paragraphs, under rules of 0, 0.5 and 1.5pt with zero margins and a 0.5pt rule with 5.4pt margins: every first glyph lay within 0.12pt (the export\'s position grid) of this edge; the vert2 btLr cells (0.5pt rules, zero left and right margins) had shown the same 0.5pt offset. Library scope: the rule applies to rotated cells only; horizontal cells, spaced (separated-border) tables and rules wider than 1.5pt are outside this evidence.',
});

/** WORD_ROTATED_CELL_RULE_INSET: a rotated cell's physical left and right
 * margins measured from this layout's cell edges, given the widths of its
 * winning left and right rules. */
export function wordRotatedCellRuleInsets<M extends Readonly<{ leftPt: number; rightPt: number }>>(
  margins: M,
  leftRulePt: number,
  rightRulePt: number,
): M {
  return {
    ...margins,
    leftPt: leftRulePt / 2 + Math.max(margins.leftPt, leftRulePt / 2),
    rightPt: Math.max(margins.rightPt, rightRulePt / 2) - rightRulePt / 2,
  };
}

export const WORD_VERTICAL_MERGE_TERMINAL_BORDER = defineCompatibilityRule({
  id: 'word-vertical-merge-terminal-border',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/cell-border-conflict-render.test.ts#uses the final continuation cell border at the bottom of a vertical merge',
  },
  description: 'Resolve the bottom edge of a vertically merged cell from its terminal continuation cell before applying shared-edge conflict rules. Library policy, no Office measurement: terminal border of a vertical merge (PR #1032); the ECMA-376 §17.4.66 tcBorders note does not address vMerge.',
});

export const WORD_VERTICAL_MERGE_INTERIOR_BORDER_FOOTPRINT = defineCompatibilityRule({
  id: 'word-vertical-merge-interior-border-footprint',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vmerge-interior-border-matrix',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.85 vMerge joins cells into one merged cell, so no horizontal rule is drawn between its rows, and §17.4.66 tcBorders does not say whether a merged constituent\'s own bottom border still takes space. Windows Word 16.0.20527 controls (4-row tables of 20pt atLeast rows, Times New Roman 11pt, vAlign bottom text; two- and three-row merges in the first column, ending on or before the last row; single 0.5pt and 3pt borders; on and off a 20pt line grid; with and without adjustLineHeightInTable; compatibility modes 14 and 15) show that the bottom border of every constituent except the last one is charged to the row below it like an ordinary rule between rows, though it is not drawn: a 0.5pt border on the first merged cell makes the next row 0.5pt taller and moves its text down 0.5pt (3pt: 3pt), a three-row merge charges both interior borders, a taller next row still grows by the border, and a border only on the last constituent charges nothing inside the merge. The table bottom keeps the terminal continuation border (WORD_VERTICAL_MERGE_TERMINAL_BORDER). Where the merged text sets the height of the last row, that row grows by so much less (WORD_MERGED_CELL_PAGE_CUT). The controls set the borders on the cells themselves; a table-level insideH reaching a merged cell was not measured and charges nothing.',
});

/** WORD_VERTICAL_MERGE_INTERIOR_BORDER_FOOTPRINT: the width a merged
 * constituent's own bottom border charges to the row below inside the merge. */
export function wordVerticalMergeInteriorBorderPt(bottom: TableBorderInput | null): number {
  void WORD_VERTICAL_MERGE_INTERIOR_BORDER_FOOTPRINT;
  if (!bottom || bottom.authoredStyle === 'nil' || bottom.authoredStyle === 'none') return 0;
  return Number.isFinite(bottom.widthPt) && bottom.widthPt > 0 ? bottom.widthPt : 0;
}

export const WORD_VERTICAL_SECTION_UPRIGHT_BLOCK_TABLE = defineCompatibilityRule({
  id: 'word-vertical-section-upright-block-table',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-upright-block-table',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.6.20 gives a section its text direction and says nothing about a block table in it. Word keeps a block table of a tbRl or tbLrV section upright (horizontal cells) and places it as a zero-advance block of the vertical flow. (1) Position: the outer edge of its near border rule is the current block position (the right edge in tbRl, the left edge in tbLrV), so the grid starts half that rule further on, and it adds no block advance: the next paragraph takes the next line strip. The table\'s box below runs between the outer edges of its near and far border rules. Along the inline axis it takes the first position from the column top at which its box clears the earlier tables it meets, an earlier table being met until the later one\'s box starts at least 14.28pt past the far edge of its box: a table meeting an earlier one stacks below it, a third table meeting only the stacked one returns to the column top, and a table that fits the band but not the space below the tables it meets is placed at the column top that distance past the nearest of them instead, still without advancing the flow. The table\'s indent (§17.4.50) and alignment (§17.4.28) do not move it. (2) Wrap: the table\'s box excludes text from its near edge inclusive to 7.14pt past its far edge. Every line strip whose block interval meets that range flows around it: beside a table at the column top the strip starts at the table\'s bottom edge; a strip meeting only a stacked table starts at the column top, uses the space above that table and continues below it. The strip laid out just before the table ends exactly where the table starts and wraps too; strips before that one do not. Text with no room beside the table resumes at the column top 7.14pt past the far edge of its box. (3) Fit: a table wider than the block extent left on its page starts the next page in a one-column section and stays, overflowing, in a two-column section. A table taller than the inline extent below its start starts the next page when content precedes it; on a fresh page whole rows fill the band and the remaining rows continue on the next page, where the following text flows beside the last rows. A row taller than the band takes a page of its own and is cut at the band end. A two-column section never splits or moves the table: one taller than its column stays whole where the flow reached it, and one that would pass the bottom page edge is raised to end there, no higher than the page top. Rows a table continues with on a later page meet and exclude like a table of their own. A keepNext paragraph before a table that has to start another page moves there first. Evidence: Windows Word 16.0.20527 PDFs of synthetic A4 tbRl and tbLrV sections (margins left 40, right 90, top 60, bottom 80pt, 18pt line grid, 10.5pt one-line paragraphs without spacing, compatibility mode 15) with single-bordered tables 180pt wide of 14.4pt rows. First set, both directions: table after one paragraph (table y 60–88.7pt, near edge at block 18pt; all three strips start at y 88.7); table first; table after six paragraphs (strips 1–5 at y 60, the sixth and the following ones at 88.7); paragraph, table, paragraph, table, paragraph (second table at y 88.7–117.5; the strips meeting it start at 117.5); an 80-character paragraph before the table (only its last strip starts at 88.7). Second set: the strip starting exactly at the table\'s far edge starts at 88.7 and the next at 60, with and without table borders; a second table clear of the first sits at y 60, one starting exactly at the first table\'s far edge at 88.7; a paragraph with 6pt space after moves the table 6pt along the block axis and its strip starts at 60; a 21pt first-line indent is added to the table\'s bottom edge, a 21pt left indent ending above it is not; a btLr section matches tbRl; a too-wide table after 20 paragraphs starts page 2 at the margin; a 60-row table after one paragraph starts page 2 with rows 1–49 (y 60–752.4) and ends on page 3 (y 60–215.8) with the following paragraphs starting at 215.8. Third set: with tables X at block 18–198 and Y at 108–288 (stacked), the strips at block 216–306 start at y 60, hold four Latin characters above Y and continue at 117.5; a table Z at block 216 is at y 60 and the strips meeting Y and Z start at 117.5; a 60-row table first on its page splits in place after row 49; two rows of at least 800pt each take a page each, drawn to y 762; in two columns a 2-row table lays out as in one column, a too-wide table after 20 paragraphs stays at block 360 across the page edge, and a 30-row table (y 60–484) stays whole; a keepNext paragraph before a too-wide table moves to page 2 with it (after 19 and after 24 paragraphs), and before a 60-row table moves to page 2 alone, the table starting page 3. Fourth set (tbRl): after a 49-row table that leaves no room beside it, the first strip starts 7.6–7.8pt past the table\'s far edge at y 60 on an 18, 15 or 20pt line grid, without a grid, with a 200pt-wide table and with 14pt text; a 20- or 25-row table that does not fit below a 40-row table sits at y 60 with its near edge 14.76pt past that table\'s far edge (14.64 without a grid) on the same grids and widths and whether one or three paragraphs lie between, while those paragraphs keep consecutive strips; in two columns a 60-row table (847pt) after one paragraph or first on its page is drawn whole from the page top (y 0) and the text resumes 7.7pt past it; after a 60-row table first on its page, its last rows (y 60–215.8 on page 2) put a following table at y 215.8–244.6 one strip in and the strips meeting both at 244.6, and after twelve paragraphs a table at block 216 sits at y 60. Fifth set: the distance from the first table\'s far grid edge to the second table\'s near grid edge is 14.19pt without borders, 14.28–14.55pt with a 0.5pt border on only one of the two facing edges, 14.76pt with 0.5pt, 15.75pt with 1.5pt and 17.31pt with 3pt borders, that is 14.28pt between the outer edges of the facing rules; a 10pt table indent leaves both the 7.7pt and the 14.76pt results and the table\'s own position unchanged; in tbLrV the two baseline shapes give 7.7pt and 14.76pt mirrored; in two columns a 2-row table in column 1 does not affect the column-2 strips of its block range, while a 30-row table reaching y 484 makes them start at 484, and tables of 51, 54 and 57 rows (to y 780.6, 823.0 and 842.0) keep y 60, keep y 60, and are raised to y 36.7 so as to end at the page edge. Sixth set (tbRl, a table ending within one character of the band end, then paragraphs): the first strip starts past the table\'s far grid edge by 7.14pt without borders, 7.38pt with a 0.5pt border on the far edge only and the same on the near edge only, 7.74pt with 0.5pt, 8.70pt with 1.5pt and 10.14pt with 3pt borders, and 8.94pt with 3pt on either edge and 0.5pt on the other: the near rule\'s outer edge is at the block position and the strip starts 7.14pt past the far rule\'s outer edge, to within 0.1pt. With 2pt cell spacing the strip starts 7.33pt past the outer far rule as drawn, the same as without spacing, and the second of two tables 14.28pt past the first, the same as with 0.5, 1.5 and 3pt borders. Table alignment center or right leaves the table, the strips and both clearances where they are without it. Earlier sets state the two distances from grid edges with 0.5pt borders (7.7 and 14.76pt). Seventh set: with a default header and footer (tbRl and tbLrV) and with footnotes, whose area lies at the block end of the page, the table, the strips beside it and the 7.14pt resume are where they are without them; in tbLrV two columns reproduce the tbRl results mirrored (column-2 strips unaffected by a 2-row table, a 30-row table kept whole, tables of 57 and 60 rows raised to y 36.7 and y 0), as do a 60-row table after one paragraph and the tables and strips after a table\'s continued rows. Cell spacing widens the table in Word (192pt for the 180pt grid); that is the table\'s own layout and outside this rule. Eighth set: with 195.3pt of block extent left, a table with a 195pt grid stays on the page without borders and starts the next page with 0.5pt and with 3pt borders, so the test for a table too wide uses its box; a 60-row borderless table whose first-row first cell alone has a 3pt near rule is offset by half that rule on both of its pages; with 2pt cell spacing, no table borders and 6pt cell rules the table\'s grid edge is at the block position and the rules are drawn inside it; in two columns a 57-row table that meets a 2-row table is placed 14.28pt past it and then raised to end at the page edge, two tables of one 800pt row each with nothing between them run on as one block, the second directly below the first and the pair (1601pt, taller than the page) raised to the page top, and a keepNext paragraph before a table of one 800pt row, or before a table wider than the block extent left, stays where it is with the table. Ninth set (two columns; an 800pt-row table Y, a 20pt or 300pt-row table X, the paragraph holding a column break leaving its empty last strip at the top of column 2): with X in column 1 and Y in column 2, directly after the break or after a further paragraph, Y is placed 14.28pt past X along the block axis and raised to end at the page edge, in tbRl and mirrored in tbLrV, whatever the height of X, so a table meets the tables of every column of its page; with both in column 2 (X, a paragraph, Y) the same holds and the paragraphs beside X start at its bottom edge; with Y in column 1, raised over both columns, and X in column 2, the empty strip of column 2 has no room beside Y and resumes 7.14pt past it, X sits at the top of column 2 one strip further on, clear of Y, and the following paragraph starts at X\'s bottom edge. Tenth set (tbRl and tbLrV mirrored). Text before a raised table, two columns: twelve paragraphs in column 1, a column break and an 800pt-row table in column 2 put the table one strip into the flow, raised over both columns, and every strip of column 1 resumes 7.14pt past it, as the text of column 2 does; with two paragraphs before the table in column 2 the first two strips of column 1 keep their place and the third, which ends where the table starts, and the later ones resume past it; with 27 paragraphs and no break the table lies two strips into column 2, where the flow reaches it when the 27 are laid out without it (25 in column 1), and column 1 then holds one strip before it and thirteen past it and column 2 the rest in the same way. So a table is placed from the flow laid out without it and all text of the page then flows around it, also text of an earlier column. Tables that directly follow one another with no paragraph between them are laid out as one table: a 180pt-wide and a 90pt-wide table, in either order, lie one directly below the other with their left edges aligned (the far edge in tbRl), every strip beside either starting below both; in two columns such a pair below a 30-row table of column 1 that only the wider one reaches is placed below that table as a whole; a 400pt-row narrow and a 500pt-row wide table (900pt, taller than the page) start at the page top together; in one column a paragraph, 40 rows and 25 rows put all 65 rows on the next page, cut between rows at the band end inside the second table and continued on a third page, where a following 2-row table lies directly below the last rows and the next paragraph starts at its bottom edge; first on a page, 45 and 25 rows fill it and continue on the next. Other objects: a table after a paragraph that anchors a square-wrapped 80x40pt drawing at a page position over the table\'s place is placed directly below the drawing (within 0.5pt), the strip before the table keeping its text above it; the same drawing anchored by the paragraph after the table is itself moved directly below the table, at its authored position across the page, the table staying at the column top; a page-anchored floating table is drawn upright at its authored page position and a table after it, lying over its place, is placed directly below it (not implemented: a vertical section lays a positioned table out in its rotated frame, not upright, so neither the floating table nor its exclusion is where the control has it); a floating table directly after a block table is laid out as rows of that table (not implemented: whether a table\'s positioning is effective is word-effective-floating-table-positioning). Scope of the drawing results: one square-wrapped drawing with a page-relative position lying over the table\'s inline start in each direction; other wrap kinds and partial overlaps follow the same move (library policy). Footnotes and overflow: a table whose first cell holds a footnote reference sits and excludes like any other, also after a 66-character strip. In two columns, 24 paragraphs and a 32-character strip filling column 1 before a 2-row table leave the table in column 1, too wide and overflowing, at the position the flow reached, while the 32-character paragraph, which beside the table would need a second strip that column 1 does not have, moves to the top of column 2 whole and the text continues there; the same at the end of column 2 puts the table at the start of the next page with the strip before it not wrapped, so a table wider than the block extent left starts the next page from the last column of a page and stays, overflowing, in an earlier one. Tables the parser already groups into one logical table (ECMA-376 §17.4.37, a shared table-style identity) are that one table here too, and run on from or before other directly following tables in the same way. Eleventh set (two columns unless stated, tbRl and tbLrV mirrored). Two raised tables: twelve paragraphs, a column break, an 800pt-row table X, two paragraphs and an 800pt-row table Y keep X on page 1 one strip into column 2, raised, with the twelve strips of column 1 resuming 7.14pt past it and the two paragraphs of column 2 one strip after the empty strip past it, while Y, which raised from where the flow reaches it would leave column 1 no room for its strips, starts page 2 at the margin, raised, the last paragraph 7.14pt past it. Thirty paragraphs (25 fill column 1), an 800pt-row table X, three paragraphs and a table Y of an 800pt or 500pt row put the thirty paragraphs on page 1 unwrapped and no table there: laid out without X the flow reaches it five strips into column 2, raised from there it would move the text of column 1 past it, off the page, so X starts page 2 at the margin, raised, the next two paragraphs resume 7.14pt past it, Y follows the third paragraph unwrapped (raised for 800pt, at the column top for 500pt), and the third and last paragraphs resume past Y. With X of a 500pt row and Y of an 800pt row, X stays five strips into column 2, raised over the room of column 1 below its short strips (which keep the column top), the strip before it and the three paragraphs resume past it in column 2, and Y, wider than the block extent left, starts page 2; with tables of 600, 700 and 800pt rows X stays on page 1 the same way, Y starts page 2 at the column top and Z, after two paragraphs, is raised and followed past it. So when the flow does not reach a table pinned ahead of it on its page, the last such table in body order gives way and starts the next page, and the page is laid out without it. One column: P, table X, a paragraph anchoring a square-wrapped 80x40pt rectangle over X, eleven paragraphs, table Y clear of X and a paragraph anchoring a rectangle over Y lay each rectangle directly below its table, the strips beside each starting below it; the same holds when one paragraph after Y anchors both rectangles. Two columns: twelve paragraphs, a column break, a 2-row table X at the top of column 2, a paragraph anchoring a rectangle over X, two paragraphs and an 800pt-row table Y lay the rectangle below X, place Y 14.28pt past X and raise it, and the strip of column 1 that ends inside Y resumes past it while the others keep the column top: a drawing pin and a raised table on one page. Twelfth set (Windows Word 16.0.20625; a square-wrapped rectangle positioned on the page and anchored by the paragraph after a table that it lies over; tbRl and tbLrV mirrored). Below a table of one 690pt row, which ends 91pt before the page\'s bottom edge, an 80x60pt rectangle lies directly below the table, in the bottom margin; an 80x100pt rectangle, which does not fit before the page\'s edge there, keeps its position down the page and lies 7.14pt past the outer edge of the table\'s far rule; so does an 80x60pt rectangle over a table of one 800pt row that a two-column section raises to end at the page\'s edge, and the text after the table resumes 7.14pt past the table as without the rectangle. So a drawing with no place below its table before the page\'s end lies the text clearance past the table\'s far edge, and the page, not the text area, bounds the place below. Two such rectangles with allowOverlap off, anchored by successive paragraphs at one page x at y 300 and y 100, below and over a table of one 200pt row: the second, moved below the table, lies directly below the first, at y 360. In two columns (each 340.4pt along the column) a table after a paragraph whose 38x50pt rectangle, positioned from its character, lies at the column top over the table\'s place is placed directly below the rectangle when it then ends within its column (two auto-height rows, and rows of 100pt and 250pt, the last ending 39pt before the column\'s end; also a 100pt row after a rectangle positioned on the page), and at the column top 7.14pt past the rectangle along the block axis when it would pass the column\'s end there (rows of 320pt, which fits the column from its top, and of 400pt, which does not): thirteenth set, Windows Word 16.0.20625, tbRl and tbLrV, with the 400pt row from the twelfth. One column places the table directly below the rectangle. In that set a table of one row from the column top that ends 2.0, 5.0, 7.1, 11.0 or 15.0pt above the column\'s end has no text below it, the three 5-character paragraphs after it resuming 7.14pt past it at the column top, while one ending 20.0 or 25.0pt above it has one or two 10.5pt characters below it in every strip that meets it Fourteenth set (Windows Word 16.0.20625, tbLrV, the same table and paragraphs): on an 18pt line grid there is no text below a table ending 16.0, 17.0 or 17.4pt above the column\'s end and text below one ending 18.0, 18.5 or 19.0pt above it, for 10.5pt text; the same holds for 14pt text (none at 17.0, text from 19.0 to 25.0pt, although a 14pt character fits 17.0pt) and for 9pt text (none from 13.0 to 17.4pt, text at 18.5pt), and on a 15pt line grid (none from 14.0 to 17.3pt, text at 18.0 and 19.0pt). So with a line grid a strip that meets the table holds text below it only in at least 18pt of room (measured between 17.4 and 18.0pt), whatever the text size or the grid\'s pitch. Without a line grid there is no text below a table ending 16.0, 17.3, 18.0 or 19.0pt above the column\'s end. Fifteenth set (the same, tbLrV): without a line grid 10.5pt text lies below a table ending 20.0pt above the column\'s end (one character per strip) and from 21.0 to 42.0pt (two and more), and 14pt text below one ending 22.0, 26.0, 30.0 or 36.0pt above it, so there the least room is 20pt (measured between 19.0 and 20.0pt for 10.5pt text; 14pt text is not measured below 22.0pt and takes the same, library policy); on a 20pt line grid there is no text at 17.0pt and text at 18.5, 19.5 and 20.4pt, on a 24pt one none at 17.0pt and text from 18.5 to 24.5pt, as on the 15 and 18pt grids. Sixteenth set (Windows Word 16.0.20625, one column, 18pt line grid, tbRl and tbLrV): the least room bounds the room on the other side of a table and the room up to a drawing as well. The strips that meet only a table stacked below another have the upper table\'s height as room above it: in 14.6 or 17.0pt they hold no text there and start below the stacked table, in 18.5 and 20.0pt they hold one character and in 23.0 and 29.1pt two; below a table of one 600pt row from the column top, with a square-wrapped rectangle across its block range that starts 12, 16, 17.5, 18.5, 20 or 25pt below it and reaches the column\'s end, the strips that meet the table hold no text between the two up to 17.5pt and resume 7.14pt past the table at the column top, and from 18.5pt hold one or two characters there. So a strip that meets a table holds text beside it only in at least the least room, whatever bounds that room: the column\'s end or start, or a wrapped object. Without a line grid the 20pt least room applies to these rooms too (library policy; not measured). Footnotes (one column unless stated, a 180pt-wide table of two 40pt rows whose first cell refers to a four-paragraph footnote, the note band at the block end of the page): after fifteen one-strip paragraphs, where the table\'s box would cross the band, the table and its note start the next page; a 420pt-wide such table that is first on its page keeps its place, the note band starts 19.4pt past the table\'s box with the note\'s first paragraph, and the other three continue on the next page; in two columns the table stays where the flow reaches it and its note lies over it (the note\'s strips and the table\'s cells share the page area). In the sixteenth set (tbLrV, such a table 400 to 420pt wide, which leaves 44.8 to 64.8pt of block extent past its box, a footnote of 2, 4 or 8 paragraphs of 10.5pt or 14pt text, 18pt and 15pt line grids and none) the band at the block end holds, after its separator paragraph, as many of the note\'s lines as fit in the room past the box, with no clearance from it, and the rest continues on the next page: on the 18pt grid one 10.5pt line in 44.8 and 48.8pt and two in 50.8 to 62.8pt, on the 15pt grid two in 44.8 and 54.8pt and three in 64.8pt, without a grid two, three and three, where Word\'s separator paragraph takes 14.04pt (its line not on the grid) and the note lines 18, 15 or 14.04pt. So the 19.4pt of the earlier set is room left over, not a clearance. When not even the first line fits past the box (14pt text, 44.8pt), the whole note lies in the band over the table\'s block range and its strips that meet the table start below the table\'s bottom edge (word-vertical-section-upright-footnote-band). A run of two tables first on its page whose second table refers to the note stays on the page in the same way, the band holding what fits past the run\'s box. How tall a separator paragraph is, and whether its line takes the grid, is note separator geometry and outside this rule; the band uses the library\'s separator (the scalar band, or the listed separator story on the line grid). Seventeenth set (Windows Word 16.0.20625, one column, tbRl and tbLrV, 18pt line grid and none, a final table 175 or 180pt wide referring to a two- or four-paragraph endnote, endnotes at the document end): the endnote separator and lines continue the flow in the strips after the last paragraph, and those that meet the table start below its bottom edge, as body text does; below a table that leaves 20.4pt of room the separator paragraph lies in that room and a note line whose first word does not fit there resumes 7.14pt past the table at the column top. Layout: document-end notes are laid out at the flow position after the last paragraph, and their separator and lines wrap around the page\'s upright blocks as body text does (body-paginator.ts, NoteLayoutAcquisitionInput.wrapsUprightBlocks), at every column and page they reach; the separator mark, whose inline advance no such room holds, is laid out in the room past the blocks along its strip when that room is at least the least room, its rule cut to the room, and wraps like text otherwise. Library policy: a multi-column section wraps them in the same way (the controls have one column); a page-wide endnote area (WORD_PAGE_WIDE_ENDNOTE_AREA), which balances its columns from a common top, and a note holding a table, a frame, a floating object or a shaded or bordered paragraph (placed by admissions that take no upright exclusion, or painted across the paragraph\'s whole band; the controls hold text notes) start past the boxes the page\'s upright tables occupy. Library policy: a note that cannot continue (continuation off) stays whole, the notes of a page-start run included, which are admitted with its first table whole as continued ones are; a table of a run that the page holds only some rows of counts the notes of those rows alone, not of the rows that continue on the next page, and keeps those rows and their notes on the page when the run started it, as the run\'s first table does; the tables of such a run are not moved by the notes the run admitted. Footnote band of a page whose start cannot move (library policy, one procedure: body-paginator.ts admitPageStartNotes). The start is the page-start run: the upright tables that directly follow one another from the page\'s first block, rows continued from the page before included, and the rows the page keeps of a table cut by rows. With continuation on, the band is decided for the whole start, anew each time the start places a fragment, from four inputs in band order: the notes carried to the page, from the cursors they had when it opened; every note the start refers to on the page; the note area; the separators and the document\'s continuation notice. Notes that all fit whole in the room past the start\'s boxes are placed whole. Otherwise notes are cut: the continuation notice, when the document has one, takes its room once and ends the band; in band order a note is on the page while its first unit (first line or table row, with the separator it carries) fits the page\'s block extent after the first units before it and the notice, the band\'s first note always, except where word-vertical-section-upright-footnote-band lets it start on the next page; each note on the page then takes, in band order, the largest part that leaves the notes after it their first units, within the room past the boxes or, where that cannot hold every first unit, below the tables as word-vertical-section-upright-footnote-band decides, and never more than the page holds; every note cut or not on the page continues on the next page in band order, where the band opens with the continuation separator. So no note line lies outside the page, a carried note does not take the room a first unit needs, and a note starts on the page of its reference whenever its first unit fits. A note\'s first unit is the least a cut keeps of it: its first line, or the first row of a table it starts with; a note the partitioner divides only under note overflow recovery (one that holds a table) is granted that recovery when the page cannot place it whole past the boxes, so its rows are cut like lines. Sizing lays out only first units and the parts a page keeps, and first units only of the notes a page can start and the first it cannot, so the work over the pages of a continued table is linear in a carried note and in the number of notes that wait to start. The notes that wait are a queue a page works on from its front: the notes it reaches are taken there and what is left of them is put back there, the others are not moved. A header row repeated on a continuation page (w:tblHeader) is a copy: its reference marks print again and refer to no note, so the note prints once, on the page of the source row (the same for every table, upright or not). A part of a carried note that fits the room left but not with the continuation notice after it is kept without the notice on every path that places one: a page\'s opening, the page-start band and each column of a page-wide note area. The notes of a page belong to the section that owns the page: a one-column page is decided by this procedure also where another section of the document has a page-wide note area (compatibility mode 15), the notes referred to later on that page join its band, and a note that has not started may wait again where it is carried into such an area. The notice takes room only on a page that actually cuts a note, and takes no part in which notes start or which carried parts a page keeps: where its room would keep a note from starting, put the band past the page, or leave no room for the part of a carried note that fits (a table row included), the page cuts its notes without printing it. A note whose first unit does not fit starts on the next page although its reference stays, since the start cannot move; while a note that has not started waits for the next page no later note starts on the page, so a later reference that can move moves behind it and notes start in reference order; a carried note keeps to the room past the start\'s boxes like a note the start refers to. A table that is not part of the page\'s start moves to the next page with its notes instead. Where a page-wide note area (compatibility mode 15 with a multi-column section) turns the notes of the page\'s start down, the start still cannot move: its notes then take the admission of any block that cannot move (the library\'s note overflow recovery, which gives the notes the room that the page has, in their order, and places the rest on the next pages), never a placement without them. The least room is measured on the whole gap between what bounds it, also where a paragraph\'s indent leaves only part of it in the paragraph\'s band: the objects of the column outside that band bound it there too, in the line search as in the test of a strip. An object outside the band bounds the gap with its own edges whatever side text wraps on: one-sided wrapping keeps text out of the band on the object\'s other side only where the object lies in the band. The document-end notes are flow, not this band: they wrap around the boxes (seventeenth set below). Library policy where no control exists: the solver and note policies stated here (the hold pass of a paragraph\'s anchor reflow, a note part kept without a continuation notice that does not fit after it) apply to the body of a vertical section only, and horizontal sections, headers and footers are laid out as without this rule; a run of directly following tables whose border rules differ is aligned by the tables\' boxes; of a run taller than the page in a multi-column section (which the control above draws from the page top past the bottom page edge) only the tables that fit the page whole are placed together, and the next one starts the next column or page, so that no table is lost off the page; a strip that an upright block table narrows or moves, and no other exclusion meets, is not float-conditioned for WORD_EXACT_LINE_BASELINE, so it keeps the exact line axis of the strips beside it (the Word PDF exports of the public corpus specimen docx-063 show the strips that start below the table on that axis); tables that one layout of a page finds lying over an earlier column or a drawing are pinned together, each where that layout placed it, and the page is laid out once more for all of them (the controls give the same result as pinning them one at a time); rows continued on a later page stay at the flow position and clear the tables they meet along the inline axis only, and a wrapped drawing anchored after their table that they cover lies below them as below a table; a drawing moved below a table is met by the tables placed after it where it lies, also one anchored by the paragraph a table is planned with before that paragraph is committed, and a drawing is met only where it lies in the table\'s way along the inline axis; a wrapped drawing laid out while a table is in place never covers it and lies below it, also when the table comes later in the body and was placed ahead of the flow (pinned, or planned with the paragraph fragment before it, where wrapping that fragment around the table moves a drawing positioned from its character or line), and when the drawing is carried from an earlier layout of its page; the route past a table\'s far edge (measured in the twelfth set where there is no place below) is also tried first, with below only where the page ends along the block axis, from the drawing\'s own position when the first, below, ends without a place, and where neither ends on the page the drawing keeps its place over the table, on the page: no move takes a drawing past an edge of its page, also not the move clear of the other drawings alone; a drawing positioned on the page is placed the same way when its exclusion is registered at the start of the page, against the drawings placed before it; where its paragraph then gives it another geometry (a place past a drawing of an earlier paragraph that is positioned from its text and was not known at the start of the page, or a size fitted to its text), the page is laid out once more for all such drawings together, each registered at the start with the geometry its paragraph gave it and placed exactly there by its paragraph, and the tables of the page are placed again against them; the drawings that it may not overlap (ECMA-376 §20.4.2.3) are cleared in the same search as the tables, so that clearing a table never leaves it over one of them; a drawing that a table has moved keeps, along each axis, the farthest position it has reached while its own text is laid out again, and a paragraph whose drawings and text do not settle, in any story, is laid out against the drawings where the last pass left them (no control exists for a drawing that follows text moved by a table or by its own exclusion); a pinned table obstructs no table before it in body order, and a layout of a page that holds pins and fails is laid out again without them; a table released on a page for any other reason (a note reserve, or the strip before it no longer ending there beside it) starts the next page in the same way; vertical rules painted outside the grid widen the box by what they overhang. A counter-clockwise section flow, which no Transitional token selects, keeps the library policy of an atomic table at the column bottom that advances the flow by its width. The other vertical tokens reach this rule through the page frame they share (btLr through word-section-btlr-tbrl-page-frame); a strip that fits its column only at full length is word-vertical-section-upright-table-rewrapped-strip.',
});

export const WORD_VERTICAL_SECTION_UPRIGHT_FOOTNOTE_BAND = defineCompatibilityRule({
  id: 'word-vertical-section-upright-footnote-band',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-upright-footnote-band',
    application: 'Microsoft Word for Microsoft 365',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.34 (pageBottom) places footnotes in the bottom margin of the page and says nothing about an upright table of a vertical section (word-vertical-section-upright-block-table) that the band at the block end of such a page meets. Under that rule, where the first unit of the band (its separator paragraph and the first line of its first note) fits the room past the box of the upright tables the page starts with, the band lies there across the column and holds what fits (the measured sets of word-vertical-section-upright-block-table). Where it does not, Word lays the whole band over the tables\' block range, every strip of it, the separator\'s included, starting below the tables it meets and not clear of them by the body\'s text clearance: the band keeps the first units of its notes where they are referred to and the room the body after the tables leaves, and what it cannot hold continues on the next page; where the room below the tables is less than the least room a strip of text takes (word-vertical-section-upright-block-table), no note starts on the page. Evidence: Windows Word PDF exports of synthetic A4 one-column tbLrV and tbRl sections with a 420pt- or 440pt-wide two-row table first on its page, its first cell referring to footnotes of 4, 8 or 30 paragraphs of 14pt or 10.5pt text: 8 paragraphs below a 420pt table lie in eight strips over the table\'s block range, the separator rule and every line starting 0.0 to 0.3pt past its bottom edge, including the strips past its far edge; 30 paragraphs hold 12, 12 and 6 lines on three pages; two notes of 4 paragraphs share one such band; a 440pt table with 10.5pt notes lays four strips the same way; with twenty body paragraphs after the table the body takes the strips before the band and the band holds two lines, the rest continuing; a table of two 345pt rows, which leaves 10.7pt below it, lets the body run on past it and the note start on the next page. Library scope: strips past the tables\' far edge start below the tables as the others do (in the controls those strips clear the far edge by no more than 9.05pt, so a wider strip that would start at the column top is not measured); where the room past the boxes holds the first units of some of the notes the start refers to but not all, the band lies below the tables as when it holds none (not measured); footnotes placed beneath text (beneathText) take the same band (not measured); a band any line of which would reach out of the strips below the tables (a negative indent, a glyph wider than the strip, a line in a cell of a note\'s table), whose separator or continuation notice does not fit them within the page, or which would start fewer notes there than past the boxes is planned as without a table to meet.',
});

export const WORD_UPRIGHT_TABLE_REWRAPPED_STRIP = defineCompatibilityRule({
  id: 'word-vertical-section-upright-table-rewrapped-strip',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-upright-block-table',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Under word-vertical-section-upright-block-table the line strip before an upright block table wraps around the table. Wrapping can push its last characters into further strips; if the table then followed the flow past them, the first strip would no longer meet it, so the rule alone has no layout. Word keeps the table at the block position the flow reaches when that strip is laid out without the table: the strip wraps, its overflow fills the following strips beside the table like any later line, and the flow continues after it. Evidence: Windows Word 16.0.20527 PDFs of the controls of that rule: a 66-character paragraph (one 693pt line in the 701.9pt column) before a 2-row table, in tbRl and tbLrV, holds 64 characters from y 88.7 to the column end and two in the second strip, with the table\'s near edge one strip into the flow; a 64-character paragraph after it before a second table behaves the same beside both tables (61 characters from y 117.5, three in the next strip, the second table one strip after the paragraph\'s start); a 30-character paragraph before a 45-row table (63pt of room) fills five strips of six characters beside the table, whose near edge stays one strip into the flow. Layout: a table is placed once and never moves. A paragraph fragment that ends its paragraph just before such a table is laid out without the table, which gives the block position the flow reaches; the table, and the tables that directly follow it, are placed there against the tables already on the page; the fragment is then laid out once more around them, its wrapped drawings below their box, and the tables take those positions when the flow reaches them (body-paginator.ts, body-table-measurement.ts planUprightRun); the plan is accepted only when the drawings of that fragment leave the box clear and is dropped otherwise, the fragment then being committed as laid out without the tables (library policy). When the fragment laid out around the tables no longer ends its paragraph in the same column, the tables keep their place and the paragraph is paginated beside them like any other (measured in the tenth set of that rule: it moves to the next column whole). A table that a multi-column section raises over a column laid out before its own is pinned and the page is laid out once more from its start with the pin registered, so that column\'s text flows around it too; each table is pinned at most once, so a page is laid out a bounded number of times.',
});

export const WORD_VERTICAL_UPRIGHT_TABLE_ROW_FIT = defineCompatibilityRule({
  id: 'word-vertical-upright-table-row-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-upright-table-fit',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'An upright block table of a vertical section (WORD_VERTICAL_SECTION_UPRIGHT_BLOCK_TABLE) runs its rows down the physical band from the column top. In a one-column section a table whose rows do not fit that band starts the next page when content precedes it on its page; on a page it starts, whole rows fill the band and the rest continues at the column top of the next page, and a row taller than the band takes a page of its own. A table of a two-column section is never split. A keepNext paragraph is kept with the table by its physical width, the block extent the table charges, so a paragraph before a table too wide for the block extent left moves to the next page with it. Evidence: Windows Word 16.0.20527 PDF exports of synthetic A4 tbRl and tbLrV sections recorded in PR #2326: a 60-row table after a paragraph starts the next page and splits there between rows 49 and 50; first on its page it splits in place; two rows taller than the band take a page each; a 30-row table in two columns stays whole; a keepNext paragraph before a too-wide table moves with it. Library scope: a table whose repeated header rows leave no room for a body row in the band is taken whole (not measured). In a counter-clockwise section flow a table directly after a keepNext paragraph splits where it is rather than moving away from that paragraph (not measured); in the tbRl and tbLrV frames the measured result of word-vertical-section-upright-block-table holds: the keepNext paragraph moves to the next page and the table starts the page after it.',
});

/** `word-vertical-section-upright-block-table`: how far past the outer edge
 * of an upright block table's far border rule a line strip first clears it,
 * and how far past it the outer edge of a later upright table's near border
 * rule does (measured distances; see the rule). */
export const WORD_UPRIGHT_TABLE_TEXT_CLEARANCE_PT = 7.14;
export const WORD_UPRIGHT_TABLE_TABLE_CLEARANCE_PT = 14.28;

/** `word-vertical-section-upright-block-table`: the least room between the
 * bottom edge of an upright block table and the end of the column in which
 * a line strip that meets the table holds text: with a line grid (measured
 * between 17.4 and 18.0 pt) and without one (between 19.0 and 20.0 pt; see
 * the rule). In less room the strip has no text below the table. */
export const WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_PT = 18;
export const WORD_UPRIGHT_TABLE_LEAST_ROOM_BELOW_NO_GRID_PT = 20;

export function wordExactRowFloorPt(
  authoredHeightPt: number | null,
  bottomCellMarginsPt: readonly number[],
): number {
  return Math.max(0, authoredHeightPt ?? 0)
    + Math.max(0, ...bottomCellMarginsPt);
}

/** {@link WORD_ROW_SHARED_VERTICAL_CELL_MARGINS}: the margins of a row's
 * cells with the largest top and the largest bottom one in every cell. */
export function wordRowCellMargins<Margins extends Readonly<{ top: number; bottom: number }>>(
  cellMargins: readonly Margins[],
): readonly Margins[] {
  const top = Math.max(0, ...cellMargins.map((margins) => margins.top));
  const bottom = Math.max(0, ...cellMargins.map((margins) => margins.bottom));
  return cellMargins.map((margins) => ({ ...margins, top, bottom }));
}

/** The least height of an atLeast row with its cell margins
 * ({@link WORD_AT_LEAST_ROW_HEIGHT_CELL_MARGINS}): the largest top margin
 * and the largest bottom margin of all its cells, merged ones included. */
export function wordAtLeastRowMinimumPt(
  authoredHeightPt: number,
  cellMargins: readonly Readonly<{ top: number; bottom: number }>[],
): number {
  if (!(authoredHeightPt > 0)) return 0;
  return authoredHeightPt
    + Math.max(0, ...cellMargins.map((margins) => margins.top))
    + Math.max(0, ...cellMargins.map((margins) => margins.bottom));
}

/** Compatibility projection governed by
 * {@link WORD_COLLAPSED_BORDER_ROW_TRACK_FOOTPRINT}. */
export function wordCollapsedBorderRowTrackFootprintPt(
  exact: boolean,
  topRuleWidthPt: number,
  tableBottomRuleWidthPt: number,
): number {
  // An exact row's authored height already holds its top rule.
  return (exact ? 0 : Math.max(0, topRuleWidthPt)) + Math.max(0, tableBottomRuleWidthPt);
}

export function wordAuthoredBorderParticipates(
  authoredStyle: string | null | undefined,
): boolean {
  // `word-table-border-layer-cascade` owns this pre-conflict distinction.
  return authoredStyle !== null
    && authoredStyle !== undefined
    && authoredStyle !== 'none';
}

export function wordAlignedTableOriginPt(
  alignedPt: number,
  indentPt: number,
  bidiVisual: boolean,
): number {
  return bidiVisual ? alignedPt - indentPt : alignedPt + indentPt;
}

export function wordSpacedCellInsideBorderOverridesTable(input: Readonly<{
  spacingPt: number;
  directStyle: string | null | undefined;
  conditionalInsideStyle: string | null | undefined;
}>): boolean {
  return input.spacingPt > 0
    && !wordAuthoredBorderParticipates(input.directStyle)
    && wordAuthoredBorderParticipates(input.conditionalInsideStyle);
}

export function wordExactRowVerticalClipBounds(
  cellFlowBounds: LayoutRect,
  containingFlowBounds: LayoutRect,
): LayoutRect {
  // The exact trHeight constraint is block-axis-only. Keep the containing
  // flow's inline spill area, but extend it to any signed §17.4.50 tblInd
  // placement owned by this cell so a table shifted into the leading margin
  // is not clipped back to the ordinary text band.
  const xPt = Math.min(cellFlowBounds.xPt, containingFlowBounds.xPt);
  const rightPt = Math.max(
    cellFlowBounds.xPt + cellFlowBounds.widthPt,
    containingFlowBounds.xPt + containingFlowBounds.widthPt,
  );
  return Object.freeze({
    xPt,
    yPt: cellFlowBounds.yPt,
    widthPt: rightPt - xPt,
    heightPt: cellFlowBounds.heightPt,
  });
}

/** How far a table fragment of `extentPt` runs past a band of `bandPt`
 * that it may not exceed: 0 in a context that keeps an over-band fragment
 * (TableFragmentContext.keepsOverBandFragment, which names them).
 * {@link LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP}. The one statement of that
 * policy: row selection (table-pagination.ts partialRow, which defers or
 * places the row) and the clip of the materialized fragment
 * (materializeFragment) both read it, so they cannot disagree about which
 * fragments it governs. */
export function tableFragmentPastBandPt(
  keepsOverBandFragment: string | undefined,
  extentPt: number,
  bandPt: number,
): number {
  return keepsOverBandFragment === undefined ? Math.max(0, extentPt - bandPt) : 0;
}

/** Word decision under {@link WORD_OVER_BAND_EXACT_ROW} for a row the band
 * left does not hold, on a band no fresh page enlarges: `unclipped` (whole,
 * painted past the band), `clip` (whole, clipped at the band end),
 * `clip-from-row-top` (whole, painted from its top for the height of a fresh
 * band, below repeated header rows), or null where the rule does not govern
 * the row and the earlier path decides. */
export function wordOverBandExactRow(input: Readonly<{
  /** TableFragmentContext.overBandExactRow. */
  policy: 'unclipped' | 'band-clip' | undefined;
  heightRule: 'auto' | 'atLeast' | 'exact';
  /** Some cell of the row opens or continues a vertical merge. */
  inVerticalMerge: boolean;
  /** The row's content, nested tables included, refers to a footnote:
   * the rule does not govern the row, in any mode. Asked of every row of
   * exact height the band does not hold, before the rule decides anything. */
  refersToFootnote: () => boolean;
  /** The row is of the outermost table, below its repeated header rows. */
  belowRepeatedHeaderRows: boolean;
}>): 'unclipped' | 'clip' | 'clip-from-row-top' | null {
  if (input.policy === undefined || input.heightRule !== 'exact' || input.inVerticalMerge) return null;
  if (input.refersToFootnote()) return null;
  if (input.policy === 'unclipped') return 'unclipped';
  return input.belowRepeatedHeaderRows ? 'clip-from-row-top' : 'clip';
}

export function wordOverPageCantSplitRow(input: Readonly<{
  compatibility: 'word' | 'standard';
  availableHeightPt: number;
  freshPageHeightPt: number;
  epsilonPt: number;
  heightRule: 'auto' | 'atLeast' | 'exact';
  /** TableFragmentContext.overBandCantSplitRow. */
  policy: 'continue' | 'whole' | undefined;
  /** Whether the row holds units a continuation can pass; asked only where
   * the answer decides. */
  hasSelectableUnit: () => boolean;
  refersToFootnote: () => boolean;
}>): 'continue' | 'whole' | 'clip' | null {
  if (input.compatibility !== 'word'
    || input.availableHeightPt + input.epsilonPt < input.freshPageHeightPt) return null;
  // An exact row is one fragment in every mode; its extent is decided with
  // the exact rows, not here.
  if (input.heightRule === 'exact') return 'clip';
  // Windows Word #2505, mode 15: even when later headers cover the
  // band, the 15-line row flows 10 + 1 + 1 + 1 + 1 + 1 (§17.4.6).
  // A covered band cannot admit a footnote. Keep the previous clip
  // for unmeasured footnoted rows before starting a continuation.
  if (input.policy === 'continue'
    && ((input.freshPageHeightPt <= input.epsilonPt && input.refersToFootnote()) || !input.hasSelectableUnit())) return 'clip';
  return input.policy ?? 'clip';
}

/** ECMA-376 §17.4.6 keeps a cantSplit row on one page and does not except a
 * floating table (§17.4.57). */
export const WORD_FLOATING_TABLE_CANT_SPLIT = defineCompatibilityRule({
  id: 'word-floating-table-cant-split',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'floating-table-cant-split',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In compatibility mode 15 a row of a floating table is cut at the page end as if it had no cantSplit; before mode 15, and in a table of the text in both modes, cantSplit moves the row to the next page. Windows Word, eight tables each floating (w:vertAnchor="text") and in the text, modes 14 and 15: two or four lines of 20pt left on the page, a first or second row of 6 lines, automatic or at least 40pt high, the last row of a vertical merge with 3 lines beside a merged cell of 2 or 9 lines, and a row of 36 lines, taller than a page. Not measured: the other earlier modes and an omitted mode, which follow mode 14; vertical sections, which keep cantSplit; other anchors, which are cut alike (word-floating-table-tall-row measured a tall row on a page anchor).',
});

export const WORD_FLOATING_TABLE_MOVES_WITH_OFFSET = defineCompatibilityRule({
  id: 'word-floating-table-moves-with-offset',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'floating-table-moved-offset',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A table anchored to text (w:vertAnchor="text") of which no row fits on the page moves to the next page together with its anchor paragraph and keeps w:tblpY there: the paragraph starts at the text top and the table stands tblpY below it. A table that is cut continues at the text top. Windows Word, ten cases each in modes 14 and 15: tblpY 0, 20, 30, 60 and 200pt, no to five lines of room, three rows of one line, a row at least 100pt high and a row of exactly 60pt. Accepted differences: with room left for the anchor paragraph but not for the table, mode 14 instead leaves the first row on the page, past the text area; and with tblpY -20pt and no room for the anchor paragraph Word moves the whole table, while its first row, which fits, is left here. Library choice: a table that finds no room at its offset on the next page either starts at the text top.',
});

export const WORD_FLOATING_TABLE_TALL_ROW = defineCompatibilityRule({
  id: 'word-floating-table-tall-row',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'floating-table-tall-row',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A row of a floating table (§17.4.57) that no page holds. ECMA-376 lets a row continue on the next page unless it is cantSplit (§17.4.6) and does not say what a floating table does. Windows Word PDF controls: 34 documents in compatibility modes 14 and 15, a page with 648pt of text, a table of one row with 60 lines of 14pt (130 in one pair) at the top of the page, below 20 and 42 lines, and 300pt below the page top (w:vertAnchor="page"). In both modes a row of automatic height is cut where the page ends, at once and over as many pages as it needs, the row after it following its last lines. Mode 15: cantSplit is ignored; an atLeast row whose minimum (860pt) no page holds moves to the next page and is cut from there on; an exact row moves to the next page and is placed whole, not from the top margin but as high as it needs to end on the page, at most at the page top. Mode 14: cantSplit, atLeast and exact rows move to the next page and are placed whole from the top margin, their lines past the page edge on no page; a page-anchored cantSplit row stays on its page, moved up as word-page-anchored-table-text-area-move has it, and takes no page from the text. No line is printed twice in any case. Not measured: the other earlier modes and an omitted mode, which follow mode 14; w:vertAnchor="margin" and page-anchored atLeast and exact rows, which are raised like the page-anchored cantSplit row; and vertical sections, where every row is cut. Not reproduced: Word places the page-anchored table of automatic row height 110.5pt above its authored place (43 lines in mode 14, 37 in mode 15); it is cut at its authored place here. Rows of a vertical merge are cut, so that the rows after them show the rest of the merged cell.',
});

/** {@link WORD_FLOATING_TABLE_TALL_ROW} for a row taller than a page band:
 * cut where it stands (`continue`), cut from a page start on, or placed whole
 * at one. Null where the rule is off. */
export function wordFloatingTableTallRow(
  policy: 'continue' | 'whole' | undefined,
  row: Pick<TableRowLayoutInput, 'heightRule' | 'heightPt' | 'cantSplit' | 'cells'>,
  freshHeightPt: number,
): 'continue' | 'continue-from-page-start' | 'whole' | null {
  if (policy === undefined) return null;
  if (row.cells.some((cell) => cell.verticalMerge !== 'none')) return 'continue';
  if (row.heightRule === 'exact') return 'whole';
  const tallMinimum = row.heightRule === 'atLeast' && (row.heightPt ?? 0) > freshHeightPt;
  if (policy === 'whole') return row.cantSplit || tallMinimum ? 'whole' : 'continue';
  return tallMinimum ? 'continue-from-page-start' : 'continue';
}

/** Word observation under {@link WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY}.
 * ECMA-376 §§17.4.6, 17.4.80 define cantSplit and row-height constraints but
 * do not prescribe this page-cut choice. A row moves only to a page that gains
 * it something: one that holds an exact row, or an atLeast row's minimum. */
export function wordRelocatesAuthoredHeightRowAtPageBoundary(input: Readonly<{
  compatibility: 'word' | 'standard';
  heightRule: 'auto' | 'atLeast' | 'exact';
  /** The row is in a nested table and the compatibility mode is below 15. */
  nestedBeforeMode15: boolean;
  repeatedHeader: boolean;
  authoredHeightPt: number | null;
  availableHeightPt: number;
  wholeHeightPt: number;
  freshAvailableHeightPt: number;
  epsilonPt: number;
}>): boolean {
  return input.compatibility === 'word'
    && !input.repeatedHeader
    && (input.heightRule === 'exact' || input.heightRule === 'atLeast')
    && input.authoredHeightPt !== null
    && (!input.nestedBeforeMode15 || input.heightRule === 'exact'
      || input.wholeHeightPt <= input.authoredHeightPt + input.epsilonPt)
    && input.authoredHeightPt > input.availableHeightPt + input.epsilonPt
    && (input.heightRule === 'atLeast' ? input.authoredHeightPt : input.wholeHeightPt)
      <= input.freshAvailableHeightPt + input.epsilonPt;
}

/** Compatibility projection governed by {@link WORD_PARALLEL_PARAGRAPH_ROW_CUT}. */
export function wordRelocatesParallelParagraphRowCut(input: Readonly<{
  compatibility: 'word' | 'standard';
  hasUnfinishedParagraphWithoutProgress: boolean;
}>): boolean {
  return input.compatibility === 'word' && input.hasUnfinishedParagraphWithoutProgress;
}

export const WORD_TABLE_BORDER_STYLE_PRECEDENCE = Object.freeze([
  'single', 'thick', 'double', 'dotted', 'dashed', 'dotDash', 'dotDotDash', 'triple',
  'thinThickSmallGap', 'thickThinSmallGap', 'thinThickThinSmallGap', 'thinThickMediumGap',
  'thickThinMediumGap', 'thinThickThinMediumGap', 'thinThickLargeGap', 'thickThinLargeGap',
  'thinThickThinLargeGap', 'wave', 'doubleWave', 'dashSmallGap', 'dashDotStroked',
  'threeDEmboss', 'threeDEngrave', 'outset', 'inset',
] as const);

const WORD_BORDER_NUMBER: Readonly<Record<string, number>> = Object.freeze({
  single: 1,
  thick: 2,
  double: 3,
  dotDash: 8,
  dotDotDash: 9,
  triple: 10,
  thinThickSmallGap: 11,
  thickThinSmallGap: 12,
  thinThickThinSmallGap: 13,
  thinThickMediumGap: 14,
  thickThinMediumGap: 15,
  thinThickThinMediumGap: 16,
  thinThickLargeGap: 17,
  thickThinLargeGap: 18,
  thinThickThinLargeGap: 19,
  wave: 20,
  doubleWave: 21,
  dashSmallGap: 22,
  dashDotStroked: 23,
  threeDEmboss: 24,
  threeDEngrave: 25,
  outset: 26,
  inset: 27,
});

export function wordTableBorderWeight(
  style: string,
  widthPt: number,
): number {
  if (style === 'dotted' || style === 'dashed') return 1;
  return Math.max(0, widthPt) * 8 * (ownValue(WORD_BORDER_NUMBER, style) ?? 0);
}

/** Applied by the parser (`cell_cond`). */
export const WORD_TABLE_CORNER_CELL_BORDERS = defineCompatibilityRule({
  id: 'word-table-corner-cell-borders',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word', version: '16.0.20625', platform: 'Windows' },
  description: 'ECMA-376 §17.7.6 applies the first and last column formats of a table style after the first and last row formats. For the borders of a cell that belongs to both, Windows Word takes the edges the row format states before those of the column format: with the built-in Medium List 2 (tblLook 04A0 and 05E0, modes 14, 15 and none) the header row, which clears its side borders, has no vertical rule beside its first cell, and the last row keeps its top rule over the whole width, though the column formats state the opposite. The left and right borders of a row format are the ends of the row, and between its cells it speaks through insideV: a style whose header and last row clear only left and right keeps the rule of the first column beside its first cell in both rows (docx-179 B, Windows and macOS). This is applied to the corner cells where the column format states the rule; whether insideV of the table returns between the other cells of such a row was not measured, and the cleared sides still apply there. The formats of the corner cells themselves still come last, and the other properties keep the order of §17.7.6.',
});

export const WORD_TABLE_COMPOUND_BORDER_BAND = defineCompatibilityRule({
  id: 'word-table-compound-border-band',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.66 gives w:sz of a table border as the width of a line but does not say how much room a border of several lines takes. Windows Word controls (384 three-row tables: double, triple and the nine thin/thick styles beside single, w:sz 4, 6, 12 and 24, on the outside and on the inside, from tblBorders and from tcBorders, automatic and exact 16pt rows, compatibility modes 14 and 15) reserve the whole band of lines and gaps, within 0.2pt: with w = w:sz / 8, double 3w, triple 5w, small gap w + 1.5 (w + 3 with three lines), medium gap 2w (3w), large gap w + 2.25 (2w + 3). These are the bands of word-paragraph-border-flow-reservation, and the band takes the place of a single rule everywhere: above and below the text, inside an exact row, at its full width. In mode 15 the table also moves by half the band of its left border (word-table-side-rule-shift). Wave and 3-D table borders were not measured and keep w. The conflict weight keeps the authored w:sz.',
});

export const WORD_TABLE_SIDE_RULE_SHIFT = defineCompatibilityRule({
  id: 'word-table-side-rule-shift',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.28 aligns a table with the text margins and does not say whether its grid or the outside of its side rules meets the margin. In compatibility mode 15 Word moves the whole table, text included, so that the rule stays inside: a leading table right by half the band of its left border (0.25pt for a single w:sz 4, 2.25pt for a double w:sz 12, 7.5pt for a triple w:sz 24; 384 compound border controls), a right-aligned one left by half its right border (docx-162 D), a centred one not at all (docx-162 B, C), a leading bidiVisual one left by its whole border (docx-045 with 0.5pt rules, as word-table-cell-spacing-geometry has it with spacing). A centred or trailing bidiVisual table follows that rule too, which is not measured without spacing. The Word PDFs of the tables of 30 other corpus documents (single w:sz 4 and 8, fixed and AutoFit) agree within 0.05pt. Mode 14 has no shift (docx-177). The width of the table does not change, so a table as wide as the text passes the other margin by the same amount. Where the rows have different side rules the first row decides; that is not measured, nor are adjacent tables with different side rules, which shift each by its own. A leading, unindented left-to-right table nested once moves by half its own rule from the content edge of its cell (docx-159 with sz 8 and no margins, docx-021 with sz 4 and omitted ones). A table positioned by w:tblpX moves like a leading one (docx-049, docx-183 and docx-186, 0.21pt with sz 4 rules, within the 0.24pt grid of the PDF; all three have a fixed layout; 31 of the 35 pages of other documents with positioned AutoFit tables came nearer to their Word PDFs with it, none further); one with w:tblpXSpec="left" is taken to do the same, and one aligned to the right, to the centre or to the inside or outside keeps its place, none of which is measured. Scope: tables of the body in horizontal text, without cell spacing, top-level or nested as above, positioned ones only at the top level and left to right; other stories and vertical sections are not measured.',
});

export const WORD_FIXED_TABLE_CONTENT_INSET = defineCompatibilityRule({
  id: 'word-fixed-table-content-inset',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-163-merged-cell-page-cut',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In compatibility mode 15 the content of a cell keeps clear of each side as word-autofit-content-resolution has it in an AutoFit table: by the cell margin (half a point when no layer authors one) or, if larger, by half the collapsed rule on that side. The Word PDFs of 20 corpus documents with tblLayout fixed put the text of the first column 0.60pt from the margin with zero margins and sz 4 rules (14 documents; 0.25pt of it is word-table-side-rule-shift), 1.08pt with sz 8 rules (docx-164) and 0.84pt with omitted margins and sz 4 rules (docx-163, 172, 183), each within 0.1pt. The line is narrower by it too: in docx-085 A text of 120.3pt beside a float wraps in the 119.9pt that are left between the float and the rule. Scope as word-table-side-rule-shift: tables of the body in horizontal text, without cell spacing, top-level or nested once; positioned tables of fixed layout at the top level have it too (half a rule in docx-049, omitted margins in docx-183); positioned AutoFit tables do not get it, and they and positioned bidiVisual tables were not measured. A left margin that holds both half rules is taken to leave none for the right side here as well; the fixed table of docx-168 A fits that but does not decide it.',
});

/** WORD_AUTOFIT_CONTENT_RESOLUTION and WORD_FIXED_TABLE_CONTENT_INSET: the
 * distance of cell content from the sides of its cell in mode 15. A left
 * margin that holds both half rules leaves none for the right side, one that
 * holds a part the rest. */
export function wordMode15CellSideInsetsPt(
  margins: Readonly<{ left: number; right: number }>,
  omittedPt: number,
  rules: Readonly<{ leftPt: number; rightPt: number }>,
): Readonly<{ left: number; right: number }> {
  const left = Math.max(margins.left, omittedPt, rules.leftPt / 2);
  return { left, right: Math.max(margins.right, omittedPt,
    Math.min(rules.rightPt / 2, (rules.leftPt + rules.rightPt) / 2 - left)) };
}

/** {@link WORD_TABLE_COMPOUND_BORDER_BAND}: the widths of a table border of
 * ST_Border style `style` and authored line width `width` (w:sz / 8). */
export function wordTableBorderBand(
  style: string,
  width: number,
): Pick<TableBorderInput, 'widthPt' | 'strokePt'> {
  void WORD_TABLE_COMPOUND_BORDER_BAND;
  return style === 'double' || style === 'triple' || style.startsWith('thinThick') || style.startsWith('thickThin')
    ? { widthPt: wordParagraphBorderThicknessPt(style, width), strokePt: width }
    : { widthPt: width };
}

export function wordTableRowHeightRule(
  normalizedRule: 'exact' | 'atLeast' | 'auto',
  authored: boolean,
): 'exact' | 'atLeast' | 'auto' {
  return authored ? normalizedRule : 'atLeast';
}

export function wordTableCellSpacingValuePt(
  kind: string,
  dxaValuePt: number | null,
): number | null {
  if (kind === 'pct' || kind === 'auto' || kind === 'nil') return 0;
  return dxaValuePt;
}

export function wordTableMarginValuePt(input: Readonly<{
  kind: string;
  dxaValuePt: number | null;
  scope: 'cell' | 'exception' | 'table' | 'style';
  edge: 'top' | 'bottom' | 'start' | 'end';
}>): number | null {
  if (input.kind === 'dxa') return input.dxaValuePt;
  if (input.scope === 'cell' || input.scope === 'exception') return null;
  if (input.edge === 'start' || input.edge === 'end') {
    if (input.kind === 'pct' || input.kind === 'auto' || input.kind === 'nil') return 0;
  }
  return null;
}

/** ECMA-376 §17.4.50 and WORD_TABLE_ORIGIN_COMPATIBILITY: measured
 * center/end controls ignore tblInd for both placement and width fitting.
 * Margin hanging is a separate placement correction, never a width indent.
 * Unmeasured classes retain the established width/placement contract. */
export function wordTableEffectiveIndentPt(input: Readonly<{
  measured: boolean;
  justification: string | null | undefined;
  indentPt: number;
}>): number {
  return input.measured && (input.justification === 'center'
    || input.justification === 'right' || input.justification === 'end') ? 0 : input.indentPt;
}

/** WORD_TABLE_ORIGIN_COMPATIBILITY. An unresolved/unmeasured class retains
 * its established translation rather than inventing a margin default. */
export function wordTableOriginTranslationPt(input: Readonly<{
  compat: Pick<DocxCompatProfile, 'tableMode15Geometry'>;
  measured: boolean;
  justification: string | null | undefined;
  indentPt: number;
  indentAuthored: boolean;
  firstLeftMarginPt: number;
  rowLeftMarginPt: number;
  /** WORD_TABLE_NONLEADING_INDENT_SCOPE outside the origin observation. */
  nonleadingIndentIgnored?: boolean;
}>): number {
  const indentPt = wordTableEffectiveIndentPt({ ...input,
    measured: input.measured || input.nonleadingIndentIgnored === true });
  if (!input.measured) return indentPt;
  if (input.justification === 'center') return indentPt;
  if (input.justification === 'right' || input.justification === 'end') {
    return indentPt + (input.compat.tableMode15Geometry ? 0 : input.rowLeftMarginPt);
  }
  return indentPt
    - (!input.compat.tableMode15Geometry && input.indentAuthored ? input.firstLeftMarginPt : 0);
}

export const WORD_CELL_WIDOW_CONTROL = defineCompatibilityRule({
  id: 'word-cell-widow-control',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-widow-control',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.3.1.44 makes no exception for table cells. Word applies widow control in them from mode 15 on. Before mode 15, and without a compatibility mode, a row that breaks across pages leaves the first line of a cell paragraph alone at the bottom of a page or its last line alone at the top of the next one. Evidence: the Word for Windows PDFs of six documents in mode 14 break rows there; with widow control their pages end one line short. A header row (§17.4.78) keeps the control: in one of 102 documents with tables it would break inside a two-line heading, where Word moves the row as a whole.',
});

export const WORD_POSITIONED_TABLE_MARGIN_HANG = defineCompatibilityRule({
  id: 'word-positioned-table-margin-hang',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'positioned-table-margin-hang',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.4.57 positions a table and does not say which part of it stands at the position. In mode 15 it is the edge of the table, which an offset or left-aligned table has half a side rule further in (word-table-side-rule-shift). Before mode 15, and without a compatibility mode, it is the content of the first cell, as for a table in the text (word-table-origin-compatibility): an offset or left-aligned table stands one left cell margin further left, a right-aligned one the same margin further right, and a centred one keeps its place. An authored w:tblInd is added to an offset, as in the text. Evidence: the text of 46 positioned tables in the Word for Windows PDFs of 22 documents (modes 12 and 14 and none): 33 stood 5.0 to 5.5pt (their cell margin) from the place without this rule, on the side given here, and 39 are within 1pt with it; margins of 0 and four centred tables show no difference; three tables with a w:tblInd of one margin stand at the offset itself. Of 59 tables in mode 15 none stands one margin off. Not measured, and left as they were: tables that run right to left, in a cell, a header, a footer or a note.',
});

/** WORD_POSITIONED_TABLE_MARGIN_HANG before mode 15, WORD_TABLE_SIDE_RULE_SHIFT
 * in it; `leftRulePt` is the left border of the first row. */
export function wordPositionedTableHangPt(
  compat: Pick<DocxCompatProfile, 'positionedTableMarginHang' | 'tableMode15Geometry'>,
  xAlign: string | undefined,
  indentPt: number,
  leftMarginPt: number,
  leftRulePt: number,
): number {
  if (compat.tableMode15Geometry && (xAlign === undefined || xAlign === 'left')) return leftRulePt / 2;
  if (!compat.positionedTableMarginHang || xAlign === 'center') return 0;
  return xAlign === 'right' || xAlign === 'outside' ? leftMarginPt : indentPt - leftMarginPt;
}

/** Preserve grid indexes while dropping only the Office-measured unused track.
 * O(rows + columns + cells), with no parser mutation or extra content walk. */
export function wordFixedOccupiedGridInput(
  input: TableColumnLayoutInput,
  compat: Pick<DocxCompatProfile, 'tableOriginMeasuredMode'>,
  measuredScope: boolean,
): TableColumnLayoutInput {
  if (!compat.tableOriginMeasuredMode || !measuredScope
    || input.layout !== 'fixed' || input.rows.length === 0
    || !input.rows.every((row) => row.cells.length > 0
      && row.cells[0]?.columnStart === 1 && row.after === null
      && row.cells.every((cell) => cell.columnSpan === 1 && cell.preferredWidth?.kind === 'dxa' && cell.preferredWidth.value > 0))) {
    return input;
  }
  // A row occupying column zero is a measured counterexample. Only the single
  // universally skipped leading track was varied; spans, trailing skips,
  // missing preferences, and AutoFit retain their previous solver input.
  return {
    ...input,
    gridWidthsPt: input.gridWidthsPt.map((width, i) => i === 0 ? 0 : width),
    gridWidthKeys: input.gridWidthKeys?.map((key, i) => i === 0 ? null : key),
    rows: input.rows.map((row) => ({ ...row, before: null })),
  };
}

/*
 * Cell-owner row hosts. table-owner-runs.ts owns the structure (owner
 * contexts, SourceRef creation, partitioning, segment inputs, host geometry,
 * caching); the bounded compatibility policies it delegates to live here.
 *
 * Evidence boundary. ECMA-376 §17.3.1.11 defines framePr paragraph frames and
 * §17.4.57 makes a table without effective tblpPr nonfloating; neither
 * assigns a table row to a cell paragraph's frame, and MS-OI29500 2.1.43
 * defines no row promotion. The rules below are therefore office
 * observations, bounded to their control class; whatever they do not name is
 * library inference.
 *
 * Common control class (Word 16.113.3, macOS 27.0, public synthetic sources):
 * page/page notBeside carriers unless noted, a fixed 2×189pt grid with frame
 * w 378pt, horizontal text, no explicit row heights, no rotated, RTL or
 * tblpPr content. Original-open and saved/reopened full pages were exactly
 * equal, and the probes left the source and saved packages unchanged.
 * Numeric compatibility mode, exact fonts, explicit row heights, page splits,
 * tblpPr together with a carrier, other anchors and wrap modes, RTL and
 * rotated content were not observed; no universal Word behavior is claimed.
 */

/**
 * Context promotion. The 52-case context matrix varied the owning context of
 * one- and two-cell tables carrying a page/page notBeside framePr (and, where
 * tested, a width-omitted margin/text-around one). Word kept the framePr and
 * moved the row for direct roots of the body, header and footer stories. It
 * removed the framePr on save and rendered exactly the frame-free control for
 * tables nested in a body or footer cell (frame inside and beyond the flow
 * region), text box roots (unrotated, 90°, ±30°) and footnote/endnote roots.
 * The two-cell counterexamples rule out a cell-count rule and the
 * margin/text-around ones a page/page or notBeside rule: the owning context
 * decides. Contexts outside these classes are unobserved.
 */
export const WORD_CELL_OWNER_ROW_CONTEXT = defineCompatibilityRule({
  id: 'word-cell-owner-row-context',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-owner-row-context-matrix',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'A leading cell paragraph frame promotes its table row only for direct body, header and footer story roots; nested-cell, text box and note-root tables keep the frame-free result.',
});

/** {@link WORD_CELL_OWNER_ROW_CONTEXT}: `rootStory` is the story a table is a
 * direct root of, or null for a table owned by a cell at any depth. */
export function wordCellOwnerContextPromotesRows(
  rootStory: SourceRef['story'] | null,
  uprightInVerticalSection = false,
): boolean {
  // `word-vertical-section-cell-frame-stays-in-cell`
  if (uprightInVerticalSection) return false;
  return rootStory === 'body' || rootStory === 'header' || rootStory === 'footer';
}

/**
 * Boundary of {@link WORD_CELL_OWNER_ROW_CONTEXT} in vertical sections.
 * Observed in three body tables of tbRl sections (public corpus specimens
 * docx-074 and docx-079, Windows and Mac Word PDF exports): a row whose
 * first cell opens with a framePr paragraph stays in its table at its
 * natural row position, with the frame paragraph laid out as the first
 * ordinary paragraph of its cell. That holds for a frame anchored to the
 * text (hAnchor and vAnchor text, automatic height) in a one-column and in
 * a two-column section, and for a frame anchored to the page (hAnchor and
 * vAnchor page, authored x and y, exact height) in a one-column section,
 * each with wrap="around". The row is not moved to the frame position and
 * the table is not divided around it.
 *
 * Library scope: the rule covers every upright block table of a vertical
 * section (bodyTableAcquisitionState), also in the tbLrV and section-flow
 * frames, which were not measured (Word for Windows does not export a
 * tbLrV section holding such a table). Header and footer tables keep
 * WORD_CELL_OWNER_ROW_CONTEXT.
 */
export const WORD_VERTICAL_SECTION_CELL_FRAME_STAYS_IN_CELL = defineCompatibilityRule({
  id: 'word-vertical-section-cell-frame-stays-in-cell',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-079-vertical-long-table',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A leading cell paragraph frame does not promote its row in an upright block table of a vertical section: the row stays in its table and the frame paragraph is ordinary content of its cell. Evidence: Windows and Mac Word PDF exports of the public corpus specimens docx-074 (page-anchored frame, one column) and docx-079 (text-anchored frame, one and two columns), all tbRl.',
});

/**
 * Selector. Observed: a framePr on the first paragraph of the first cell moves
 * the whole row (borders and the ordinary sibling paragraphs of both cells)
 * to the frame position; the same framePr on the second paragraph renders
 * identically to the frame-free table. First-column vMerge controls (restart
 * carrier 144/90; continuation cell holding one empty paragraph): a
 * continuation whose pPr states an equal frame kept one two-row table, a
 * differing one (90/210) saved two one-row tables each at its own frame, and
 * no continuation frame saved two one-row tables with the later row in
 * ordinary flow. The continuation paragraph paints nothing, yet its own frame
 * takes part in row identity, and the restart frame is not inherited.
 *
 * Library choices: the logical first cell `cells[0]` is used, not the
 * visual-left cell of a bidiVisual table (RTL unobserved); explicit and
 * parser-defaulted dropCap `none` are one value, and `drop`, `margin` or
 * unknown tokens do not elect.
 */
export const WORD_CELL_OWNER_ROW_SELECTOR = defineCompatibilityRule({
  id: 'word-cell-owner-row-selector',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-owner-row-selector-matrix',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'A row elects the frame of its first cell\'s first paragraph, including a vertical-merge continuation\'s own stated frame; a frame on a later paragraph is inert, and an absent continuation frame is not inherited.',
});

/** {@link WORD_CELL_OWNER_ROW_SELECTOR}: the frame a row elects, or null. */
export function wordCellOwnerLeadingFrame(row: TableLayoutSource['rows'][number]): FramePr | null {
  const block = row.cells[0]?.content[0];
  if (block?.type !== 'paragraph' || !block.framePr || block.framePr.dropCap !== 'none') return null;
  return block.framePr as FramePr;
}

/**
 * Run identity. Observed: two rows with equal parsed carriers stay one
 * two-row table, the second row at its natural grid offset; rows whose
 * carriers differ in position, or only in hSpace with the same authored x/y,
 * render as independently placed hosts and save as two one-row tables, and
 * same-coordinate hosts overlap (no collision avoidance). With distinct top,
 * insideH and bottom border styles, differing carriers saved two one-row
 * tables each with the original top and bottom and no insideH, while equal
 * carriers kept top, insideH between the rows, and bottom; exact border
 * geometry was not compared. A second-column restart/continue across two rows
 * with the carrier on the first row only, on both rows at different
 * positions, or on the later row only saved two one-row tables keeping the
 * restart and an empty continue: merge markup does not decide ownership. An
 * equal-carrier merge was observed only in the first column (one two-row
 * table, merge kept; see {@link WORD_CELL_OWNER_ROW_SELECTOR}); a
 * second-column merge inside one run follows the library's grid model and
 * ECMA-376 §17.4.84, not an observation.
 */
export const WORD_CELL_OWNER_ROW_RUN_IDENTITY = defineCompatibilityRule({
  id: 'word-cell-owner-row-run-identity',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-owner-row-identity-merge-matrix',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'Adjacent electing rows with equal parsed frames stay one table; rows whose frames differ, even only in hSpace, become separate one-row hosts capped by the table top and bottom borders, regardless of vertical merges.',
});

/**
 * {@link WORD_CELL_OWNER_ROW_RUN_IDENTITY}: adjacent electing rows share one
 * run when these parsed framePr fields are equal. Only equality and the
 * hSpace difference were observed; the other fields are keyed by inference,
 * unprobed one by one. Absent w/h/x/y/xAlign/yAlign differ from any explicit
 * value, including 0 (library choice). dropCap is fixed by the selector and
 * `lines` only sizes drop caps. This is not §17.3.1.11 paragraph grouping and
 * not a claim about Word's native row-identity tuple.
 */
export function wordCellOwnerRunKey(framePr: FramePr): string {
  return stableFingerprint('w:framePr:owner-run', [
    framePr.hAnchor, framePr.vAnchor,
    framePr.x ?? null, framePr.xAlign ?? null,
    framePr.y ?? null, framePr.yAlign ?? null,
    framePr.w ?? null, framePr.h ?? null, framePr.hRule,
    framePr.wrap, framePr.hSpace, framePr.vSpace,
  ]);
}

/**
 * Host width clip. Observed: a 100pt frame over a 378pt grid clipped the
 * second cell's paint; a 378pt frame painted it. Which edge clips, the
 * absence of a vertical host clip and the retained text, search and
 * selection ownership of clipped cells are library choices made in
 * table-owner-runs.ts (finishOwnerHostLayout); RTL frames were not observed.
 */
export const WORD_CELL_OWNER_HOST_WIDTH_CLIP = defineCompatibilityRule({
  id: 'word-cell-owner-host-width-clip',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-owner-host-frame-width-clip',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'A row host whose explicit frame width is narrower than its natural grid keeps the grid and clips its paint at the frame width.',
});
