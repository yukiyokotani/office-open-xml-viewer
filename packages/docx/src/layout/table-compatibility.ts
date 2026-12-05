import type { FramePr } from '../types.js';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import { defineCompatibilityRule } from './compatibility.js';
import type { DocxCompatProfile } from './compat-profile.js';
import { stableFingerprint } from './fingerprint.js';
import type { ParagraphLayoutSource, ParagraphAcquisitionInput } from './text.js';
import type { TableLayoutSource } from './table-source-acquisition.js';
import type { TableColumnLayoutInput, LayoutRect, SourceRef, FloatingTablePositionInput, TableCellLayoutInput, TableBorderInput } from './types.js';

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

export const WORD_ROTATED_CELL_AUTO_ROW_WRAP = defineCompatibilityRule({
  id: 'word-rotated-cell-auto-row-wrap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rotated-cell-row-height-direction-rule-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'In a fixed-width table, btLr and tbRl cells with 1, 4, or 8 glyphs keep the same automatic row height as a one-line horizontal neighbor by wrapping into additional columns. Two paragraphs and an explicit line break also keep that height when their columns fit. A 20pt top/bottom margin sum adds 20pt, revealing a line-box minimum even when the glyph advance is narrower; a 60pt atLeast minimum and a five-line horizontal neighbor govern their rows; exact remains authored. A horizontal text-direction control keeps its ordinary line. These Word PDF observations cover short text fitting across a 225pt cell in compatibility mode 14; larger content and other compatibility modes are not Office-verified by this matrix.',
});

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
  description: 'In the measured top-level auto-width AutoFit tables, a column without preferred cells grows beyond its initial tblGrid toward maximum content width, up to the occurrence ceiling. Two unpreferred tracks also release saved width beyond a short column maximum. Twelve simultaneous-growth controls in modes 14/15 start at 25/25pt and use breakable ii tokens in ratios 3:2, 1:1 and 5:1, with totals of 30 (nonbinding) and 90 (binding). Nonbinding columns reach their content maxima. Binding column widths match min_i + fraction * (max_i - min_i), where fraction = (ceiling - sum(min)) / sum(max - min), capped at 1. The unequal cases distinguish this from sharing deficits over saved widths, sharing absolute maxima, equal room and sequential growth. Intrinsic maxima must be unbounded by the text band. First-column differences are at most 0.228pt and both cells have identical Word line partitions. Only two nonspanning, wholly unpreferred tracks establish simultaneous sharing; larger grids, spans, and mixed preferred/unpreferred simultaneous growth retain the previous solver result. This is a measured content-interval rule, not an empirical scale factor or an observation of arbitrary multi-column growth. Windows Word 16.0.20527 controls (blk-0898 tables batch: one-row two-cell AutoFit tables with tblW auto, tcW auto and 108-twip margins, jc left/start/center/right/end, LTR and bidiVisual, compatibility mode omitted, 11, 12, 14 and 15) content-fit such a table for every justification and mode, not only for a leading table in modes 14/15. That nonbinding fit therefore applies to a single top-level content-sized table of two unspanned unpreferred tracks (no preferred table or cell width, omitted or dxa legacy left/right margins only, no cell spacing, no row exceptions, row justification or grid skips, not positioned, not a producer outer-edge table) in a single-column body, header or footer for those modes, when the column content maxima fit the established occurrence ceiling together. Where the leading-indent band is unmeasured (nonleading tables, modes 11/12) a binding fit is unmeasured and keeps the previous solve; the width ceilings of such a table keep their previous indent inputs, so only its placement and nonbinding fit change. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export const WORD_AUTOFIT_CONTENT_RESOLUTION = defineCompatibilityRule({
  id: 'word-autofit-content-resolution',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'autofit-content-resolution',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: "Windows Word controls (A4, 464.9pt between the table's outer rules, compatibility mode 15, two paragraphs around one left-aligned unindented table with tblLayout autofit, single sz4 borders, omitted cell margins, 10.5pt monospaced text of 5.25pt per character; a cell is 1.0pt wider than its text, see the second set) resolve AutoFit columns from the cells alone; tblGrid takes no part (gridCol 72/108 with tcW 100/100 gives 100/100, and a cell without tcW in a 72pt gridCol holds 11.5pt). Per column m is the widest unbreakable content, and M is what the column takes unconstrained: the largest dxa tcW of its cells, or m if that is larger (tcW 72 with a 106pt word gives 106; tcW in one row only, or 72 in one row and 108 in the other, gives the larger; long breakable text in a 72pt tcW stays 72), or with no tcW (omitted or type auto) the widest content on one line. With tblW auto the table is the sum of M up to the ceiling: tcW 72 beside two letters is 72/11.5, beside four short words 72/79.8, beside a 106pt word 72/106; without tcW 79.8/11.5. A table narrower than the sum of M gives every column m plus the same fraction of M-m: tcW 72/108 under tblW 150, 120, 90, 60, 30 is 60.5/89.5, 49/71, 37.3/52.7, 25.8/34.2, 14.2/15.8; with a 64pt word in the second cell 54.7/95.3; three columns 60/72/108 under 150 are 38.8/45.5/65.7; tcW 300/300 at the ceiling 232.5/232.4, 200/400 with four short words 156.8/308.1; without tcW, long text beside four short words is 431.5/33.4 and long text beside half as much 304.3/160.6. A column at m=M does not move (a 106pt word in tcW 72 under tblW 180 or 150 leaves 74 or 44 for the 108pt cell). In such a table columns without tcW give way before columns with one: tcW 72 beside long text is 72/392.9, and 72/228.1 under tblW 300. A table wider than the sum of M gives the room to the columns without tcW (tcW 72 beside two letters under tblW 180 or 300 is 72/108 or 72/228.1), by M when there are several or when no column has tcW (no tcW under tblW 180: 90/90 for equal cells, 157.4/22.6 for four short words beside two letters, 162.4/17.6 for a 106pt word; three columns under 300: 232.8/33.7/33.6); when every column has tcW all grow by M (72/108 under tblW 240 is 96/144, under 100% 185.9/279; 106/108 under 300 is 148.6/151.5). A table below the sum of m is that sum (tblW 60 with a 64pt word: 64/11.5; words of 106 and 158.5pt under tblW 180). Percentage tcW is a share of the table. With tblW auto the table is wide enough for every percentage column to hold its one-line content at its share and for the other columns to hold M in the share left: 40%/60% is 11.5/17.3 for two letters, 79.8/119.7 for four short words, 106/159 for a 106pt word and the full 185.9/279 for long text; 20%/80% is 11.5/46; 40% beside no tcW 11.5/17.3; 40% beside tcW 108 is 72/108. Percentages that do not add up to 100 share the table by their ratio when no other column exists (30%/30%: 19.2/19.2, and 90/90 under tblW 180). A spanning cell: content beyond its columns is shared by m+M of each (a 237.3pt word over tcW 72/108 gives 97.6/139.7, also under tblW 180 and with the spanning row second; over cells without tcW 118.7/118.7, and 191.7/45.6 when one holds four short words; a 158.5pt word over tcW 60/72 gives 73.1/85.5), and a dxa tcW beyond its columns goes to the last of them (240 over 72/108 gives 72/168.1; 120 changes nothing). Once every span's minimum is shared, in a top-level table without a preferred table width a spanning cell without a dxa tcW over columns that all have a dxa tcW also asks for its content on one line: what that passes the M of its columns is shared by their M, each span reading the M that the minimum shares left, so row order and overlapping spans do not change it (the public specimen docx-021, Noto Sans in Windows and Mac Word PDFs: a bold heading 169.3pt on one line over three columns of tcW 24pt whose M are 24, 24.5 and 53.8 gives 39.7/40.6/89.1, where sharing by m+M would give 36.5/41.5/91.2). Only that shape was measured, and only where the grown M fit the ceiling together: spans over columns without tcW or of mixed kinds, spans with a dxa tcW, tables with a preferred width, nested tables, and tables whose grown M would bind the ceiling or meet a dxa noWrap cell keep the minimum share alone. A vertically merged cell counts as a cell of its first row. A nested table gives its cell the sum of its own m as m and its own unconstrained width as content, also when its tblW is a percentage; fixed, it gives its width. If the unconstrained width is infinite, the nested table uses the previous intrinsic solver. Nested 50/50 tcW in a 72pt tcW cell shrinks to the cell; with a 64pt word it widens the cell; in a cell without tcW under tblW 180 the cell takes its share by M and the nested table keeps 100pt; a 100% nested table without tcW fills a 72pt cell and holds only its content in a cell without tcW. A second set of controls varies what the first held fixed. Content keeps clear of each side of its cell by the cell margin, half a point when no margin is authored, or by half the collapsed rule on that side if that is larger: four short words (78.75pt) and two letters (10.5pt) without tcW are 79.8/11.5 with omitted margins and sz4 rules, 81.7/13.4 with sz24 rules, 79.3/11.0 with zero margins and sz4, 82.8/14.5 with 2pt margins under either rule, 89.5/21.4 with 5.4pt margins; without rules the text positions give 79.7, 78.9, 82.8 and 89.7 for omitted, zero, 2pt and 5.4pt margins. The same inset places the cell content, a nested table included. In compatibility mode 15 the table border box, half an outer rule beyond the grid on either side, is what the ceiling holds (464.9pt of grid with sz4 rules, 462.3pt with sz24, in 465.3pt), and a nested table without cell spacing likewise takes its grid and half its outer rules inside its cell (a fixed 100pt table makes a cell without tcW 101.5pt with omitted margins and sz4 rules, 105.9pt with sz24, 111.4pt and 113.7pt with 5.4pt margins). With 5.4pt margins the resolution is the same for jc left, center and right, tblInd of 20 and -20pt, bidiVisual, and compatibility modes 11, 12, 14, 15 and omitted: tcW 72 beside two letters 72/21.3, tcW 72/108 under tblW 150 60.9/89.1, no tcW under tblW 180 145.4/34.6, 40%/60% with four short words 89.5/134.4. Several columns without tcW beside one with it share room by M (72/199.4/28.7 under tblW 300) and give way together (72/255.9/137.0 at the ceiling); a column with tcW gives way once the others hold only their content (tcW 300 beside a 237.3pt word: 227.6/237.3). A percentage share below its content is raised to it (40% holding a 106pt word under tblW 180: 106/74). Percentage columns are served in turn as far as the table reaches (60%/60% with four short words: 79.8/53.2), and percentages that leave nothing for another column take the ceiling and leave that column its content (50%/50% beside tcW 72: 226.7/226.8/11.4). A leading left-to-right table keeps an absolute tblW beyond the ceiling (tcW 72/108 under tblW 600 in 465pt of text: 240/360); a percentage tblW is a share of the container and is held. For other justifications, a right-to-left table and modes other than 15 that was not measured and the ceiling still holds. When the content cannot fit the ceiling, each cell keeps what stands beside its content and the contents share the rest in proportion (a noWrap cell of long text beside two letters: 460.8/4.1; two equal 300pt words: 232.5/232.4). A noWrap cell without a dxa tcW asks for its content on one line (ECMA-376 §17.4.29) and is otherwise resolved like any cell; with a dxa tcW it keeps that width when the table need not shrink (four short words in tcW 72: 72/108). Scope: one AutoFit table without cell spacing in compatibility mode 11, 12, 14, 15 or omitted, in ordinary flow, without row exceptions or skipped grid columns, with legacy dxa or omitted side margins, top-level in a single-column horizontal body, or in mode 15 and leading, left-to-right and unindented nested one cell deep in a body table. Inside it, tables that have a dxa noWrap cell and either must shrink or have a percentage column, noWrap spanning cells, percentage widths on spanning cells or in spanned columns, columns covered only by spans, and rows that leave grid columns without a cell keep the previous solver, as does everything outside it. A column holding both a dxa and a percentage tcW is taken as dxa (the one control gives the same widths either way); that was not measured. The ceiling itself is the established one of each mode; only mode 15 is measured to hold the border box.",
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

export const WORD_EXACT_ROW_HEIGHT_BOTTOM_PADDING = defineCompatibilityRule({
  id: 'word-exact-row-height-bottom-padding',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.180(d)',
  },
  description: 'Word adds the largest bottom cell margin to an exact trHeight instead of treating that margin as part of the authored height.',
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
  description: '528 ordinary-table controls cover modes 11/12/14/15, LTR/RTL, leading/center/end, omitted/zero/positive/negative indentation, explicit zero/asymmetric cell margins, cell overrides, first-row exceptions, fixed/AutoFit, nested contents, borderless and full-band tables. For top-level body tables with positive dxa cell preferences, explicit legacy horizontal margins and zero spacing (fixed auto/dxa table width or AutoFit dxa table width), modes 11/12/14 hang the first cell left margin: leading placement only with authored indentation and anchored to the first row, end placement per row. Center and end ignore indentation in both placement and width fitting, as ECMA-376 §17.4.50 specifies (contrary to MS-OI29500 §2.1.155). Mode 15 removes the margin hang. Windows Word 16.0.20527 single-cell controls (5000-twip dxa table and cell, single borders, with no styles part, a styles part without a table style, or a default Normal Table style carrying tblInd 0 and 108-twip left/right margins; compatibility mode omitted, 11, 12, 14 and 15) extend this: an omitted compatibilityMode hangs exactly like mode 14 (style margins 108, tblCellMar 300/200, tcMar 400/100, tblInd 500, tblInd -300, tblInd 500 with tblCellMar left 200, right-aligned and bidiVisual tables all place text identically in both); a tblInd supplied by the table style hierarchy (the default table style\'s tblInd 0, or a basedOn style\'s tblInd 500) counts as authored indentation (modes 11 and 12 hang the style margin, tblCellMar 300 and tcMar 400 exactly like mode 14), while the same explicit margins without any tblInd in the hierarchy do not hang; a centered table never hangs; and a table nested in a cell keeps its edge at the containing cell\'s content edge in every mode (nested origins stay outside the hang). With horizontal margins omitted at every layer (cell, exception, table, style), the same top-level body structure in modes 11/12/14/15 was measured only on controls-1664 page 7 (fixed 108/180pt dxa tracks, 288pt dxa tblW, LTR and bidiVisual, justification omitted/start/end, tblInd 0 and +36pt): end justification places the table identically with tblInd 0 and +36pt in both directions, so ECMA-376 §17.4.50 ignores the indent there as well, while omitted/start justification applies it. Only that end class joins the observation; omitted-margin right/center rows, an omitted mode, mode 13, nonpositive or non-dxa cell widths and nested tables keep the previous origin behavior. Spaced tables remain unresolved and retain the previous origin behavior (the content inset of omitted margins is word-table-unspecified-horizontal-cell-margin); logical start/end margin spellings and other compatibility modes are outside the measured scope. Border rasterization is separate from nominal grid geometry. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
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
export const WORD_TABLE_MARGIN_HANG_SCOPE = defineCompatibilityRule({
  id: 'word-table-margin-hang-scope',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'table-margin-hang-classes',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'Windows Word 16.0.20527 controls (one-row two-cell 4000-twip-grid tables with 108-twip dxa tblCellMar left/right, LTR and bidiVisual, jc left/start/center/right/end, tblInd omitted, +720, -360 and a table-style tblInd 720; compatibility mode omitted, 11, 12, 14 and 15) hang the first cell left margin exactly as word-table-origin-compatibility does for its measured class: in every mode except 15, a leading table with an indent (direct or from the table style) moves left by the row left margin, and a right or end table moves right by it; center tables and mode 15 do not hang. In the body this holds whatever the widths: tcW pct, auto, nil, omitted and dxa 0; tblW pct and auto; fixed and AutoFit. Top-level tables of the explicit-margin class hang identically in a header, a footer and a footnote. In a page-anchored text box only the leading hang applies; right and end tables keep their trailing edge at the inner band. A percentage tblW in the hanging modes is a share of the text band plus the first row outer margins (40% = 197.08pt = 0.4 x (481.9 + 10.8)pt, against 0.4 x 481.9pt in mode 15); this width part applies to page-owned stories (single-column body, header, footer). The rule applies to single tables inside word-table-nonleading-indent-scope; multiple rows anchor and hang per row as word-table-origin-compatibility measured, while adjacent-table (§17.4.37) groups keep the previous behavior. Cell spacing (tracked separately), omitted, logical or non-dxa margins, row-level justification or exceptions, authored gridBefore/gridAfter, nested, floating and vertical-text tables, quarter-turned text boxes, endnotes and other compatibility modes were not measured and keep the previous behavior.',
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
    const physicalBorderShift = center ? 0 : (leading !== input.bidi ? 1 : -1) * input.borderPt / 2;
    const physicalShift = physicalBorderShift - (input.bidi ? input.borderPt / 2 : 0);
    return indent + (input.bidi ? -physicalShift : physicalShift);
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
 * DOCX parser applies this fallback (parser.rs, table cell margins), after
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
  description: 'Preserve the established exact-row overflow behavior that clips the owned vertical interval without clipping nested table ink horizontally to the cell box (a rotated cell is clipped to its edges as well: word-cell-content-clip). Library policy, no Office measurement: vertical-only clipping of exact-height rows; [MS-OI29500] §2.1.180(d) covers only the exact height.',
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
  description: 'ECMA-376 §17.4 defines no clipping of cell content; an exact line (§17.3.1.33) or a run position (§17.3.2.24) can push an inline object past the cell. Windows Word 16.0.20625 controls (compatibility modes omitted, 12, 14 and 15; 40x30pt DrawingML pictures raised 5pt or lowered 10/15pt in exact 24pt lines; table borders none, 0.5pt and 3pt; cell margins 0 or 10pt top/bottom, table-level and tcMar; paragraph spacing 12pt before/after; atLeast 100pt rows with vAlign top/center/bottom; one, three and wrapped exact lines; a short cell beside a taller one; vertically merged, gridSpan and cell-spacing cells; exact 30/48pt rows; a row split across pages; a table in the header and in a text box; tbRl and bidiVisual cells) clip the paragraphs of each cell to one box: horizontally the cell from its left rule to its right edge (left and right margins included; a 300pt picture in a 144pt cell is cut at the cell edge, on the trailing side in a bidiVisual table too), vertically from below the top rule and top margin to above the bottom margin (paragraph spacing and vAlign slack included). The box is the cell, not the line: a picture overlapping a neighbouring line inside the cell is drawn whole, and one crossing the cell edge is cut there whichever line holds it. The same box clips text, DrawingML pictures (a 60pt picture in a 24pt line), WPS shapes, a merged cell over its whole span, a row fragment at its page top, and an exact row (to the row box). VML pictures are not clipped and overlap the table rules; floating wrapNone pictures (layoutInCell on or off) are not clipped; a nested table wider than its cell is painted whole, its own cells clipping their content. Library scope: the left edge is the cell grid edge, because this layout paints a cell rule centred on that edge rather than inside the cell; an exact row keeps its established clip (word-exact-row-vertical-clip-only: the exact row interval, bounded horizontally by the containing flow band widened to the cell, wordExactRowVerticalClipBounds), under which its nested tables and every other drawing still paint; its paragraphs gain the horizontal cell edges for text and inline content, and a layoutInCell member of a DrawingML wp:anchor group takes only the vertical interval of that clip (wordExactRowDrawingKeepsBlockIntervalOnly, wordExactRowLayoutInCellDrawingClipBounds, applied in the page paint plan, page-layers.ts, which paints every anchored drawing of a body, header, footer or note table and which the element index follows; the story anchors of its text boxes keep the whole clip; a table in a text box story is painted directly and holds no such drawing, its anchors being inline, word-story-anchor-inline, or page-positioned, word-story-vml-page-position; Windows and Mac Word 16 PDFs of the docx-048 specimen, section B: a page-wide behindDoc layoutInCell group in an exact row runs past the cell right edge to the page edge; the row interval was not tested, the band fills it exactly; a single DrawingML picture or shape anchor, VML shapes, whose allowincell defaults to true, and anchors without layoutInCell were not measured and keep the clip); rotated cells clip all their content to the cell (exact rows to the row height within the cell edges); paint widens the clip to whole device pixels so content flush with the cell edge is not faded by a second fractional edge; hit testing, comment and find highlights and the text layer honour the same clip; VML shapes, VML text boxes and picture bullets were not measured and follow the clip (only VML pictures escape).',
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

/** Half-width of a clip rectangle that bounds the block axis only. */
const UNBOUNDED_CLIP_HALF_WIDTH_PT = 1e6;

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

export const WORD_OVER_PAGE_CANT_SPLIT_CLIP = defineCompatibilityRule({
  id: 'word-over-page-cant-split-clip',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.120',
  },
  description: 'Word starts an over-page cantSplit row on a fresh page and clips its overflow instead of synthesizing a row continuation. The note does not distinguish a nested row; as a library reading without an Office measurement, the page of a nested row is the fresh band of its table: the content band of the enclosing cell on a fresh page, not the page band, which no nested table inside a cell with margins, rules or repeated headers is ever given.',
});

/** Consumed by table-pagination.ts partialRow (the re-selection, and the
 * selection every enclosing row keeps: TableFragmentResult.wholeSource),
 * nestedTableFragmentContext (a nested table's own fresh band) and by the
 * containment limit of table.ts measureTableCellBlockFlowHeightPt. */
export const LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP = defineCompatibilityRule({
  id: 'library-over-page-table-cell-unit-clip',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/table-pagination.test.ts#clips an over-page first cell line on a fresh page and continues the cell on the next page',
  },
  description: 'Library policy, applied in every compatibility mode (the row growth is Office-evidenced, the rest is not measured): ECMA-376 §17.4.6 lets a splittable row continue across pages but defines nothing for a cell unit that no page can hold. When a row fragment on a fresh band (nothing but repeated header rows above it, so relocating cannot gain space) would otherwise select nothing, whether because no cell progresses or because word-parallel-paragraph-row-cut rejects a cut that leaves a blocked paragraph cell behind, the row is re-selected once: a layoutInCell containment interval (§20.4.2.3) whose own extent exceeds the fresh content band stops charging admission, so the text around its drawing keeps flowing, and a first line or block still taller than the band is retained alone. The recovered cells are materialized as admitted: a left-out containment interval does not offset the text below a drawing that starts above it, but grows the row to the band when the own height of the drawing exceeds the band (a small drawing placed far down does not), as Windows and Mac Word 16 PDFs of the docx-085 specimen show (a 66-line cell float on a 60-line page fills the page band and is clipped there), and the cells are laid out from their top because a centered or bottom vAlign (§17.4.84) would align against the over-band row, so every admitted line is painted inside the band. The fragment is clipped at the band end and its remaining content continues on the next page. The same holds at every nesting depth: the fresh band of a nested table is the content band of its cell on a fresh page (the page band less every enclosing cell margin, row rule, cell spacing and repeated header row), the re-selection governs only the cell units of the row itself, so a table nested in a recovered cell recovers in its own band, and every enclosing row and table materializes a recovered or clipped fragment exactly as selected instead of its source layout, whether or not the row completes; floating-table anchors are resolved against the same placement. Content below the band end (part of an over-band unit, or of a drawing) is not painted. This is a recovery from an otherwise non-converging pagination, not a claim about Word or the specification beyond the row growth for a downward-extending anchor that docx-085 shows (growth for an anchor reaching above its paragraph is library policy); the warning channel is reserved for caller opt-outs, so it reports nothing. In an exactly empty body interval (a header or footer covering the body area leaves the page zero extent, #2443; the next page decides for itself; a positive extent, however small, keeps the clipped pagination above) a clip would paint nothing and the hidden overflow could be charged to no page, so an ordinary in-flow body table there is placed one whole row per page: the row is selected against a band equal to the retained table extent plus the current row height, so it and every table nested in it are laid out as on a page with room, and it is painted unclipped at the interval start with no flow extent, as a body paragraph line there is. Each fragment holds exactly one logical row: a row continued from an earlier page with a band ends its page, and a zero-height row takes its own. Header rows are not repeated (a repeated header would be the one unit of every page); a table reached on a page that already holds content, or continuing after a row, starts the next page, never the next column (every column shares the empty interval); the content after the table starts on the next page. The interval start can lie at or below the page bottom (a header taller than the page), where the row, like a body paragraph line there, is not visible; the docx-095 Windows Word PDF draws no body text in that case either. The hidden overflow of a fragment clipped on a page that has a body band (word-over-page-cell-break-occupancy) stops being charged at a page whose body interval has zero extent, and the content after the table continues from the last page with a band. That placement is library policy chosen to match the paragraph case (pinned by header-footer-frame.test.ts, body tables under headers and footers taller than the body area). Related Windows Word controls do not cover an empty interval but agree with the whole-row choice: a positive band that a header or footer narrows below a row is word-story-narrowed-band-row-first-unit. ',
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
  description: 'A header or footer that extends past its margin narrows the page body interval (§17.6.11). Before compatibility mode 15, at the start of a page with such a narrowed but positive interval, Word places a body table row that the interval does not hold whole at the interval start, in the first column, unclipped and past the band; its overflow takes no further page, and the page ends there: the next row, or the content after the table, starts the next page, and the remaining columns of the page stay empty. Evidence (#2491): Windows Word PDF controls without settings.xml, a 140x200pt page with 10pt top and bottom margins, 5pt header and footer distances, Arial 10pt auto-spaced lines, an 8-line header and an 8-line footer (both shown whole, word-header-footer-displayed-extent) leaving a band of about 6pt from y 97.8pt, and a body of a 3-row bordered table then a paragraph. One-line rows: each row whole at the band start, one per page, the paragraph on page 4. First row a header row (§17.4.49): the same pages; the header row is not repeated above the second and third rows. First row of three paragraphs: its three lines on page 1 at 97.8pt, 109.4pt and 120.9pt, then one row per page. Two 55pt columns and a 50pt table: every row in the first column, one per page; the second column is never used, and the two lines of the paragraph that follows are one per page in the first column as well. Exact rows of 150pt and of 250pt (the second taller than the page): each whole at the band start, one per page. Rule (table-pagination.ts takeTableFragment), for the fragment of an ordinary in-flow body table that starts a physical page in the first column the page populates (nothing is placed on the page, the cursor is at the start of the body interval, no column of the page is left behind: body-paginator.ts storyNarrowedPageStart) whose interval the header or footer that page shows narrows below the margins of the section that owns the page, where the next page offers no taller band: the ordinary pagination stands whenever its fragment lies within the band unclipped (rows that fit, a row cut at a line the band holds, repeated header rows above them). When it does not, the repeated header rows are left out and the question is asked again. When the band still does not hold the first unit of the row, the whole logical row is placed alone at the band start, of any height and line count, laid out as on a page with room, unclipped; it charges the flow the band, and the page ends with it. Body paragraph lines in such a band are already placed one per page in the first column by the ordinary pagination, in every mode. Unmeasured, chosen here: a band that holds some rows or lines keeps the ordinary pagination for them (the controls measure only a band that holds no row); header rows the band holds are left out only above a row whose first unit the band does not hold below them; a cantSplit row is placed whole as any row is. Unmeasured, kept exactly as the ordinary pagination (clipped at the band, hidden overflow charged to the following pages): a table that starts a later column of the page (after a column break or a nextColumn section start); a table reached below other content of its page or pushed down by a float (it starts the next page, where the rule applies); a fragment that admits footnotes, or a page that already holds some (their area starts at the band end, where a row painted past the band would lie over them): it keeps the clip, but like the whole row it charges no hidden continuation page, repeated header rows that leave the band no room to paint the row below them stay left out, a row whose authored track exceeds the band is clipped at the band end, and a fragment whose notes do not fit beside it is clipped again at the band the notes leave, when they leave one; a page followed by a page with a taller band (the table moves there); a floating, vertical upright or owner-segmented table; a row that begins with a nested table (the nested table is clipped in its own cell band, one nested row per page); compatibility mode 15 and a producer that shows stories whole (compat-profile.ts storyNarrowedBandRowFirstUnit). Every path of this rule runs only at such a page start; any other page, in every mode, keeps the ordinary pagination. The reserve-free first layout pass, which opens every page with the band of its margins, recognises the page by measuring its stories, and only for a fragment that band cannot place. An exactly empty interval keeps library-over-page-table-cell-unit-clip, which places its rows the same way.',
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

export const WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY = defineCompatibilityRule({
  id: 'word-authored-row-height-page-boundary',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'ordinary-table-row-height-boundary-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'Word relocates an ordinary splittable exact-height row, or an atLeast row whose authored minimum governs its complete height, when that height exceeds the remaining page band and fits a fresh page. A shorter atLeast minimum permits content fragmentation; an auto row may fragment. Tested with cantSplit on/off, fitting/overflow bands, and keepLines/widow controls. Repeated headers and atLeast rows expanded by content are outside this observation.',
});

export const WORD_CELL_OWNED_ANCHOR_PAGE_CUT = defineCompatibilityRule({
  id: 'word-cell-owned-anchor-page-cut',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-owned-anchor-page-band-boundary',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'For an atLeast row without cantSplit containing a layoutInCell, allowOverlap wrapNone image, Word permits the image past its row border while the image stays in the page body band. Controlled preceding-spacing cases at 0pt and 40pt kept the row; at 80pt Word moved the complete row to the next page. A separate near-edge control confirmed that trailing empty cell paragraphs may still form an empty row continuation. Other anchor wrap/row-height combinations and over-page images are outside this observation.',
});

/** Compatibility choice governed by {@link WORD_CELL_OWNED_ANCHOR_PAGE_CUT}.
 * Geometry detection remains in the table paginator; this gate only chooses
 * the observed Word page cut when a fresh page offers more room. */
export function wordDefersCellOwnedAnchorPastPageBand(input: Readonly<{
  compatibility: 'word' | 'standard';
  availableHeightPt: number;
  freshPageHeightPt: number;
  epsilonPt: number;
}>): boolean {
  return input.compatibility === 'word'
    && input.availableHeightPt + input.epsilonPt < input.freshPageHeightPt;
}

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

export const WORD_EFFECTIVE_FLOATING_TABLE_POSITIONING = defineCompatibilityRule({
  id: 'word-effective-floating-table-positioning',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.162',
  },
  description: 'Use parser-retained effective positioning status rather than lexical tblpPr presence to decide whether a table leaves ordinary flow.',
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
  description: 'ECMA-376 §17.4.85 vMerge joins cells into one merged cell, so no horizontal rule is drawn between its rows, and §17.4.66 tcBorders does not say whether a merged constituent\'s own bottom border still takes space. Windows Word 16.0.20527 controls (4-row tables of 20pt atLeast rows, Times New Roman 11pt, vAlign bottom text; two- and three-row merges in the first column, ending on or before the last row; single 0.5pt and 3pt borders; on and off a 20pt line grid; with and without adjustLineHeightInTable; compatibility modes 14 and 15) show that the bottom border of every constituent except the last one is charged to the row below it like an ordinary rule between rows, though it is not drawn: a 0.5pt border on the first merged cell makes the next row 0.5pt taller and moves its text down 0.5pt (3pt: 3pt), a three-row merge charges both interior borders, a taller next row still grows by the border, and a border only on the last constituent charges nothing inside the merge. The table bottom keeps the terminal continuation border (WORD_VERTICAL_MERGE_TERMINAL_BORDER). The controls set the borders on the cells themselves; a table-level insideH reaching a merged cell was not measured and charges nothing.',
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
    kind: 'regression-test',
    reference: 'packages/docx/src/vertical-table-upright.test.ts#the table advances the flow by its PHYSICAL WIDTH; body text stays vertical',
  },
  description: 'Paint a block table in an upright physical frame within a vertical section and charge its physical width as the body-flow advance. Evidence (observed Office behaviour): Word output adjudicated in issue #988 (item 4) and PR #999.',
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
  description: 'An upright block table of a vertical section (WORD_VERTICAL_SECTION_UPRIGHT_BLOCK_TABLE) runs its rows down the physical band from the column top. In a one-column section a table whose rows do not fit that band starts the next page when content precedes it on its page; on a page it starts, whole rows fill the band and the rest continues at the column top of the next page, and a row taller than the band takes a page of its own. A table of a two-column section is never split. A keepNext paragraph is kept with the table by its physical width, the block extent the table charges, so a paragraph before a table too wide for the block extent left moves to the next page with it. Evidence: Windows Word 16.0.20527 PDF exports of synthetic A4 tbRl and tbLrV sections recorded in PR #2326: a 60-row table after a paragraph starts the next page and splits there between rows 49 and 50; first on its page it splits in place; two rows taller than the band take a page each; a 30-row table in two columns stays whole; a keepNext paragraph before a too-wide table moves with it. Library scope: the ordinary rows of a table split by a cell-owner host row (table-owner-runs.ts) are placed as an upright table of their own, so after the host they follow the same rule; where Word places them was not measured. A table directly after a keepNext paragraph splits where it is rather than moving away from that paragraph, and a table whose repeated header rows leave no room for a body row in the band is taken whole; neither was measured.',
});

export function wordExactRowFloorPt(
  authoredHeightPt: number | null,
  bottomCellMarginsPt: readonly number[],
): number {
  return Math.max(0, authoredHeightPt ?? 0)
    + Math.max(0, ...bottomCellMarginsPt);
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

export function wordClipsOverPageCantSplitRow(input: Readonly<{
  compatibility: 'word' | 'standard';
  availableHeightPt: number;
  freshPageHeightPt: number;
  epsilonPt: number;
}>): boolean {
  return input.compatibility === 'word'
    && input.availableHeightPt + input.epsilonPt >= input.freshPageHeightPt;
}

/** Word observation under {@link WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY}.
 * ECMA-376 §§17.4.6, 17.4.80 define cantSplit and row-height constraints but
 * do not prescribe this page-cut choice. Limit relocation to a first fragment
 * whose complete row fits a fresh page. The atLeast observation covered rows
 * whose content stayed below the authored minimum; content-expanded atLeast
 * rows and over-page rows are outside the tested boundary. */
export function wordRelocatesAuthoredHeightRowAtPageBoundary(input: Readonly<{
  compatibility: 'word' | 'standard';
  heightRule: 'auto' | 'atLeast' | 'exact';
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
    && (input.heightRule === 'exact'
      || input.wholeHeightPt <= input.authoredHeightPt + input.epsilonPt)
    && input.authoredHeightPt > input.availableHeightPt + input.epsilonPt
    && input.wholeHeightPt <= input.freshAvailableHeightPt + input.epsilonPt;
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
export function wordCellOwnerContextPromotesRows(rootStory: SourceRef['story'] | null): boolean {
  return rootStory === 'body' || rootStory === 'header' || rootStory === 'footer';
}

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
