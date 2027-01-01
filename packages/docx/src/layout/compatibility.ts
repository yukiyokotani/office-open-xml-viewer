import type { CompatibilityRule, DeepReadonly } from './types.js';

function requireText(value: string, field: string): void {
  if (value.trim() === '') throw new Error(`CompatibilityRule.${field} must not be empty`);
}

/** Source-only evidence validation; production builds validate declarations and
 * emit frozen IDs via scripts/docx-compatibility-build.mjs. Rendering logic must
 * consume the ID, and must not depend on metadata or factory side effects. */
export function defineCompatibilityRule<const Rule extends CompatibilityRule>(
  rule: Rule,
): DeepReadonly<Rule> {
  requireText(rule.id, 'id');
  requireText(rule.description, 'description');
  if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(rule.id)) {
    throw new Error('CompatibilityRule.id must be a stable kebab-case identifier');
  }
  if (rule.evidence.kind === 'microsoft-note') {
    requireText(rule.evidence.reference, 'evidence.reference');
    if (!/^\[MS-[A-Z0-9]+\] §§?\d/.test(rule.evidence.reference)) {
      throw new Error('CompatibilityRule.evidence.reference must identify a Microsoft specification section');
    }
  } else if (rule.evidence.kind === 'regression-test' || rule.evidence.kind === 'library-policy') {
    requireText(rule.evidence.reference, 'evidence.reference');
    if (!/^packages\/docx\/src\/.+\.(?:test|spec)\.tsx?#[^#]+$/.test(
      rule.evidence.reference,
    )) {
      throw new Error('CompatibilityRule.evidence.reference must use DOCX path#test-title');
    }
  } else {
    requireText(rule.evidence.syntheticFixtureId, 'evidence.syntheticFixtureId');
    requireText(rule.evidence.application, 'evidence.application');
    requireText(rule.evidence.version, 'evidence.version');
    requireText(rule.evidence.platform, 'evidence.platform');
    if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(rule.evidence.syntheticFixtureId)) {
      throw new Error('CompatibilityRule.evidence.syntheticFixtureId must be kebab-case');
    }
  }
  Object.freeze(rule.evidence);
  return Object.freeze(rule) as DeepReadonly<Rule>;
}

export const WORD_SECTION_BTLR_TBRL_PAGE_FRAME = defineCompatibilityRule({
  id: 'word-section-btlr-tbrl-page-frame',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/layout/coordinate-space.test.ts#maps Transitional text direction %s to %s',
  },
  description: 'Issue #988 comment 4950296007 records that, unlike the normative ECMA-376 Part 4 §14.11.7 equivalence to lr, Word uses the tbRl page frame for section-level btLr; this rule covers only the page frame, while glyph orientation is paint-owned. Evidence (observed Office behaviour): Word output adjudicated in issue #988 and PR #996; [MS-OI29500] §2.1.558(b) states that Word ignores section-level btLr but not the tbRl mapping.',
});

export const WORD_PAGE_ANCHORED_TABLE_TEXT_AREA_MOVE = defineCompatibilityRule({
  id: 'word-page-anchored-table-text-area-move',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-1902-page-anchored-tables',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'A page- or margin-anchored floating table whose box ends below the bottom margin, or that tblOverlap="never" displacement set above the top margin, moves to the next page with the flow after it, where its authored position applies; when nothing precedes it in its region it stays. Its box is clamped only to the page edges, not to the margin band. Evidence: issue #1902 Windows controls with a full-width table at y=149pt ending at 700/737 (kept) and 740/760/790/800pt (moved; 800 clamped to the page bottom) after a paragraph, the same table first on the page (kept, clamped), margin-anchored ends 737/760pt, and a never-displaced table set at y=29pt (moved). The overlap-permitted collision deferral this replaces (word-page-anchored-table-collision-deferral) did not occur in any control.',
});

export const WORD_NEVER_TABLE_PAGE_DISPLACEMENT = defineCompatibilityRule({
  id: 'word-never-table-page-displacement',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-1902-page-anchored-tables',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'A tblOverlap="never" table stays clear of the floating objects placed before it. ECMA-376 §17.4.56 says so of other floating tables only (either table may set it), without saying where the table goes. In compatibility mode 15 Windows Word 16.0.20625 extends it to text frames (§17.3.1.11, any anchor, drop caps included) unless their w:wrap is none, and to wrapped drawings whatever their allowOverlap. Two tables keep their boxes apart; a table and a frame or drawing also keep both of their distances from text. The search order in mode 15: right of what the table meets while it ends inside its column (the text area in a section of one column), where the rows that fit are placed and the rest continue on the next page at the same distance from the margin; else down below what it meets there, again right of anything it then meets, when all of it ends above the bottom margin; else directly above when it starts at or below the top margin, unless the lines it would push down no longer fit (`word-text-table-earlier-line-push`). When above would start over the top margin but on the page, or meets another object, or its lines do not fit, the table and the flow after it go to the next column or page. When above is not on the page either, or the table meets only frames, where it stands and at each next place above the last one it meets, and none of these places is free on the page, a table that fits the text area where it stands stays there, over the object, and one that does not goes to the next page undivided. A page that holds nothing before the table is as good as the next one, so there the table takes the place above, or stays. The place is decided once for the whole table, before it is divided into fragments. In modes 12 and 14 frames are not avoided, and a table that meets tables which permit overlap only goes right of them, inside the text area, or stays over them. Evidence: issue #1902 Windows controls (16.0.20430) with a full-width never table at y=98pt over a 72pt table at y=149pt (moved below) and over a table reaching y=779pt (72pt table set above it, 120pt table moved, 160pt table kept); 75 issue #2454 Windows controls (16.0.20625) that vary the overlap setting, the compatibility mode (12, 14 and 15), the frame height, position, wrap, anchor, borders and vSpace, the table height, width and text distances, pictures, a table as the blocker, one and two blockers with the place right of, below or above the first one blocked by the second, and one and two columns. 17 more Windows controls (16.0.20625) of 2027-01-02 change one or two things each in the public specimen docx-049, whose table of 384pt stands over a page-placed frame near the foot of the page: the frame 6pt higher and lower (the table follows it), 180pt and 264pt higher with half of the rows (below it), without wrap, after the table and removed, and the table without the setting or with half of the rows (no move); the frame placed from the page, tblpY of 12pt, and the lines before the table without the caption, its space before or the anchor paragraph (the same place directly above). With the frame 180pt higher and 12 rows, or 120pt higher and all 16, the place above meets frames near the top of the page and no place above them is on the page: the table stays over the frame, its lines before it. These controls have one column and do not cover a table or drawing among the objects met, where the table stands or above: then the table goes to the next page as before. Not reproduced in two of them (the frame 6pt lower, and no anchor paragraph): the first word of the caption, 10pt wide, stands in the 14pt beside the table, where Word leaves no text, so what follows ends one line higher (see word-square-wrap-gap, which does not cover floating tables from mode 15 on). Not followed: with a frame and a place above that starts over the top margin, Word 16.0.20625 instead sets the frame at the top margin and the table above it, almost all of it off the page (327pt over the page top); the result of the #1902 table control is used there. Not explained by one order, and placed as before (right, then down, on the page): modes 12 and 14 where a table that is met sets "never" too (one control, in which Word also starts two of the tables 72pt and 12pt lower), and page- or margin-anchored tables in a section of several columns, where Word left a page-anchored table over a margin-anchored one (modes 14 and 15). Some controls are not reproduced, for reasons outside this order. Three or four "never" tables with the same tblpPr directly after one another stand below each other in Word (modes 14 and 15), as one table; they are placed side by side here. Word also moves a line that ends exactly at the top of a page- or margin-anchored table or frame below it, which here stays; in five controls with two objects (modes 14 and 15) this moves the caption before the table and with it the table. Nor is a stack of three "never" tables with a line between each, set back over those lines: Word sets them over one another there. Not covered: a frame in the page header, which Word also avoids, and a frame after the table in the source, which Word moves below the table. Unmeasured, and kept as before: tables in cells, vertical sections, and the other compatibility modes.',
});

export const WORD_TEXT_TABLE_EARLIER_LINE_PUSH = defineCompatibilityRule({
  id: 'word-text-table-earlier-line-push',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2454-never-table-frame',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.4.57 positions a floating table from its anchor paragraph and keeps text out of it, without saying what happens to text laid out before it that its box covers. Word moves those earlier lines below the table (a line that only touches the box stays), and the table keeps the place found before they moved. When they no longer leave the anchor paragraph in that column, or one of them has no room below the table, they stay where they were and the table starts the next column or page, at its authored offset from its anchor but never over the top of the page. For a table that would divide over the lines, all of its rows count, not only those the column holds. A narrower table leaves the lines beside it. Evidence: issue #2454 Windows controls in compatibility modes 12, 14 and 15 alike: a table with a negative tblpY over earlier paragraphs or inside one, with and without tblOverlap="never"; two such tables on one page, the second placed from where the first left the text; one in the first and one in the second column of a page (mode 15); a table of 72pt whose moved lines pass the bottom margin (moved to the next page; its 60pt negative offset ends at the page top there); and a table that would stand above a frame at the end of the first column, over eleven lines that then have no room there (moved to the second column). In a third set, in modes 14 and 15: a table over the first text of a page, which has no room below it (moved to the next page, also where the text fits there but not with its space before); and tables of 288pt to 960pt that would divide over the lines, on a page of 720pt (all rows moved to the next page, however empty the first is left). In a fourth, in modes 14 and 15: tables whose offset reaches 107pt to 151pt over the page top, alone or with another floating table on the page (at the page top; where one of the two that meet there is set to "never", placed from there right of the other, or below it without room). Not followed: over the first text of the first of two columns Word keeps the table there and moves the text to the second column, where the table goes here; a table taller than a column Word sets on the next page undivided. Unmeasured, and kept as before: vertical sections and continuation fragments.',
});

export const WORD_PAGE_TABLE_LATER_YIELDS = defineCompatibilityRule({
  id: 'word-page-table-later-yields',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-1902-page-anchored-tables',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'When placing page-positioned tables oscillates between pages, the later table in source order moves to the later page and the earlier one keeps its page, as Word lays tables out in document order. Evidence: issue #1902 Windows controls (a page-anchored table whose exclusion would push its own preceding text off the page moves to the next page with it) and a corpus document whose second full-width page-anchored table leaves the first on page 1.',
});

export const WORD_EMPTY_MARK_FLOAT_SIDE_GAP = defineCompatibilityRule({
  id: 'word-empty-mark-float-side-gap',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/float-line-start-one-inch.test.ts#keeps an anchor-host metric-only line on the paragraph-mark threshold',
  },
  description: 'An empty or anchor-only paragraph-mark line may start beside a frame, or from mode 15 a floating table (word-square-wrap-gap covers the others), when the available side gap can hold the paragraph mark em; Word controls also admit visible text by its next atom, rather than a universal width. The gap is measured in the column, not between the indents of the paragraph, as beside drawings. Evidence (observed Office behaviour): issue #676 / PR #696 and PR #1035; the issue #1670 controls of word-float-gap-flow (Word 16.113.2 macOS, Windows Word 16.0.20430) cover the empty-mark threshold.',
});

export function wordEmptyMarkMinimumStartWidthPx(
  paragraphMarkEmPt: number,
  scale: number,
): number {
  return paragraphMarkEmPt * scale;
}

export const WORD_SQUARE_WRAP_GAP = defineCompatibilityRule({
  id: 'word-square-wrap-gap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-square-wrap-gap',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Which free gap beside a drawing with square wrapping holds a line. (1) In every mode a gap between two drawings, or a drawing and the column\'s edge, holds a line only from 18pt on: at 17.5pt an empty paragraph and a one-letter word go below the picture, at 18pt they stand in the gap, before, after and between pictures, for marks of 8, 11 and 24pt, on and off an 18pt lines grid. The gap is measured in the column, not between the paragraph\'s indents: a 20pt gap still holds the mark of a paragraph indented into it by 5 to 15pt, whatever is left, and before mode 15 also of one indented past it by up to 100pt. (2) From mode 15 the gap holds the line only when its first word fits; else the line goes directly below the picture. (3) Before mode 15 (12 and 14 measured; see word-overlong-head-after-anchor for an omitted mode; 11 is taken with them) the only such gap of the column holds the line whatever the word needs, and the word is broken in it: "abcd" takes 2 lines and "abcdefghij" 3 in a 20pt gap. A line without width in the gap takes one character: at the gap\'s start where the far indent ends before the gap, and where the text starts when the left, first-line or hanging indent or the number leads past the gap, over the picture (left indents of 0 to 120pt beside 20, 36, 60 and 100pt gaps: "abcdef" with 36pt in a 20pt gap has a to e at 36pt on five lines and the rest below the picture). With two or more such gaps a word that fits none is not broken: the line moves down by whole line heights until the word fits (80.5pt = 13.43 + 5 lines, past a picture that ends at 73.4pt). The anchor may be in the same, an earlier or a page-anchored paragraph. The same holds with w:keepLines in the body and in table cells (see word-keep-lines-picture-strips for where such a paragraph starts), and w:keepNext, widow control, the alignment and the picture\'s distances change nothing. Windows Word controls, one property each. Before mode 15 the same holds beside a floating table (docx-177, mode 14: three empty paragraphs with 0, 14 or 106pt of indent stand in a 21pt gap beside a table, and the first words of the text after them are broken in it; nothing stands in a 7pt gap). Not covered: frames, floating tables from mode 15 on, and tight and through contours keep the first word\'s or the mark\'s width as the least gap; from mode 15 on an inline drawing wider than the gap goes below. Before mode 15 it takes the first gap in reading order and stays on its line there, whatever its width, reaching over the drawing or the page margin: Windows Word controls, 44 paragraphs in each of the modes 14 and 15, pictures of 120 to 400pt beside gaps of 200pt on either side and of 100 and 200pt on both (a 150pt picture stands in the 100pt gap), the drawing in the same or an earlier paragraph or placed on the page, alone or with letters before or after the picture; and 11 with a drawing that starts 0 or 104pt below the line. An equation was not measured and goes below. In every mode a drawing\'s anchor before a picture wider than the whole line takes no line of its own, also where the drawing does not wrap: Word PDFs of three documents with a w:wrapNone drawing before a picture 6 to 78pt wider than its column (three paragraphs in mode 15, one in mode 14) set both on one line, the picture where the anchor\'s line starts. The same lines stand in right-to-left paragraphs (Hebrew and Latin), table cells and two columns of modes 12 and 14, and in cells, columns and text boxes of mode 15; footnotes fit words in both modes. Not measured, and left as they were: a paragraph with a tab, and headers and footers before mode 15 (Word does not wrap the text of a mode 14 header around a square picture at all); vertical sections and text boxes before mode 15 follow (3) unmeasured. Known to differ: mode 15 paragraphs of 12pt and less, and an empty mode 15 paragraph whose indent is the gap\'s width, which Word keeps in the gap.',
});

export const WORD_COVERED_COLUMN_LINE = defineCompatibilityRule({
  id: 'word-covered-column-line',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'header-near-full',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §20.4.2.17 to §20.4.2.20 do not say where text goes in a column of the page that wrapped drawings leave no room for a line. In every mode a line that drawings move down goes to the first place below them that holds it, and no further than the end of the column. There it does not fit, and the text goes on in the next column or page, except for the first line of a page, which stays, in the bottom margin if need be, so that every page takes one line. From mode 15 on that line leaves the column for the next one while the page has another, and only the last column keeps it. A drawing of the header and one of the body do the same. Evidence: Windows Word PDFs (header-near-full, 73 cases in the modes 14 and 15, 20 of them also in mode 12, 12pt lines and automatic ones, one property each): square and topAndBottom boxes over one of two or three columns, over two of three, and over the whole text width, from above the body or 3 to 24pt below its start to its end, past it or 3 to 24pt above it, two boxes side by side with 6 and 17pt between them or one above the other with 6 and 12pt, in the default and the first header and in the first paragraph of the body. 24, 12, 11.5, 6 and 3pt below a box hold the line (at the box, over the end of the body), 11.5 and 6pt above it do not. Known to differ: in mode 15 a word wider than the only gap, 20pt of a page-high box, is broken there by Word, one piece on each page; here the whole words stand at the end of the column. A mode 15 header drawing over the whole page moves the text of the header past the page and the body with it, in Word as here. Not measured: a mode 15 page whose columns are all covered (its last column takes the line, as in one column), tight and through drawings, tables in the flow, and space before the first line, which is left out where it would move the line past the end.',
});

export const WORD_KEEP_LINES_PICTURE_STRIPS = defineCompatibilityRule({
  id: 'word-keep-lines-picture-strips',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-keep-lines-picture-strips',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Before mode 15 the top and the bottom edge of a drawing with square or top and bottom wrapping cut the page into strips, and a body paragraph with w:keepLines (§17.3.1.14), own or from its style, treats the end of a strip like the end of a page: when not all of its lines stand in one strip, the whole paragraph, its space before included, starts again after the strip, and again until it fits. It starts at the first line after the strip, by whole line heights; where the column has two or more usable gaps beside the drawing, at the drawing\'s bottom edge, also when the first word fits none of them. The first paragraph of a page or column, after a break or by flow, cannot start again: it fills its first strip, and the rest of its lines are kept in one strip in the same way. A paragraph that fits its strip stays there, also where a word is broken in the gap (WORD_SQUARE_WRAP_GAP). A paragraph that is higher than a page together with the strips above it is set as without the rule, which moves it to the next page (45 lines of 13.4pt with a 60pt drawing beside the first five). A paragraph with w:keepLines in a table cell is set like one without, and from mode 15 on there is no such rule. Evidence: Windows Word PDF exports of self-authored pages with MS Mincho and Calibri text of 11pt and one property changed at a time, 280 cases in each of the modes 12 or unset, 14 and 15: gaps of 24 to 420pt on either side and on both, drawings of 48 to 80pt that start 0 to 41pt below the paragraph, words that fit the gap and words that do not, 12pt before the paragraph, all alignments, every wrapping side; and 44 cases in each of the modes 14 and 15 with a second drawing or a long paragraph. A drop cap (§17.3.1.11 w:dropCap) that stands in the text bounds a strip in the same way: of paragraphs of five lines beside a cap of three, those with w:keepLines start below it, for exact and automatic lines, line breaks and running text, and those without stand beside it (Windows Word PDFs of 6 cases in the modes 14 and 15, and of 11 kept ones in the modes unset, 11, 12, 14 and 15; a paragraph that ends beside the cap and one that opens a page were not measured and follow the drawings). Known to differ: with a second drawing below the first the paragraph starts up to one line higher or lower than in Word. A paragraph longer than a page (54 to 57 lines, four cases) does not start below the drawing in Word: unless it is the first of its page it starts on the next page, its first lines fill the strip beside or above the drawing, and the rest starts on the page after that. Here it breaks on the page where it starts, its lines beside the drawing; the one that is the first of its page with the drawing 41pt down goes on below the drawing. With a second drawing anchored to a line of the paragraph Word leaves the drawing where the line stood and starts the text below both (at 87 and 100pt, here at 94 and 175pt); in the first paragraph of a page one of two such cases stands 13pt too low here. Not measured, and left out: floating tables, frames other than drop caps, tight and through contours, and text boxes.',
});

/** WORD_SQUARE_WRAP_GAP: the least width of a gap that holds a line, between
 * two drawings or a drawing and the column's edge. */
export const WORD_SQUARE_WRAP_LEAST_GAP_PT = 18;

export const WORD_FLOAT_GAP_FLOW = defineCompatibilityRule({
  id: 'word-float-gap-flow',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'float-gap-continuation',
    application: 'Microsoft Word', version: '16.113.2', platform: 'macOS 27.0' },
  description: 'Issue #1670 controlled exports in modes 14 and 15 fill successive gaps on one baseline in paragraph reading order, then restart at the leading gap of the next baseline. Two/three-gap square and rectangular tight/through controls, left/right/largest restrictions, 20–100pt gaps, 10/20pt text, alignment, indents, padding, empty marks and Hebrew RTL establish atom-fit admission, including 40pt gaps. An unbroken Latin word too wide for every gap moves below the object (word-square-wrap-gap: not with a single gap before mode 15). These controls supersede the one-inch inference from issue #676. Geometry remains fail-closed on non-finite input and unavailable polygon contours; emergency splitting is retained in a full paragraph band. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

/** ECMA-376 §21.1.2.1.1 names lIns/tIns/rIns/bIns by the edges of the text
 * rectangle; this rule records that a quarter-turned text body keeps them on
 * those physical edges. */
export const WORD_TEXT_BOX_PHYSICAL_INSETS = defineCompatibilityRule({
  id: 'word-text-box-physical-insets',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'text-box-vertical-insets',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'Windows Word 16.0.20527 controls: page-anchored 180x260pt wps text boxes (12pt Latin labels, 30 justified MS Mincho characters, Latin words) with bodyPr vert horz/vert/eaVert/vert270/wordArtVert, insets omitted, explicit 91440/45720, asymmetric l10 t20 r30 b40pt and zero, noAutofit and spAutoFit, compatibility mode omitted and 15, plus inline 200x300pt vert/eaVert/vert270 boxes. Every inset stays on its physical edge: a vert/eaVert line starts tIns below the top and ends bIns above the bottom (asymmetric: 200pt lines, first column rIns inside the right edge); a vert270 line starts bIns above the bottom (first column lIns inside the left edge); wordArtVert columns start lIns inside the left edge with lines from tIns; the inline 300pt boxes set 292.8pt lines. spAutoFit resizes a vertical box across its columns (the width, keeping its left edge) to the columns plus lIns and rIns. mongolianVert and VML-only layout-flow boxes were not measured separately; VML fallbacks carry the same bodyPr semantics. The insets start at the inner edge of the outline (issue #2069 controls: zero-inset and default-inset horizontal boxes, outline none/0.5/1/2/4pt, exact-fit justified and left CJK and Courier New lines, modes omitted and 15): every edge of the text rectangle moves in by half the outline width, so an exact-fit line wraps until the box is one outline width wider, and the first line starts half an outline width right of and below the inset corner. Without an outline an exact-fit line fits. An outline that is not painted counts like a painted one: with a:noFill and with no fill child, widths of 0.5 to 6pt move the first character and the line end by the same half width in modes 14 and 15 (134 inline and anchored boxes; insets 0 and 7.2pt, spAutoFit, wrap none, eaVert, lines that just fit). The width is the one of a:ln, else the one of the theme line that lnRef of the shape style names, also under a:noFill; an unpainted a:ln with neither moves nothing. A legacy VML v:textbox keeps the bare insets (sample-11: the text of a VML callout does not move with its outline, while that of a WPS callout in the same document does).',
});

/** Word for Mac issue #1668 controls (527 cases including horizontal twins):
 * both stacked WordArt values use continuous clockwise sideways Latin with
 * ordinary horizontal advances, upright East Asian/emoji clusters, and left-to-right
 * columns. Sizes 12–48 pt, face/style and character sweeps, wrapping, spacing,
 * anchors, transforms and split graphemes showed no direction-mode exception.
 * This is host compatibility, not ECMA-376 §20.1.10.83's stacked-letter rule.
 * Reuse the existing mixed-orientation vertical pipeline; native glyph metrics
 * and vertical glyph designs remain the text service's responsibility.
 */
export function wordTextBoxVerticalMode(
  value: string | null | undefined,
): 'vert' | 'vert270' | 'eaVert' | 'mongolianVert' | undefined {
  if (value === 'wordArtVert' || value === 'wordArtVertRtl') return 'mongolianVert';
  return value === 'vert' || value === 'vert270' || value === 'eaVert' || value === 'mongolianVert'
    ? value : undefined;
}
