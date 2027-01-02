import type {
  BodyLayoutInput,
  BodyLayoutSequenceEntryFor,
  BodyParagraphSourceInput,
} from './body-layout-input.js';
import { defineCompatibilityRule } from './compatibility.js';
import { paragraphBorderSegmentHalfExtentPt } from './paragraph-border-adjacency.js';
import type { DocxCompatProfile } from './compat-profile.js';
import type {
  LineLayout,
  ParagraphLayout,
  ParagraphPlacement,
  RetainedGlyphPaintOperation,
  WritingMode,
} from './types.js';

export const WORD_NOTE_SEPARATOR_GEOMETRY = defineCompatibilityRule({
  id: 'word-note-separator-geometry',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'note-separator-geometry',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §§17.11.1/17.11.23 give the continuation mark the main-story width and the ordinary mark a shorter, unspecified width; §17.11.3/.9 select the special notes listed in settings. Word draws the ordinary (short) rule min(144pt, note-area width) long from the area start (a column in per-column note bands, the page-wide area in compatibility mode 15), the rule is font size / 20 thick, and its centre lies an eighth of the separator mark font size below the middle of the separator line box. A story that settings do not list is not used, whatever its w:type and id: as for a missing separator, the default band uses one Normal-style mark-only line, single-spaced with no space after whatever the Normal spacing. Windows PDFs of 12 footnote documents (12pt Times New Roman, exact 12pt lines, 41 heights of the free band): unlisted -1/0 stories in modes 14 and 15, 0/1 stories, a story with an exact 20pt line, Normal with 6pt after, exact spacing in the Normal style, and no story at 13.75pt free do not fit and at 14pt fit; listed stories fit at 12, 18 (6pt after) and 20pt (exact 20pt). Four endnote documents show the same: 13.8pt unlisted, whatever the story, 12 and 20pt listed. A continued Word DOCX footnote uses the ordinary separator story when the continuation role is unlisted or its listed story consists of a bare continuation mark with an optional plain caption after it. The 468pt listed-story control used the ordinary 144pt rule and omitted the caption after the continuation mark. The corresponding endnote drew the full 468pt rule and kept the caption. Richer listed stories retain their own role. The rule starts at the separator paragraph\'s start edge (the right edge of a bidi separator paragraph, the left edge otherwise, whatever the section direction; a mode-15 page-wide area in a right-to-left two-column section still starts at its left edge). A selected story may hold text runs around the mark run: the short mark lays out inline as a 144pt object between them and the rule is drawn at its position, the continuation mark owns its own line (text before and after it takes the lines around it), and the mark run\'s own font size sets the line and rule (a 20pt mark run in a 10pt paragraph gives a 23pt line with a 1pt rule) while an East Asian hint on the mark changes nothing. Evidence: Windows Word 16.0.20625 PDF exports. 21 controls vary listed and unlisted stories, the mark size (6/10/20pt), the separator paragraph spacing and line rule, the Normal font (Times New Roman/Arial) and size (10/14pt), an empty story, a missing story and the note number format. 14 controls vary the text width (100, 144, 200 and 468pt), two 120pt columns in modes 14 and 15, and multi-page footnotes and endnotes at 468 and 200pt. 22 further controls place text before and after the mark, a continuation mark followed by text, a 20pt mark run, an East Asian hinted mark, bidi and non-bidi separator paragraphs in right-to-left and left-to-right sections, two right-to-left 120pt columns in modes 14 and 15 and a 200pt right-to-left continuation, for footnotes and endnotes; 20 more vary the Normal spacing after (0 and 12pt) under unlisted stories. A public specimen exports a 144pt rule at a 467.7pt column with a 9pt exact-12pt separator line (Windows and Mac). Measured rule centres lie 7.0pt (10pt mark, 11.5pt line), 14.0pt (20pt mark, 23pt line), 9.8pt (14pt mark, 16.1pt line) and 7.0pt (9pt mark, exact 12pt line) below the band top.',
});

/** Length of Word's ordinary (short) note separator rule. */
export function wordShortNoteSeparatorLengthPt(areaWidthPt: number): number {
  return Math.max(0, Math.min(144, areaWidthPt));
}

/** Horizontal extent of a note separator rule.
 *
 * Word (WORD_NOTE_SEPARATOR_GEOMETRY): the rule lies in the note area, every
 * column of the section for a page-wide area, and starts at the separator
 * paragraph's start edge (the right edge of a right-to-left paragraph,
 * whatever the section direction). The continuation mark spans the area and
 * the ordinary mark is min(144pt, area width); a story-less continuation
 * role is full. Another producer keeps the library policy: the rule starts
 * at the column's left edge, the ordinary mark is a third of the column and
 * a story-less continuation spans it. */
/** The note area a separator lays out in: the note container, or under Word
 * geometry the page-wide area across every column of the section. */
export function noteSeparatorArea(input: Readonly<{
  word: boolean;
  pageWide: boolean;
  container: Readonly<{ xPt: number; widthPt: number }>;
  columns: readonly Readonly<{ xPt: number; wPt: number }>[];
}>): Readonly<{ xPt: number; widthPt: number }> {
  if (!input.word || !input.pageWide || input.columns.length <= 1) {
    return { xPt: input.container.xPt, widthPt: input.container.widthPt };
  }
  const left = Math.min(...input.columns.map((column) => column.xPt));
  const right = Math.max(...input.columns.map((column) => column.xPt + column.wPt));
  return { xPt: left, widthPt: Math.max(0, right - left) };
}

export function noteSeparatorRuleSpan(input: Readonly<{
  word: boolean;
  kind: 'footnote' | 'endnote';
  mode: 'short' | 'full' | 'none' | 'default' | undefined;
  continuing: boolean;
  pageWide: boolean;
  rtl: boolean;
  container: Readonly<{ xPt: number; widthPt: number }>;
  columns: readonly Readonly<{ xPt: number; wPt: number }>[];
}>): Readonly<{ fromXPt: number; toXPt: number }> {
  const storyless = input.mode === undefined || input.mode === 'default';
  if (!input.word) {
    const full = input.mode === 'full' || (storyless && input.continuing);
    const length = full ? input.container.widthPt : input.container.widthPt / 3;
    return { fromXPt: input.container.xPt, toXPt: input.container.xPt + length };
  }
  const area = noteSeparatorArea(input);
  const left = area.xPt;
  const right = area.xPt + area.widthPt;
  const width = area.widthPt;
  const full = input.mode === 'full' || (storyless && input.continuing);
  const length = full ? width : wordShortNoteSeparatorLengthPt(width);
  return input.rtl
    ? { fromXPt: right - length, toXPt: right }
    : { fromXPt: left, toXPt: left + length };
}

/** Word note separator rule thickness: one twentieth of the mark font size. */
export function wordNoteSeparatorRuleWidthPt(markFontSizePt: number): number {
  return markFontSizePt / 20;
}

/** Distance of Word's separator rule centre below its line box middle. */
export function wordNoteSeparatorRuleDropPt(markFontSizePt: number): number {
  return markFontSizePt / 8;
}

export const WORD_PRE_BREAK_ANCHOR_PARAGRAPH = defineCompatibilityRule({
  id: 'word-pre-break-anchor-paragraph',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/pagination.test.ts#does not push an anchor-only pre-break paragraph to a new page just for its empty mark',
  },
  description: 'The established pagination regression contract keeps an anchor-only paragraph immediately before an authored page break in the pre-break flow region without charging its otherwise visible paragraph mark. Library policy, no Office measurement: keeps an anchor-only pre-break paragraph in the pre-break region (PR #898 corpus fix, nothing measured).',
});

export const WORD_PRE_BREAK_INLINE_DRAWING_GROUP = defineCompatibilityRule({
  id: 'word-pre-break-inline-drawing-group',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/pagination.test.ts#moves a preceding image with its pre-break callout when the pair only fits fresh',
  },
  description: 'The established pagination regression contract relocates a preceding inline DrawingML resource with an immediately following host-owned anchor paragraph before an authored page break when the pair fits only in a fresh flow region. Library policy, no Office measurement: keeps a preceding inline drawing with its pre-break callout (PR #898 corpus fix, nothing measured).',
});

export const WORD_CONTINUOUS_SECTION_MARK_SPACING = defineCompatibilityRule({
  id: 'word-continuous-section-mark-spacing',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/body-layout-input.test.ts#gives the collapsed role to the section mark alone',
  },
  description: 'ECMA-376 §17.6.22 defines the continuous section start and §17.3.1.33 paragraph spacing; neither gives the empty paragraph that carries the section properties any height. Word gives an inkless paragraph mark (no text, no object) that is immediately followed by a continuous section start no line at all: neither its line nor its space before is laid out, and across it the previous paragraph keeps its space after (and full bottom-border reservation) while the first paragraph of the new section adds its space before, less the space after of the mark, which it folds with. Evidence: Windows Word 16.0.20625 PDF exports of 21 synthetic controls (#2405) varying, one at a time, the mark space before (0, 22, 50pt), space after (0, 10pt), an exact 30pt line and a 24pt mark size, a one- to two-, one- to one- and two- to one-column change, compatibility modes 14 and 15, the previous paragraph space after (0, 20pt), an empty previous paragraph, a bottom-bordered previous paragraph and the follower space before (0, 12, 30pt): every inkless mark took no space, and the follower sat at previous after + follower before below the previous line. Six further controls put a list number, top and bottom borders, yellow shading, pageBreakBefore or keepNext on the spaced mark: Word paints none of them (no number, border or shading) and starts no page, and the follower sits exactly as for the plain mark, so the collapse needs only the inkless test. A mark that is all its section shows keeps its line and its space: in modes 14 and 15 the empty mark of a section of its own puts the next text one line (20pt) lower, also as the first paragraph of the document, before and after sections of one or two columns, before a table, at the top of a page its section opens, with a floating box, and behind a paragraph with hidden text or a hidden mark, which joins it; spaces of 15 and 10pt fold with their neighbours as those of any paragraph, and pageBreakBefore starts a page (23 cases per mode). Two real documents agree, one in mode 15 and one without a compatibility mode. Word paints the shading of such a mark, which is left out (section_end_mark_alone in the parser), and no number or border. Where the mark is itself hidden Word draws the next paragraph twice, on the line of the mark and below it; it is drawn once here, on the first. In mode 15 the mark below a table, floating or not and past a hidden paragraph, keeps its line and its space too, in mode 14 it does not (11 cases per mode); a real mode-15 document has its last page from it. A mark that keeps its line never starts a page: where the page has less room it takes what is left, its spaces included, and the next section starts at the top of the next page as after a mark that just fits (10 cases of a lone mark in modes 14 and 15 and 9 below a table in mode 15: a 20pt mark with 0, 10, 19, 20 and 30pt left, a 40pt one with 30pt left, one with 15pt before and one with 10pt after, two such marks, a table after the mark; and in mode 15 two marks below a table that ends the page, with and without a footnote there). A mark with text kept its line and spacing like an ordinary paragraph; a nextPage start moved the follower to the next page top either way. Not measured: frames, a mark at the bottom of a column other than the last, and document grids other than linePitch 360 without a grid type. 58 further cases per file, modes 14 and 15 (previous space after 0, 6, 10 and 12pt; none, one or two empty paragraphs between, the one with a space after of 0 or 8pt; mark space after 0, 6 and 14pt; follower space before 0, 6 and 12pt), settle the space after of the mark: the follower stands at the previous space after plus its own space before less the space after of the mark, never less than nothing, within 0.2pt. A paragraph with text that ends the section folds with the next section in the same way: public specimen docx-097-column-top-spacing (Windows and macOS PDF exports, a space after of 12, 72 and 96pt before a heading with 12pt before) puts the heading at the region top; a space after smaller than the space before is not measured there and takes the same §17.3.1.33 maximum. The fold also holds when the section starts a page: Windows Word controls in modes 14 and 15 (a last paragraph with text or empty, 0, 10 or 30pt after, 24pt before) keep 24, 14 and 0pt at the page top after a nextPage start, after a continuous start with another page height, and after a continuous start whose first paragraph has pageBreakBefore; a real document folds likewise after a page break and an empty mark. The oddPage, evenPage and nextColumn starts are not measured and do not fold. The section itself does not start higher: in a real two-column document a second column that opens with text without space before stays in place. Not measured, and left without this fold: doNotUseHTMLParagraphAutoSpacing, which adds paragraph spaces instead of folding them, and a table or a frame that opens the section. The paragraphs that open its later columns do not fold with the mark (word-automatic-column-top-spacing).',
});

export const WORD_SECTION_MARK_PAGE_BREAK = defineCompatibilityRule({
  id: 'word-section-mark-page-break',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-section-mark-page-break',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.1 and §17.3.1.23 start a page for what follows a page break and §17.18.77 starts another for a nextPage section; neither says whether a section-ending paragraph (§17.6.17) that holds nothing but its mark occupies a page between them. Word gives it none: where a page break is followed only by that mark, the section starts on the page the break would have opened. The break may end the paragraph before, stand alone in it, end the section-ending paragraph itself or be its pageBreakBefore. Evidence: Windows Word PDF exports of 120 synthetic cases (#2545), 20 shapes in compatibility modes 12, 14 and 15, each with and without splitPgBreakAndParaMark. No page for the mark: the four break positions, space before, a bottom border or a bookmark on the mark, and a next section that starts with a table, starts evenPage (no parity page is added either: the section takes the page the break would have opened when that page is even) or is continuous. The page stays when anything stands on it: text after the break, text or one space in the section-ending paragraph, an empty paragraph or a table before it; two breaks leave one empty page, not two; an empty last paragraph of the document keeps its page. With splitPgBreakAndParaMark (Part 4 §14.8.3.38) in modes 12 and 14 the mark of the break paragraph stands on the new page and keeps it, also where the break paragraph ends the section itself (as the specification says, so in every mode but 15); pageBreakBefore still opens none. Mode 15 gives the same pages with and without that setting; this library does not ignore it there, so in mode 15 the split mark keeps its page too (a known difference). Library scope: the mark takes no line and paints nothing, by the same inkless test as word-continuous-section-mark-spacing; oddPage starts follow evenPage, and an omitted compatibilityMode follows modes 12 and 14 (unmeasured). Bookmarks of the mark resolve to the place where the next section starts, and a mark that carries note shapes keeps its page for them (unmeasured). A list number, a picture bullet, a box border or shading on the mark changes nothing (18 cases, modes 14 and 15); the parser leaves them out of every section-ending paragraph that holds nothing but its mark, with or without a page break, and does not count its number (section_end_mark_alone). 52 further cases (modes 14 and 15) settle what follows the break in its own paragraph: a space, tab or no-break space is text on the new page, keeps the page and puts what follows one line lower; a line break, an empty run, a bookmark, a layout-cache hint or hidden text leaves nothing there. In the section-ending paragraph itself hidden text keeps the page. The library decides from the source, before anything is left out of the model: the mark is alone where nothing follows the page break but paragraph and run properties, bookmarks, proofing marks, permission ranges and layout-cache hints; everything else, known or not and shown or not, keeps the page (comment references, field codes, content controls, revisions and smart tags: unmeasured). So a line break or hidden text after the break keeps a page that Word does not give, and so does white space without xml:space="preserve", which Word drops here. The line that white space after the break takes above the next paragraph is not laid out. A nextColumn start keeps the page (unmeasured), as does mode 11 (unmeasured); the DOC and OpenDocument readers do not state the fact (in OpenDocument fo:break-before, ODF 1.3 §20.175, and a master-page change, §19.501, are two authored transitions). The line of a break paragraph that a full page does not hold still moves to the next page first, by word-page-break-line-occupancy, and the section starts after that page (the combination is unmeasured).',
});

export const WORD_CONTEXTUAL_SPACING_PER_SIDE = defineCompatibilityRule({
  id: 'word-contextual-spacing-per-side',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/contextual-spacing-body-paint.test.ts#paints the adjudicated six-case gap table',
  },
  description: 'For same-style adjacent paragraphs, contextualSpacing removes only the contribution owned by each toggling side; a current-only toggle preserves the previous paragraph spaceAfter contribution. Classification: normative, ECMA-376 §17.3.1.9 contextualSpacing; a six-case synthetic Word (macOS) control in issue #1015 / PR #1016 confirms it (application version not recorded).',
});

export const WORD_CONTEXTUAL_SPACING_CELL_EDGES = defineCompatibilityRule({
  id: 'word-contextual-spacing-cell-edges',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-end-contextual-spacing',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.9 ignores the spacing above or below a paragraph when the paragraph above or below has the same style; it does not say which paragraph is above or below at the edge of a table cell. Word takes the paragraphs in document order: the last paragraph of a cell and the first of the next cell of the row are neighbours, and so are a paragraph before a table and the first paragraph of its first cell, also where that cell starts with a nested table or continues a vertical merge. The end of a row stands between its last cell and what follows, and counts as a paragraph in the default paragraph style: a paragraph in that style with contextualSpacing loses its space after in the last cell of a row and its space before in the first cell of the next, and a paragraph in any other style keeps it, whatever the style of the paragraph on the other side. Each paragraph loses only its own space (word-contextual-spacing-per-side). Evidence: Windows Word PDF exports of 41 table rows and 6 tables between paragraphs in the compatibility modes 11, 12, 14 and 15, and of 5 row ends and 8 tables after a paragraph, 4 of them floating, in the modes 14 and 15; the results are the same in every mode. With Part 4 §14.8.3.2 allowSpaceOfSameStyleInTable Word ignores contextualSpacing in table cells before mode 15 (8 exports in the modes 11, 14, 15 and without one); the parsers clear it there. They vary the style and the contextualSpacing of the neighbour, one, two or empty paragraphs, a space from the style or an automatic one, vertical merges, nested tables and the vertical alignment of the cell. Library scope: LibreOffice line boxes keep the spaces. A source that states no default style (DOC) states no paragraph styles either and is not changed.',
});

export const WORD_EMPTY_KEEP_NEXT_BRIDGE = defineCompatibilityRule({
  id: 'word-empty-keep-next-bridge',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/body-paginator-production.test.ts#bridges an undecorated empty keepNext mark through the following paragraph',
  },
  description: 'Word print pagination treats an undecorated empty keep-with-next paragraph as a bridge: the following paragraph is admitted completely with the first indivisible content of its successor. Library policy, no Office measurement: keeps an undecorated empty keepNext mark from stranding (PR #1080, corpus acceptance gate only).',
});

/** Consumed by the keep set of body-paginator.ts (DocxCompatProfile.keepNextSplit). */
export const WORD_KEEP_NEXT_SPLIT = defineCompatibilityRule({
  id: 'word-keep-next-split',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-keep-next-split',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.15 asks that a paragraph with w:keepNext is at least partly on the page of the next paragraph, so a page may end within it. Word does that in 20 cases per mode (12, 14, 15) and 19 more in modes 14 and 15, of 1 to 32 lines on a page of 32: a kept paragraph that does not fit is cut where any paragraph is, by its own widow control, and the paragraphs kept before it stay above it. One that fits, with a next paragraph that does not, moves whole in modes 12 and 14; in mode 15 only its last line moves, or the last lines its widow control asks for (5 lines: 3 and 2). In a run of kept paragraphs mode 15 cuts the last one above the end of the page that can be cut, and everything after the cut moves (a kept line between it and the next paragraph, or a kept paragraph of 3 lines, which widow control does not cut). A next paragraph that moves on because a float it anchors crosses the page end counts as one that does not fit (mode 15, square and top-and-bottom floats of 60 and 200 pt, 18 cases), and the same cuts hold at automatic 1.15 and 2.0 spacing, on and off an 18 pt line grid. The same holds above an empty paragraph, a table, a paragraph kept whole and at the end of a column. The lines that come to the next column of the same page are judged there again as a paragraph of their own: mode 15 cuts them once more, or moves them on where they are too few to cut, even past an empty column to the next page, and modes 12 and 14 move them whole (two and three columns of 4 and 6 lines below other text, 4 to 10 kept lines, with and without floats of 60 pt: 166 of 168 cases in mode 15; 116 of 168 in mode 14, where most of the others have a top-and-bottom float, or balanced columns, on the page after the cut; mode 12 is taken as mode 14). With w:keepLines, or too few lines to cut, the run moves whole as before. Not applied: in mode 15 to a kept paragraph that starts its page and fills it, or before text that no page holds with it (Word cuts the former too), where nothing moved before either; above rows that start the next page rather than the next column (word-keep-next-row); in vertical text, not measured.',
});

/** Consumed by the keep set of body-paginator.ts (DocxCompatProfile.keepNextSplit). */
export const WORD_LONG_KEEP_NEXT_RUN = defineCompatibilityRule({
  id: 'word-long-keep-next-run',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'kept-run-longer-than-a-page',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.15 keeps a paragraph on the page of the next one and does not say what a run of such paragraphs does that no page holds. In Word it starts a new page where the rest of its page cannot hold it, as a run does that fits, and from there fills the pages as ordinary text: no later paragraph of the run moves on for the sake of what is left of it. Windows Word PDFs of 64 controls in compatibility modes 14 and 15: runs of 6 to 83 one-line paragraphs after 2, 5 or 10 lines of text on pages of 10 and 38 paragraphs, with and without a footnote above, in or after the run. Applied to paragraphs that a page cannot end within (one line, w:keepLines, or fewer lines than widow control cuts) before a paragraph; runs with a longer paragraph follow word-keep-next-split and those with a table word-keep-next-row. Not measured, and left alone: a next paragraph with w:keepLines, and vertical text.',
});

export const WORD_AUTOMATIC_KEEP_NEXT_START_SPACING = defineCompatibilityRule({
  id: 'word-automatic-keep-next-start-spacing',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'automatic-paragraph-top-spacing',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'When automatic overflow relocates a keep-with-next unit to a fresh physical page, suppress the leading paragraph space-before for that grouped relocation. Standalone authored hard page breaks use a separate rule. Evidence: the trr3 family C controls (keepNext off/on) recorded for word-automatic-paragraph-top-spacing; origin PR #1080.',
});

export const WORD_AUTOMATIC_PARAGRAPH_TOP_SPACING = defineCompatibilityRule({
  id: 'word-automatic-paragraph-top-spacing',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'automatic-paragraph-top-spacing',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'trr3 family C controls: before=0/15pt pairs put After at the same position after automatic page overflow for empty, visible-text and line-break-only paragraphs, in modes 14/15 with keepNext off/on. This supersedes the earlier Mac empty-mark inference. ECMA-376 §17.3.1.33 defines the authored spacing, not this page-top suppression. Windows Word 16.0.20625 controls add a paragraph of one inline picture, alone and with text beside it (before=0, 6 and 24pt, modes 11 and 15): the picture and the paragraph after it are at the same height in all of them, so the spacing is dropped there too. Paragraphs with other objects (shapes, charts, text boxes, anchored drawings, equations) remain outside the controls and keep their ordinary-overflow spacing. Keep-next groups, table/float overflow, same-page columns and continuations have separate ownership. The auto=1.15/grid pitch discrepancies in these controls are not settled by the spacing pairs.',
});

export const WORD_AUTOMATIC_COLUMN_TOP_SPACING = defineCompatibilityRule({
  id: 'word-automatic-column-top-spacing',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-019-mixed-columns',
    application: 'Microsoft Word for Microsoft 365',
    version: 'not recorded (PDF exports of 2026-11-19)',
    platform: 'Windows and macOS',
  },
  description: 'The automatic overflow suppression of word-automatic-paragraph-top-spacing and word-automatic-keep-next-start-spacing also applies when overflow moves the paragraph to the next column of the same page. Public specimen docx-019-mixed-columns: in a two-column continuous section with exact 12pt lines, the paragraph "C0 measures ..." (w:spacing w:before="240") overflows into column 2 of page 2 and its first line sits on the first line of column 1 (Windows and macOS PDF exports, both 56.6pt from the page top), so column 2 holds 52 lines. ECMA-376 §17.3.1.33 defines the authored spacing, not this suppression. The suppression needs a column that overflowed at the end of its region. A continuous section balanced on its page keeps the space before at a balance cut: in docx-004-section-columns (same exports) the paragraph "At 9 point, ..." (w:before="240") opens column 2 of the balanced section 12pt below the first line of column 1. The column top must also be the top of the page body: a region that a continuous section opens below earlier content on the same page keeps the space before at the column tops overflow opens. Word for Microsoft 365 PDF exports of two non-redistributable two-column documents (compatibility modes 14 and 15) show this for an empty paragraph (w:before="240") and for a keepNext heading (w:before="200"), each moved by overflow to the top of column 2 of a region opened mid-page; both stay one space before below the region top, level with the paragraph that opens column 1. Public specimen docx-097-column-top-spacing builds both cases and a text paragraph without keepNext; its Windows and macOS PDF exports (2026-12-01) keep the space before for all three at the top of column 2 of a region opened mid-page (the first line of the plain paragraph sits at 188.6pt on page 3, level with the second line of column 1) and drop it for the same plain paragraph when the region opens at the page body top (page 4, 56.6pt). What stays there is the space before less the space after of the paragraph that ends the column above, never less than nothing, as if the two still folded: Windows Word controls of 15 pages each in modes 14 and 15 (text and empty openers with a space before of 0 and 12pt, a space after of 0, 6, 10 and 14pt at the end of column 1, a section mark space after of 0, 6 and 14pt) place every column 2 there within 0.1pt, whatever the mark carries, and also where the column bottom cuts the space after. At a balance cut this fold is not measured and not applied. Only overflow opens such a column start: an authored column break (word-column-break-mark-next-column) and a nextColumn section start keep their own rules. docx-019 shows only a text paragraph without keepNext at a column top that is the page body top; keep-with-next sets and empty marks follow the page rules there without a column measurement of their own, and paragraphs with other objects than inline pictures keep their spacing as on a page. Column balancing solves the retained extents, so a paragraph that the unbalanced pass moved to an overflow column top is solved without its space before.',
});

export const WORD_PAGE_BREAK_LINE_OCCUPANCY = defineCompatibilityRule({
  id: 'word-page-break-line-occupancy',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2505-page-break-line-occupancy',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.1 lets w:br type="page" restart the text after it on the next page and does not say where the break itself sits when its line does not fit. Windows Word PDF controls (#2505 rounds 8-12; a 200x140pt page with a 100pt body band, Noto Sans 8pt on exact 10pt lines; compatibility modes 12, 14 and 15 and no compatibilityMode alike) give a paragraph holding only a page break the line it shares with its own paragraph mark, placed like any line: where the page already has content and the line does not fit the space left, the paragraph moves to the next page and breaks there, so that page stays empty; with room for the line it breaks where it is; the text after the break opens the next page at the band top (the mark takes no line after the break). The line is the one the mark makes: its height comes from the run properties of the mark, from direct formatting or a style (a 20pt mark needs 27pt; a Courier New mark fits 10pt where Noto Sans needs 10.9pt), not from the run that holds the break, under the paragraph lineRule (exact: the value; atLeast: the value or the natural line if taller; auto: the natural single line of the mark font, the multiple adding nothing: an auto 2.0 line fits 12pt), snapped to a document grid of type lines or linesAndChars (18pt pitch: it does not fit 12pt). Space before and after, a bottom border and a number label need no room. With only literal preserved U+0020 spaces before the terminal break (#2545 Windows Word PDF controls, mode 15), the same mark line also charges space before. With 18pt left, 12pt before or a 24pt mark moves the line, while a 24pt space run or auto 430 does not. Narrow and wide lines agree, a nextPage section advances once and a cover adds no second break. Space before folds with the previous paragraph as ordinary paragraph spacing does (contextual spacing, margin folding, automatic spacing, and the absolute fallback that line-unit spacing takes for ordinary paragraphs); a numbered break paragraph with automatic before spacing is charged none, because the unnumbered line cannot see the same-list neighbour that suppresses it (unmeasured). Nothing else around it changes this: the paragraph or table row before it, the block after it (text, an empty paragraph, a table, a keepNext or a hidden paragraph), bookmarks, fields, hyperlinks, content controls around either (only text and empty paragraphs right after it are admitted here), Word identifiers (rsid, w14:paraId), ligature settings, numbering, shading, keepNext or widowControl on the break paragraph. In two columns the line that does not fit moves to the next column and breaks there. A paragraph with pageBreakBefore starts its page, holds the line there and then breaks, so the text after it is a page later. Where the mark ends a section with a page-advancing start, the section start stands for the break: the line moves on as before a break and the section starts on the page after the one that holds it. The line does not exist where the mark is not shown with the break: a hidden mark (vanish, or specVanish, which always hides it; direct or from a style) or a deleted mark joins the paragraph to the next one, and the break before that text needs no room; with splitPgBreakAndParaMark before mode 15 the mark opens the next page as a line of its own; mode 15 ignores that setting for such a paragraph. Rule (parser/page_breaks.rs page_break_line and lone_break_split_mark; body-paginator.ts placeBreakLine): the parser gives such a page break (or the section start standing for it) the line as an empty paragraph of the mark with spacing (except before for preserved spaces), borders, shading and numbering dropped and an auto multiple made single, keeping the pageBreakBefore of the paragraph, which layout applies together with the line; lastRenderedPageBreak (the layout cache of Word) does not stop a paragraph from holding only a break. The parser only adds these facts: its elements stay the earlier ones (the split mark of compatibility mode 15 included, flagged for layout), so wherever layout declines the line the pages are the earlier ones. Layout measures the line with the line breaker at the flow position and, on a page with content where it does not fit, advances one page before the break applies. A page without content holds the line whatever its height. A page that a hidden table overflow reaches has no content until a block lands on it (#2505 r6 B4-br: a break paragraph right after the table breaks there); on the last page of a hidden overflow charged more than one continuation page the line is not checked, because that count extrapolates word-over-page-cell-break-occupancy beyond its measured one page and Word charges one such page in mode 15 and none without compatibilityMode (#2505 r6/r7 controls). Kept as before (no line, and pageBreakBefore folds into the break), unmeasured: a break line whose mark is measured with a family no visible content or theme names (break lines take no part in font demand, so the line is measured only with faces the earlier path loads too; parser-model breakLineFamilies, production-body-layout breakLineFamiliesDemanded), a break paragraph in a frame, a break inside a field result, a break paragraph holding anything outside the measured source (break_line_source.rs, decided from the raw reader events before any Markup Compatibility processing, content-control flattening: WordprocessingML paragraph, mark and section properties without frames, tracked changes or specVanish, and runs with their properties, optional preceding w:t xml:space="preserve" spaces and lastRenderedPageBreak hints, with exactly one authored page break and no other break, for a direct child of w:body; any other paragraph or run child, an element of another namespace, a comment or a wrapper keeps the earlier path, so a revision marker or range, a bookmark, comment range or proofing mark, a container, a content control, an Ignorable element and AlternateContent all do; only break type and xml:space attributes are checked), vertical sections, a break whose next laid-out entry (body-paginator.ts effectiveBreakLineSuccessor) is not the measured successor, which the same raw scan decides for the block right after a break paragraph, a direct child of w:body: a paragraph of measured text (an empty one included; text runs only, so no break of any kind, no section properties, no field in or around it, tab, symbol, note reference, ruby, container, revision or unknown element) that carries no note shapes, without a frame, pageBreakBefore, section-mark collapse or a hidden mark (vanish or specVanish, direct or from a style) (so a table, a hidden paragraph the layout consumes, a successor that ends a section, any object, field or other run, a frame, a floating table, another break or the document end keeps the earlier path: a table, a hidden paragraph and a section-ending successor were each measured by a single #2505 control, too few to admit the shape); a section start standing for the break other than nextPage, or into a section that is not one horizontal column, or whose first laid-out entry is not such a successor; a break at the start of a region a continuous section opened below earlier content (decided before any transition, pageBreakBefore included), a break right after a block that ended its page (a float kept at a region start, a row placed whole past the band), a document with any multi-column section or any column break, for the whole document (what occupies a column entered at a column break is unmeasured, and a continuous section can change the column set on the same page) (Word moves the line from a full column to the next, but what occupies a column entered at a column break is unmeasured, and a continuous section can change the column set on the same page), a page or column that holds a note reserve, a footnote reference or a pending note continuation, and any document with endnotes (decided before any transition), a break paragraph or successor whose numbering marker is a picture bullet, a break paragraph or successor that resolves to right-to-left (w:bidi, direct or from a style; no control measured one, and its mark may take the complex-script size), a page that holds any float wrap exclusion, of any wrap type and anywhere on the page (its wrap could move or shorten the line; unmeasured; decided before pageBreakBefore applies, and the page that pageBreakBefore opens holds the line unmeasured), and readers that give no line (other source formats). Where the line applies the break is standalone for the top spacing of the page it opens, including after preserved spaces and beside a Word layout-cache hint, which never changes the spacing of the successor (word-inline-break-continuation). In compatibility mode 15 the split mark is not laid out where the line applies and is laid out as before elsewhere; a split mark that is more than its mark (carried note shapes, a bookmark or comment range, which resolve where the mark is laid out, or numbering, borders or shading it paints by itself) keeps the earlier path. Not done here: Word paints the shading of a break line it moved on the page that holds it; this library paints no break line.',
});

export const WORD_STANDALONE_HARD_PAGE_BREAK_TOP_SPACING = defineCompatibilityRule({
  id: 'word-standalone-hard-page-break-top-spacing',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'standalone-hard-page-break-top-spacing',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'Windows trr3 family C before=0/15pt pairs (empty, visible text, line-break-only; modes 14/15; keepNext off/on) confirm suppression after a standalone hard page break. pageBreakBefore retains before-spacing in mode 14, less the space after of the paragraph before it (Windows Word controls with 0, 10 and 30pt after and 24pt before keep 24, 14 and 0pt), and suppresses it in mode 15; the latter is selected only for that explicit mode, and not for the first paragraph of a continuous section, which keeps what it has in mode 14. Without pageBreakBefore, the first paragraph of a document or a new section retains before-spacing (less the fold of word-continuous-section-mark-spacing). Standalone suppression applies only to parser-proven authored breaks, excluding synthetic Cover Pages breaks and parity section breaks; word-inline-break-continuation covers a break that ends a paragraph with text. Word caret Y is not paragraph top: the paired After positions establish the spacing effect; these controls do not establish exact twip rounding or automatic grid pitch.',
});

export const WORD_TRAILING_SPACE_AFTER_FIT_ADMISSION = defineCompatibilityRule({
  id: 'word-trailing-space-after-fit-admission',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/paragraph-pagination.test.ts#admits final visible content when only authored spaceAfter crosses the region edge',
  },
  description: 'Admit the final visible paragraph content at a flow-region edge when only its authored trailing space crosses the edge, while retaining that space for placement and paint. Library policy, no Office measurement: trailing space-after admission assumption from PR #1080; nothing measured.',
});

export const WORD_SPACE_AFTER_ABOVE_FOOTNOTES = defineCompatibilityRule({
  id: 'word-space-after-above-footnotes',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'gap-docx-notes',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'ECMA-376 §17.3.1.33 does not say whether the space after the last paragraph of a page must fit on it. At a page end without footnotes Word lets it cross the edge (word-trailing-space-after-fit-admission). Above footnotes it must fit, or the paragraph moves on, with what is kept with it: in compatibility mode 15 on any page that has a footnote, in earlier modes only where the lines that end the paragraph together (its last line, two lines under widow control, all under keepLines) refer to one. If those lines are the whole paragraph, that note must also be the only one of the page. Windows Word PDFs of 270 one-paragraph page ends (6 and 12pt after, -1 to 13pt free, the note referred to above, by the paragraph, or none) and 112 ends of a keepNext paragraph and a last paragraph of one or two lines, modes 14 and 15, and of 54 ends of paragraphs of one to five lines with the reference on each line, widow control on and off, a second note above or in the paragraph, modes 11, 12, 14 and 15, agree with this at every point. Derived for earlier modes: keepLines, and a note above a longer paragraph without widow control. Space that contextualSpacing suppresses does not count; that of the paragraph after it does. Not measured, and as without the rule: more than one column, vertical sections, the last paragraph of a section, and paragraphs kept with a later one.',
});

export const WORD_INLINE_BREAK_CONTINUATION = defineCompatibilityRule({
  id: 'word-inline-break-continuation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-break-continuation-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.1 br type="page" and type="column" restart the text on the next page or column and leave the paragraph one paragraph; it does not say how the paragraph properties apply to the two parts. In Windows Word 16.0.20625 controls (Arial 11, before 24 and after 12, top margin 72pt; compatibility modes 15, 14 and 12, and mode 15 with doNotUseHTMLParagraphAutoSpacing) the text after a break that follows text is a continuation: its first line stands at the top of the page or column (text at 72.3pt, not 96.3) with no space before, repeats no list number, and starts at the left indent, not the first-line or hanging position (firstLine 36: 72pt; hanging 36: 108pt). A bordered paragraph has its top border only on the first part and its bottom border only on the last; the side borders and the shading of the first part end with its last line and those of the second start at the top. This holds after two breaks in one paragraph, across two consecutive breaks, for exact, automatic and multiple line spacing, and with keepLines. A paragraph that ends with a page break is followed the same way: the next paragraph starts at the top without its space before (after 12 or 0, before 24 or 36). A lastRenderedPageBreak cache hint beside the break changes nothing: with the hint before the break, after it, in the same or its own run, after text or spaces, the next paragraph (before 30 or 70) stands at 72.3pt as without the hint (18 cases; modes 15, 14 and omitted). A paragraph that starts with the break is not a continuation. Not covered: the shaded or bordered line Word leaves on the page of a break without text before it.',
});

export const WORD_COLUMN_BREAK_MARK_NEXT_COLUMN = defineCompatibilityRule({
  id: 'word-column-break-mark-next-column',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'leading-column-break-matrix',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.1 br type="column" restarts the text in the next column but does not say where the paragraph mark after a terminal break goes (Part 4 §14.8.3.38 splitPgBreakAndParaMark covers only page breaks). Windows Word 16.0.20527 controls (a two-column continuous section, Times New Roman 11pt; compatibility modes 14 and 15, splitPgBreakAndParaMark absent and present) put a paragraph mark that follows a column break on its own empty line at the top of the next column: a paragraph holding only a column break pushes the next column\'s text down by one 12pt mark line (13.8pt), and a text paragraph ending with a column break by one 11pt mark line (12.65pt). Mode 15 and splitPgBreakAndParaMark (in mode 14 and 15) leave this unchanged: the setting governs page-break marks only. A paragraph that starts with a column break starts the next column\'s text where it would start without the break line (12pt and 20pt break runs, space before or after, an exact 30pt line, a bookmark before the break); the line it leaves behind counts only toward a continuous section\'s column depth (WORD_LEADING_COLUMN_BREAK_SECTION_DEPTH). The parser therefore keeps the mark of a terminal column break as an empty paragraph after the column break, with the same ownership rules as the §14.8.3.38 page-break mark; the pageBreakBefore (§17.3.1.23) of a paragraph that starts with a column break stays that paragraph property, applied before the break and satisfied by an empty page start. DOC sources share this normalizer.',
});

export const WORD_LEADING_COLUMN_BREAK_SECTION_DEPTH = defineCompatibilityRule({
  id: 'word-leading-column-break-section-depth',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'leading-column-break-section-depth',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.1 places the next character after a column break and §17.18.77 describes continuous section balancing. Windows Word mode-15 off-grid controls show that when a plain text paragraph opens with a same-page column break, an inkless line counts toward the outgoing column depth at a continuous section boundary. Changing the break run from 10 to 20pt moves that boundary by about 11.5pt even with the opposite sizes on the terminal paragraph mark. Exact 12pt spacing contributes 12pt. The next column starts at its original position. Layout uses the resolved break run for a fitted line in horizontal mode-15 body columns. Library scope: the controls were three-column continuous sections with doNotUseHTMLParagraphAutoSpacing set; the rule assumes the setting does not affect the break line and applies it to every mode-15 body. Paragraphs with space before or after, numbering, borders, shading, keepNext/keepLines, a frame, a hidden mark or field context, line-grid sections, table cells and other stories were not measured and keep the existing route (no line in the outgoing column).',
});

export const WORD_GRID_LINE_CONTENT_FIT_ADMISSION = defineCompatibilityRule({
  id: 'word-grid-line-content-fit-admission',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'grid-line-page-edge-admission',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'Windows Word 16.0 build 20430 admits a centered text box inside a 20pt line-grid cell when the natural box ends inside the body, even when the cell overhangs the bottom margin. A later-positioned caption whose natural box crosses the body bottom moves to the next page. These inside/outside observations support content-box admission, not baseline-only admission or a fixed overhang tolerance. ECMA-376 §§17.6.5 and 17.3.1.32 define grid participation, not this page-edge rule. trr3 family D further observes the same page boundary for 11pt MS Mincho empty marks and single-character paragraphs on a 16.4pt grid (modes 14/15, lines/linesAndChars, zero/one preceding empty mark): 15pt moves and 15.5pt stays. Empty marks carry the equivalent metric-only allowance through word-trailing-empty-mark-baseline-admission. The natural box is centred in the line\'s whole grid allocation, automatic multiples included, so the line needs (advance + natural line) / 2 above the bottom: Windows Word 16.0.20625 page-fit controls (42 page starts each, about 1pt apart; pitches 12, 15.6, 18, 20 and 24pt; automatic 1.0, 1.15, 1.5 and 2.0; Calibri 11 and 20pt, Times New Roman 12pt, MS Mincho 10.5pt; modes 14 and 15; one-line paragraphs and one long paragraph; lines and linesAndChars) end every page at that line, while the natural line, the whole cell and the whole advance each miss pages. The same holds in a two-column section, for trailing empty marks, and at a body bottom that a tall footer raised. An authored atLeast minimum remains charged (one control, 25pt on an 18pt grid, let half of the 18pt cell\'s own leading hang; other minima are unmeasured), and so do multiples of positioned lines. Paint on the line does not change it: controls of the same kind (Calibri 11pt at 1.5 on a 24pt grid, 20 page starts each) with paragraph shading, a single underline, a box border around the run of paragraphs, or a tab end all 80 pages at that line too (the whole cell misses 25 of them). So do highlight, strike and dot leaders at 1.15 and 1.5, and decimal and bullet labels with a tab or a space after them at 1.0, 1.15 and 1.5 (18pt grid, 20 page starts each); a label taller than the text counts in the natural line (WORD_NUMBERING_MARKER_FIRST_LINE_UNION). Run shading, bar tabs and between borders are taken as those are, not measured. The allowance is a positive whitelist: a paragraph\'s own bottom border, run borders, emphasis marks, ruby, fields, equations, charts and unknown retained content retain the full cell (ruby measured only as following another rule). Inline pictures, inline shapes and anchor characters follow the rule too: Windows Word controls on an 18pt lines grid, modes 14 and 15 alike: pictures of 20, 40 and 56pt, alone, after letters, before letters with a taller mark and with an anchor, and an inline shape of 40pt need half the sum of their cells and their own height (28, 47 and 64pt for the pictures alone; page starts 1 to 2pt apart); a paragraph of one or two anchors needs what an empty one needs (16.4 and 18pt grids), and text with an anchor what text needs. A square drawing beside the line keeps the full cell before mode 15 only (compat.gridEdgeBesideFloatKeepsRelief). Known to differ: a picture paragraph with its own bottom border has the allowance in Word (two cases), and a line below a topAndBottom drawing of its own paragraph moves with up to 20pt left, whatever its leading. The issue #2099 restriction removes grid-leading relief only for whole source paragraphs with no placements on any acquired line (break-only/empty-line-only, bookmarks allowed), retaining full-box admission. Placements include text, tabs, anchor hosts, resources and drawings. Mixed paragraphs are unmeasured and keep v0.89 behaviour, including blank candidate prefixes and blank-only continuations after earlier placements; the trr3 family C counterexamples and evidence limits are recorded beside the predicate. Off-grid and exact lines retain full-box admission. This observation applies only at the physical body bottom, or the one a tall footer raised, with no note on the page; note bands and shortened column regions retain the whole grid cell, and so does a line that a wrap exclusion overlaps. In a tbRl section the pages end at the left margin, and the rule is the same there: Windows Word 16.0.20625 controls (left margin or gutter growing over 20 page starts each; 18 and 24pt pitches; 1.0, 1.15, 1.5 and 2.0; Calibri, Times New Roman and MS Mincho; modes 14 and 15; one-line and long paragraphs, two columns, lines and linesAndChars, a tall footer) end all 560 pages at that line, where the whole cell misses 117, and pages with a footnote keep the whole cell (80 of 80). In compatibility mode 15 a wrap exclusion beside the line leaves the allowance too: Windows Word 16.0.20625 line1 L1b and line2 L2a controls (20pt grid, 16.5pt left, a square float beside a trailing empty Noto Sans 9pt or Times New Roman 11pt mark or a one-word text line, float inside the body or ending 0.5pt inside it, paragraph-, margin- or page-relative) keep the line on the page, while the same mode-14 controls move it; a mode-14 float that starts exactly at the body bottom still lies beside the line\'s cell and moves it (line2 028 and 030: a square or topAndBottom float whose top is the 776.7pt body bottom moves the following 760.2pt grid line to the next page, while the wrapNone control 032 keeps it). In mode 15 a snapped automatic single grid line also meets floats with its centred content box rather than its whole cell: a square or topAndBottom float that reaches only the line\'s trailing grid leading neither narrows nor pushes it (Windows Word line2 and line3 controls: the float\'s own anchor line and the following line, 9pt Noto Sans on a 20pt grid, float tops 1-3pt above a cell bottom leave the line, 4pt above push it); leading above the content box is unmeasured and still counts. A wrap exclusion elsewhere on the page leaves the allowance: Windows Word 16.0.20527 controls (mode 14, 20pt lines grid, 16.5pt left for a trailing empty mark) keep the mark on the page with a square-wrapped float higher on the page (one or two empty marks) and with a wrapNone float, and move it to the next page when the square float lies beside the mark (16.5 and 17.5pt left) or when only 16.0pt is left. Evidence: issue #1674 / PR #1796 controls; issue #2099.',
});

// Positive paint whitelist for the bounded plain-caption observation. Unknown
// retained properties fail closed: adding a property must not silently widen
// this compatibility rule. Geometry, source ownership, glyph paint, tabs and
// paint that takes no height (shading, highlight, underline, strike, side and
// between borders, bar tabs) are safe, and so are the drawings of anchors, which
// take none, and inline ones, whose height is in the line's own box. Run borders
// (§17.3.2.4), emphasis marks, ruby, fields and other objects may take height
// and are outside the evidence.
const GRID_PLAIN_PARAGRAPH_KEYS = new Set([
  'kind', 'id', 'source', 'flowDomainId', 'ordinaryFlow', 'sectionFlowOwnership',
  'flowBounds', 'inkBounds', 'clipBounds', 'advancePt', 'diagnostics',
  'paragraphId', 'styleId', 'bookmarkStarts', 'spacing', 'contextualSpacing', 'additiveParagraphGap',
  'lines', 'resources', 'events', 'exclusions', 'cellContainmentBounds', 'anchorCollisions',
  'anchorFrames', 'drawings', 'textBoxes',
  'continuation', 'shading',
  // A tbLrV line strip paints as a tbRl strip (word-section-tblrv-line-strip);
  // its reflection does not move ink across the strip's block edges.
  'lineFrame',
]);
const GRID_PLAIN_LINE_KEYS = new Set([
  'range', 'bounds', 'baselinePt', 'advancePt', 'gridAfterLeadingPt', 'pageEdgeOverhangPt',
  'pageEdgeOverhangNoteFreeBottomOnly', 'placements', 'barTabRules', 'wrapBounds', 'wrapFragments', 'justificationExpansionPt',
]);
const GRID_PLAIN_TEXT_KEYS = new Set([
  'kind', 'text', 'optionalHyphenGlyph', 'semanticSlotSpans', 'sourceRunIndex',
  'range', 'origin', 'bounds', 'highlightBounds', 'advancePt', 'clusters',
  'trailingSpaceCompressionPt', 'color', 'fontRoute', 'fontSizePt',
  'fontWeight', 'fontStyle', 'direction', 'writingMode', 'characterSpacingPt',
  'characterScale', 'fitText', 'kerning', 'ownedTrailingSlackPt', 'hyperlink',
  // The colours of runs that share the piece: glyph paint, as `color`.
  'paintSpans', 'highlight', 'highlightFragments', 'background', 'decorations',
  // Position data for readers of the piece's geometry, not paint.
  'kashidaInsertions',
]);
// Acquisition may still carry basePaintOps beside the final glyph operations.
// Both contain glyph paint only; a future effect must opt in explicitly.
const GRID_PLAIN_GLYPH_KEYS = new Set([
  'text', 'range', 'offset', 'letterSpacingPt', 'scaleX', 'scaleY', 'direction',
  'kerning', 'writingMode', 'glyphOrientation', 'glyphBaseline', 'verticalFeature', 'glyphOffsetPt',
  'sourceMapping', 'inkBounds', 'blockAxisInkBounds', 'naturalAdvancePt', 'joinedPieces',
]);
const GRID_PLAIN_TYPOGRAPHY_KEYS = new Set([
  'caps', 'smallCaps', 'strike', 'doubleStrike', 'underline', 'verticalAlign', 'positionPt', 'emphasis',
]);

function wordGridLineHasPlainPaint(paragraph: ParagraphLayout, line: LineLayout): boolean {
  // Windows Word 16.0.20430, trr3 family C (144 controls): modes 14/15,
  // automatic overflow/hard break/pageBreakBefore, empty/text/break-only,
  // before 0/15pt, exact36/auto1.15, keepNext off/on. Both heading endpoints
  // land on page 2 throughout. In the automatic, before=0, auto1.15,
  // keepNext-off break-only counterexamples, no keepLines/widowControl applies:
  // full first-line fit moves the paragraph; glyph-content relief would split
  // it. Only a whole source paragraph with no placements on any acquired line
  // loses relief (break-only/empty-line-only, bookmarks allowed). Placements
  // include tabs, anchor hosts, resources and drawings as well as text; this
  // is not a glyph test. Mixed paragraphs are unmeasured and keep v0.89 relief,
  // including blank prefixes and blank-only continuations after earlier
  // placements.
  // The caller carries the whole-paragraph fact across slicing/reacquisition.
  // This restricts relief, not paragraph splitting: blank lines can still
  // split when their full advances fit. Metric-only empty paragraph marks
  // have their separate allowance. These endpoint probes do
  // not establish automatic grid pitch, caret-to-line geometry or other faces.
  return Object.entries(paragraph).every(([key, value]) => value === undefined
    || GRID_PLAIN_PARAGRAPH_KEYS.has(key)
    // A bottom border lies below the whole cell, where the paragraph ends.
    || (key === 'borders' && paragraph.borders.every(border => border.edge !== 'bottom')))
    && Object.entries(line).every(([key, value]) => value === undefined
      || GRID_PLAIN_LINE_KEYS.has(key))
    && line.placements.every(placement => placement.kind === 'tab' || placement.kind === 'anchor-host'
      || placement.kind === 'drawing' || (placement.kind === 'resource' && placement.resourceKind === 'image')
      || placement.kind === 'text'
      && Object.entries(placement).every(([key, value]) => value === undefined
        || GRID_PLAIN_TEXT_KEYS.has(key)
        || ((key === 'paintOps' || key === 'basePaintOps') && Array.isArray(value)
          && value.every(operation => Object.keys(operation).every(name => GRID_PLAIN_GLYPH_KEYS.has(name))))
        || (key === 'role' && (value === 'content' || value === 'numbering-marker'))
        || (key === 'sourceRuns' && placement.sourceRuns?.every(owner =>
          owner.role === undefined && owner.dependency === undefined))
        || (key === 'unsupportedGeometry' && placement.unsupportedGeometry?.length === 0)
        || (key === 'typography' && placement.typography
          && Object.keys(placement.typography).every(name => GRID_PLAIN_TYPOGRAPHY_KEYS.has(name))
          && placement.typography.verticalAlign.status === 'missing'
          && placement.typography.positionPt.status === 'missing'
          && placement.typography.emphasis.status === 'missing')));
}

/** WORD_GRID_LINE_CONTENT_FIT_ADMISSION: a wrap exclusion cancels the grid
 * leading relief only where it overlaps the line's band (from the line top to
 * `bandBottomPt`) inside the paragraph's flow column; one elsewhere on the
 * page leaves it. */
export function wordGridLeadingWrapExclusionOverlaps(
  paragraph: Pick<ParagraphLayout, 'exclusions' | 'flowBounds'>,
  lineTopPt: number,
  bandBottomPt: number,
): boolean {
  void WORD_GRID_LINE_CONTENT_FIT_ADMISSION;
  return paragraph.exclusions.some(({ bounds }) => {
    return bounds.yPt < bandBottomPt
      && bounds.yPt + bounds.heightPt > lineTopPt
      && bounds.xPt < paragraph.flowBounds.xPt + paragraph.flowBounds.widthPt
      && bounds.xPt + bounds.widthPt > paragraph.flowBounds.xPt;
  });
}

/** Omit only eligible blank terminal grid leading, preserving paragraph trailing extents
 * and all retained placement/paint geometry. Applies to complete and continuing
 * fragments; earlier lines still consume their full grid cells. The caller
 * supplies a body bottom only when the active region reaches it without a
 * committed note band or column-balancing reservation. */
export function wordGridLineAdmissionExtentPt(
  paragraph: ParagraphLayout,
  wholeParagraphHasPlacements: boolean,
  logicalLineBoxExtentPt: number,
  unreservedBodyBottomPt: number | undefined,
  additionalReservePt = 0,
  besideFloatKeepsRelief = false,
): number {
  void WORD_GRID_LINE_CONTENT_FIT_ADMISSION;
  const lastLine = paragraph.lines.at(-1);
  const leadingPt = lastLine?.gridAfterLeadingPt ?? 0;
  if (leadingPt === 0) return logicalLineBoxExtentPt;
  if (!wholeParagraphHasPlacements) return logicalLineBoxExtentPt;
  // The page-margin observation provides no allowance against a retained
  // reservation (§17.11.21 note bands; §20.4 anchored wrap exclusions).
  // This is a scope restriction, not a new Office compatibility inference.
  if (unreservedBodyBottomPt === undefined || additionalReservePt > 0) {
    return logicalLineBoxExtentPt;
  }
  // Extend the band through any overhanging part of the cell, where a float
  // starting at the bottom margin can still lie beside the line.
  if (lastLine && !besideFloatKeepsRelief && wordGridLeadingWrapExclusionOverlaps(
    paragraph, lastLine.bounds.yPt,
    Math.max(unreservedBodyBottomPt, lastLine.bounds.yPt + lastLine.bounds.heightPt),
  )) return logicalLineBoxExtentPt;
  if (!lastLine || !wordGridLineHasPlainPaint(paragraph, lastLine)) {
    return logicalLineBoxExtentPt;
  }
  return Math.max(0, logicalLineBoxExtentPt - leadingPt);
}

export const WORD_VERTICAL_RL_FINAL_LINE_BASELINE_ADMISSION = defineCompatibilityRule({
  id: 'word-vertical-rl-final-line-baseline-admission',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-rl-final-line-baseline-admission',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'In a vertical-rl section, Word admits the final visible text column when its transformed baseline and retained visible ink remain inside the block-end edge even if the complete logical line box crosses that edge. The complete retained advance remains authoritative after admission. Windows Word 16.0.20625 does not admit such columns of upright vertical text (vert2 position controls: final 10.5pt Meiryo and 14pt MS Mincho exact-24pt columns whose line boxes crossed the edge by 1.7 and 2.2pt while their axes and glyph ink stayed inside moved to the next page), and the library follows Windows: lines of vertical runs, whose boxes are centred (WORD_VERTICAL_LINE_CENTRED_BOX), keep the whole line box as their extent.',
});

export const WORD_DROP_CAP_ANCHOR = defineCompatibilityRule({
  id: 'word-drop-cap-anchor',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'margin-caps',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.20 places a drop cap of w:dropCap="margin" outside the text margin and one of w:dropCap="drop" inside it; §17.3.1.11 does not say what w:hAnchor does to either. Word goes by the anchor alone. w:hAnchor="page", which Word writes for a cap in the margin, ends the frame w:hSpace before the left text margin of the page, also for w:dropCap="drop" and for a paragraph in the second column. w:hAnchor="text" or "margin" starts the frame at the text of its column, also for w:dropCap="margin". The text stands to the right of a cap in the text, never to its left, and is not kept out of the page margin by a cap there. Evidence: with a left margin of 70.8pt a cap 32.6pt wide starts at 38.2, 31.0 and 16.6pt for a w:hSpace of 0, 7.2 and 21.6pt, and at 70.8pt, or 340.8pt in the second column, for the other anchors; a frame of w:w 60pt starts at 10.8pt. A cap wider than the margin starts at the page edge, and the text after it. With either value of w:dropCap in the modes 14 and 15, caps of the anchors text and margin start at 70.8 and 340.8pt in two columns and at 70.8, 238.8 and 406.8pt in three, and text with a left indent of -36pt starts at 34.8pt beside a cap in the page margin and at 103.6pt, right of the cap, beside one in the text. Not reproduced: before mode 15 Word sets two caps of different columns that meet in the page margin below each other, and it does not print a cap that a negative indent takes out of its frame. Indents of the text and right-to-left paragraphs or sections change nothing. Modes 11, 12, 14 and 15 and no mode are alike.',
});

export const WORD_DROP_CAP_MOVES_WITH_PARAGRAPH = defineCompatibilityRule({
  id: 'word-drop-cap-moves-with-paragraph',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cap-page-end',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.11 anchors a drop cap to the paragraph after it and does not say what happens where that paragraph starts on the next page. In every mode a cap whose lines do not all fit starts the next column or page, and its paragraph with it. In mode 15 a cap also leaves a place where all of it fits when no line of its paragraph stays there. In mode 14 Word leaves the cap behind alone, and so does this library. Evidence: Windows Word PDFs in the modes 14 and 15 of a page with room for 0 to 8 lines before a cap of 2, 3 or 5 lines, in the text and in the page margin, and a paragraph of 8 lines, plain, with w:keepLines, with w:keepNext or without widow control, 216 cases in one column and 54 in two; 12 cases of a cap without w:keepNext are alike. A kept paragraph with room for 3 to 7 lines beside a cap of three starts the next page together with the cap in mode 15 and without it in mode 14. Not measured: other earlier modes and no mode, which follow mode 14; a paragraph that widow control moves whole, which follows the kept one; consecutive caps with different frames, which move together; and a paragraph that finds no place beside its cap at the top of a column either, for example above a long footnote, whose cap stays there. A producer whose format makes the cap the first letters of its paragraph (ProducerDocumentSettings.__plainTableRowPagination) never parts the two: LibreOffice 26.8.2.2 moves both to the next page for a kept paragraph of 8 lines with room for 2 to 7 beside a cap of three, and for one of 4 lines that must not be cut with room for 3.',
});

export const WORD_LOWERED_DROP_CAP_BOX = defineCompatibilityRule({
  id: 'word-lowered-drop-cap-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'lowered-drop-cap-box',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The glyph of a drop cap is lowered by the w:position of its run. ECMA-376 does not say whether that grows its line or moves the paragraph beside it. Word does neither: the first line of that paragraph stands where it would stand without the drop cap, and w:lines gives the height of the cap. Evidence: a Windows control with caps of 2, 3 and 4 lines in the text and in the margin, lowered by 0, 3, 7 and 12pt and raised by 5pt, with an exact and an automatic line, below a paragraph with and without space after and at the page top, without a grid and on lines and linesAndChars grids, in modes 14 and 15; and the Word PDFs of docx-046 for Windows and Mac.',
});

/** Whether a framed paragraph's baseline shift contributes to its line box.
 * Only a drop cap suppresses that contribution ({@link WORD_LOWERED_DROP_CAP_BOX});
 * an ordinary `w:framePr` remains governed by §17.3.2.24 metrics. */
export function wordFramePositionExtendsLineBox(dropCap: string): boolean {
  return dropCap === 'none';
}

export const LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT = defineCompatibilityRule({
  id: 'libreoffice-proportional-line-page-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'odt-proportional-line-page-fit',
    application: 'LibreOffice',
    version: '26.8.2.2',
    platform: 'macOS (headless PDF export)',
  },
  description: 'A producer laying lines out as LibreOffice does (DocumentSettings.__libreOfficeLineBoxes; DOCX never sets it) keeps a line with proportional spacing on a page when its natural line (LIBREOFFICE_FONT_LINE_BOX, before the multiple) fits above the bottom of the text area; the multiple\'s extra space below it may extend past the margin, and the next line starts the next page. Evidence: odt-proportional-line-page-fit controls, A4 with 2 cm margins (text area bottom 785.20 pt), a filler paragraph whose spacing after was bisected to 0.02 pt, then a probe paragraph of 1, 2 or 3 lines (manual line breaks, no widow or orphan control) at 100, 120, 150, 200 and 300%: in 12 pt Liberation Serif (natural line 13.79 pt) the last line kept on the first page starts at most 13.78 pt above the bottom for every multiple (771.41 pt), the first of two lines at 120/150/200/300% leaves 30.34/34.49/41.38/55.19 pt (its full advance plus one natural line), and the middle line of three lines follows the same rule (743.82 and 730.01 pt at 200 and 300%); in 12 pt Hiragino Sans the single line keeps 18.00 pt (its natural line with the 0.5 em gap) at 100 to 300%. An empty paragraph needs its natural line too, also at 100% (an empty 12 pt Liberation Serif paragraph stays with 13.78 pt left at 100 and 200%), so Word\'s below-baseline empty-mark allowance does not apply. The line that moves starts the next page at its top. A footnote area is a bottom of the same kind: with 10 pt Liberation Serif footnotes (separator 0.1 cm before and after, 0.018 cm line) the 200% threshold moved by exactly the area height (17.58 pt for one note line, 40.66 pt for three, against 17.67 and 40.65 pt), whether the reference sits in an earlier paragraph or on the kept line itself, so the kept line\'s natural line ends above the area and its extra space hangs into it (a one-line note: line top 753.66 pt, natural end 767.45 pt, area top 767.53 pt); the body\'s flow charge therefore ends at the area, as it ends at the margin. Only proportional multiples above 100% on unsnapped lines are covered; other trailing extents keep their own admission rules.',
});

export const WORD_UNSTYLED_PARAGRAPH_WIDOW_CONTROL = defineCompatibilityRule({
  id: 'word-unstyled-paragraph-widow-control',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'unstyled-paragraph-widow-control',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.44 prevents a single line of a paragraph on its own page when w:widowControl is never specified in the style hierarchy. Word does so only for a paragraph that has a paragraph style. A paragraph without one (no w:pStyle, in a file with neither a default paragraph style nor a style named Normal) leaves single lines on a page, whatever w:docDefaults says, a w:widowControl of 1 in w:pPrDefault included; only its own w:widowControl turns widow control on. Evidence: 64 Windows Word PDF controls (27 forms of the styles part, each without a compatibility mode and in mode 15, eight also in mode 14, two also without a settings part), each with 16 paragraphs of three to six lines on pages of ten lines, in every section seven page ends that leave a single line without widow control and none with it (three in two columns). Single lines stay with no styles part, an empty one, w:latentStyles, a default character style, w:docDefaults empty or with w:rPrDefault, and w:pPrDefault empty, with spacing or with w:widowControl 1, 0 or no value; also for a paragraph without w:pStyle when the file has other paragraph styles. They move with a default paragraph style of any name, with or without w:pPr, with a style named Normal that is not marked as default, and in paragraphs whose w:pStyle names a style, based on another or not, in a file without a default one. The two-column and tbRl sections, and paragraphs beside w:keepNext, follow the same rule. w:widowControl of the style or of the paragraph is followed as written. A w:pStyle that names no style in the file counts as absent; that case is not measured. Implementation: StyleMap::resolve_para_cond in the parser..',
});

export const WORD_AUTO_MULTIPLE_LINE_PAGE_FIT = defineCompatibilityRule({
  id: 'word-auto-multiple-line-page-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-auto-line-page-fit',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.33 defines an automatic line spacing (lineRule auto) as a multiple of the single line but not which part of the line must fit above the bottom of the text area. Word keeps the last line of a page when its single line (the line top plus the single line height) ends at or above the body bottom; the extra space of a multiple above 1, which lies below the text, may hang past the bottom margin, and the next line starts the next page. Evidence: Windows Word controls, Letter, 1 in margins, 42 sections whose bottom margin grows by 1 pt, the first page of each counted, Calibri 11 pt (single line 13.43 pt): at 1.15, 1.5, 2.0 and 3.0 the last line kept is the one whose top plus single line ends at or above the body bottom (1.5: line top 696.4 pt, single end 709.8 pt, kept with the body bottom at 710 pt and moved at 709 pt; 3.0: line top 676.3 pt, kept at 690 pt, moved at 689 pt); a compressed multiple (0.8) needs its whole advance, as before; compatibility mode 14 equals mode 15; a multi-line paragraph, with widow control off and on, has the same thresholds for the page\'s last line; 12 pt space after on every paragraph needs no room at the page bottom; East Asian faces whose single line includes leading split above and below (MS Mincho 10.5 pt, single 13.65 pt; Yu Gothic 10.5 pt, 17.57 pt) at 1.5 need that whole single line. A footer taller than the bottom margin raises the body bottom, and the same rule holds there: Windows Word 16.0.20625 controls whose footer distance grows by 1 pt over 42 sections (reservation 0 to 36 pt), Calibri 11 pt at 1.5, 2.0 and 3.0, at 2.0 also in compatibility mode 14 and for one long paragraph, keep on all 210 first pages exactly the lines whose top plus single line ends at or above the raised bottom (the whole line would miss 98 of them). So does a column of a two-column section at the physical bottom (2.0, 42 of 42 pages; the whole line would miss 24). A tbRl section, whose pages end at the left margin, follows the rule too: controls of 20 page starts each (Calibri and MS Mincho, 1.0, 1.15, 1.5 and 2.0, modes 14 and 15) match on 231 of 240, the rest one start beside the threshold; the whole line matches 174. Covered: lines of ordinary main-body paragraphs (not framed, not in a table cell, text box or note) in horizontal and tbRl sections that define no document grid (a paragraph that does not snap to its section\'s grid is not covered either), at the body bottom, physical or raised by the footer, of the page where the line lands (a fresh page whose bottom is not yet known is judged by the whole line), under automatic multiples above 1, without ruby, inline pictures or uniformly raised or lowered text. Kept on the earlier path (the whole line must fit): a page with a footnote area (including the notes the line itself brings), where Word needs the whole line too (42 of 42 sections at 2.0 above a one-line note and its separator); and, unmeasured, a column that a balanced section ends above the body bottom, table cells, other vertical writing, frames, empty paragraphs (at an unreserved bottom WORD_TRAILING_EMPTY_MARK_BASELINE_ADMISSION), ruby lines, and lines snapped to a document grid (WORD_GRID_LINE_CONTENT_FIT_ADMISSION).',
});

/** The page-edge overhang of a fragment's last line (or empty paragraph's
 * mark line) that this page bottom admits:
 * LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT always, WORD_AUTO_MULTIPLE_LINE_PAGE_FIT
 * only at a body bottom without a footnote area. */
export function pageEdgeOverhangOf(
  line: Pick<LineLayout, 'pageEdgeOverhangPt' | 'pageEdgeOverhangNoteFreeBottomOnly'> | undefined,
  pageBottomIsNoteFree: boolean,
): number {
  if (line?.pageEdgeOverhangNoteFreeBottomOnly && !pageBottomIsNoteFree) return 0;
  return line?.pageEdgeOverhangPt ?? 0;
}

function terminalPageEdgeOverhangPt(fragment: ParagraphLayout, pageBottomIsNoteFree: boolean): number {
  const lastLine = fragment.lines.at(-1);
  // An empty paragraph's mark line has the same allowance.
  return pageEdgeOverhangOf(lastLine ?? fragment.paragraphMark, pageBottomIsNoteFree);
}

/** {@link LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT} and
 * {@link WORD_AUTO_MULTIPLE_LINE_PAGE_FIT}: the fit extent of a
 * fragment whose retained extent ends with its last line, without that
 * line's page-edge overhang. Retained content after the line (a bottom
 * border or padding) keeps the extent. `pageBottomIsNoteFree`: the region
 * ends at the body bottom (physical or raised by the footer) with
 * no footnote area, the fragment's own notes
 * included. */
export function libreOfficeProportionalLineAdmissionExtentPt(
  fragment: ParagraphLayout,
  logicalLineBoxExtentPt: number,
  pageBottomIsNoteFree: boolean,
): number {
  const lastLine = fragment.lines.at(-1);
  const mark = lastLine ? undefined : fragment.paragraphMark;
  const overhangPt = terminalPageEdgeOverhangPt(fragment, pageBottomIsNoteFree);
  if (!(overhangPt > 0)) return logicalLineBoxExtentPt;
  const lineEndPt = lastLine
    ? lastLine.bounds.yPt + lastLine.advancePt - fragment.flowBounds.yPt
    : mark!.bounds.yPt + mark!.bounds.heightPt - fragment.flowBounds.yPt;
  if (logicalLineBoxExtentPt > lineEndPt + 1e-6) return logicalLineBoxExtentPt;
  return Math.max(0, Math.min(logicalLineBoxExtentPt, lineEndPt - overhangPt));
}

/** {@link LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT}: the flow charge of an
 * admitted fragment whose last line's extra space may hang below the region
 * bottom. A page-local reserve this fragment adds (a footnote area) starts
 * that bottom just as the margin does: the natural line fits above it and the
 * extra space hangs into it, so the charge ends at the reserve and the body
 * never claims the note area. The admission extent stays charged even when a
 * fragment is forced into a region it overflows. A
 * WORD_AUTO_MULTIPLE_LINE_PAGE_FIT overhang is never admitted beside such a
 * reserve, so its charge is unchanged. */
export function libreOfficeProportionalLineAdmittedExtentPt(
  fragment: ParagraphLayout,
  admittedBlockExtentPt: number,
  availableBlockExtentPt: number,
  reservePt: number,
  admissionExtentPt: number,
): number {
  if (!(reservePt > 0)) return admittedBlockExtentPt;
  const overhangPt = terminalPageEdgeOverhangPt(fragment, false);
  if (!(overhangPt > 0)) return admittedBlockExtentPt;
  return Math.min(admittedBlockExtentPt, Math.max(admissionExtentPt, availableBlockExtentPt - reservePt));
}

/** The part of a fragment's retained space after that remains inside a flow
 * charge shorter than its advance. The space after follows the last line, so
 * the region bottom (margin or footnote area) cuts it first: a line that hangs
 * over the bottom keeps its bounds, and the spacing collapse or contextual
 * spacing of the next paragraph cannot rewind the cursor into the last line. */
export function regionRetainedSpaceAfterPt(fragment: ParagraphLayout, chargePt: number): number {
  const afterPt = fragment.spacing.afterPt;
  return Math.max(0, Math.min(afterPt, afterPt - (fragment.advancePt - chargePt)));
}

/** Compatibility projection governed by {@link WORD_TRAILING_SPACE_AFTER_FIT_ADMISSION}. */
export function wordFinalParagraphAdmissionExtentPt(input: Readonly<{
  advancePt: number;
  retainedSpaceAfterPt: number;
  authoredSpaceAfterPt: number;
}>): number {
  return Math.max(
    0,
    input.advancePt - Math.min(input.authoredSpaceAfterPt, input.retainedSpaceAfterPt),
  );
}

function glyphBlockEndPt(operation: RetainedGlyphPaintOperation): number {
  return operation.origin.yPt + (operation.inkBounds?.descentPt ?? 0);
}

function placementVisibleBlockEndPt(placement: ParagraphPlacement): number | null {
  if (placement.kind === 'resource' || placement.kind === 'drawing') {
    return placement.bounds.yPt + placement.bounds.heightPt;
  }
  if (placement.kind === 'anchor-host') return null;
  if (placement.kind === 'tab') {
    const glyphs = placement.leaderGlyphs ?? [];
    return glyphs.length > 0 ? Math.max(...glyphs.map(glyphBlockEndPt)) : null;
  }
  const paintOps = placement.paintOps ?? [];
  const visibleEnds = paintOps.length > 0
    ? paintOps.map((operation) => placement.origin.yPt + operation.offset.yPt
      + (operation.blockAxisInkBounds?.endPt
        ?? operation.inkBounds?.descentPt
        ?? 0))
    : [placement.origin.yPt];
  for (const decoration of placement.decorations) {
    const strokeExtentPt = decoration.widthPt / 2;
    visibleEnds.push(
      decoration.from.yPt + strokeExtentPt,
      decoration.to.yPt + strokeExtentPt,
    );
    for (const point of decoration.path ?? []) visibleEnds.push(point.yPt + strokeExtentPt);
  }
  for (const fragment of placement.highlightFragments ?? []) {
    visibleEnds.push(fragment.rect.yPt + fragment.rect.heightPt);
  }
  for (const border of placement.runBorderFragments ?? []) {
    const strokeExtentPt = border.widthPt / 2;
    visibleEnds.push(border.from.yPt + strokeExtentPt, border.to.yPt + strokeExtentPt);
  }
  for (const glyph of placement.emphasis?.glyphs ?? []) {
    visibleEnds.push(glyphBlockEndPt(glyph));
  }
  for (const glyph of placement.ruby?.paintOps ?? []) {
    visibleEnds.push(glyphBlockEndPt(glyph));
  }
  for (const path of placement.emphasis?.paths ?? []) {
    const strokeExtentPt = path.stroke === null ? 0 : path.strokeWidthPt / 2;
    for (const point of path.points) visibleEnds.push(point.yPt + strokeExtentPt);
  }
  return Math.max(...visibleEnds);
}

/** Compatibility projection governed by
 * {@link WORD_VERTICAL_RL_FINAL_LINE_BASELINE_ADMISSION}.
 *
 * The vertical-rl page transform is `physicalX = pageWidth - logicalY`.
 * Therefore the retained final line's largest visible logical y-coordinate is
 * its transformed physical trailing edge. The transform is isometric, so its
 * origin-relative logical extent can be compared directly with the block
 * extent without a scale-dependent tolerance. */
export function wordVerticalRlFinalLineAdmissionExtentPt(input: Readonly<{
  paragraph: ParagraphLayout;
  writingMode: WritingMode;
  logicalLineBoxExtentPt: number;
  availableBlockExtentPt: number;
}>): number {
  if (input.writingMode !== 'vertical-rl') return input.logicalLineBoxExtentPt;
  // This rule is a narrow reduced-extent admission when the retained line box
  // itself does not fit. Ordinary line boxes that fit keep their established
  // admission extent; glyph ink may overhang a text column into its margin.
  if (input.logicalLineBoxExtentPt <= input.availableBlockExtentPt) {
    return input.logicalLineBoxExtentPt;
  }
  const finalLine = input.paragraph.lines.at(-1);
  if (!finalLine) return input.logicalLineBoxExtentPt;
  // A line of vertical runs keeps its whole centred box
  // (WORD_VERTICAL_RL_FINAL_LINE_BASELINE_ADMISSION scope).
  if (finalLine.placements.some((placement) =>
    placement.kind === 'text' && placement.writingMode === 'vertical-rl')) {
    return input.logicalLineBoxExtentPt;
  }
  const hasUnprovedTransformedInk = finalLine.placements.some((placement) =>
    placement.kind === 'text'
    && (placement.paintOps ?? []).some((operation) =>
      operation.glyphOrientation !== undefined
      && operation.blockAxisInkBounds === undefined));
  if (hasUnprovedTransformedInk) return input.logicalLineBoxExtentPt;
  const visibleEnds = finalLine.placements.flatMap((placement) => {
    const endPt = placementVisibleBlockEndPt(placement);
    return endPt === null ? [] : [endPt];
  });
  if (visibleEnds.length === 0) return input.logicalLineBoxExtentPt;
  if (input.paragraph.shading) return input.logicalLineBoxExtentPt;
  for (const border of input.paragraph.borders) {
    const flowEdge = border.edge === 'top' || border.edge === 'between' || border.edge === 'bottom';
    const strokeExtentPt = flowEdge ? paragraphBorderSegmentHalfExtentPt(border) : border.widthPt / 2;
    visibleEnds.push(border.from.yPt + strokeExtentPt, border.to.yPt + strokeExtentPt);
  }
  if (input.paragraph.paragraphMark && !input.paragraph.paragraphMark.hidden) {
    const mark = input.paragraph.paragraphMark.bounds;
    visibleEnds.push(mark.yPt + mark.heightPt);
  }
  const visibleExtentPt = Math.max(0,
    Math.max(...visibleEnds) - input.paragraph.flowBounds.yPt);
  return visibleExtentPt;
}

/** Compatibility projection governed by {@link WORD_EMPTY_KEEP_NEXT_BRIDGE}. */
export function wordEmptyKeepNextBridgesSuccessor(input: Readonly<{
  keepNext: boolean;
  inkless: boolean;
  undecoratedMark: boolean;
}>): boolean {
  return input.keepNext && input.inkless && input.undecoratedMark;
}

type SectionStartSequence = readonly BodyLayoutSequenceEntryFor<Readonly<{ startType: string }>>[];

/** {@link WORD_SECTION_MARK_PAGE_BREAK}: whether the section start at `index`
 * takes the page on which the mark before it would stand alone. A mark that
 * carries note shapes is laid out for them. */
function takesPageOfLoneMark(sequence: SectionStartSequence, index: number): boolean {
  const start = sequence[index];
  if (start?.kind !== 'begin-section' || start.endingMarkAlone !== true
    || start.section.startType === 'continuous' || start.section.startType === 'nextColumn') return false;
  const mark = sequence[index - 1];
  return mark?.kind !== 'body-block'
    || (mark.block.kind === 'paragraph' && mark.block.inkless === true && mark.block.carriedAnchorRuns !== true);
}

/** {@link WORD_SECTION_MARK_PAGE_BREAK}: whether the section start after the
 * page break at `index` stands for it: directly, or past the lone mark. A
 * mark with pageBreakBefore is alone on the page that property opens. */
export function wordSectionStartReplacesPageBreak(sequence: SectionStartSequence, index: number): boolean {
  const entry = sequence[index];
  if (entry?.kind !== 'authored-break' || entry.break !== 'page') return false;
  const next = sequence[index + 1];
  return next?.kind === 'body-block'
    ? next.block.kind === 'paragraph' && !next.block.pageBreakBefore && takesPageOfLoneMark(sequence, index + 2)
    : takesPageOfLoneMark(sequence, index + 1);
}

/** Compatibility projection governed by {@link WORD_CONTINUOUS_SECTION_MARK_SPACING}
 * and, for the mark of a page a break would open, {@link WORD_SECTION_MARK_PAGE_BREAK}. */
export function wordSectionMarkRole(
  sequence: SectionStartSequence,
  index: number,
  markCollapses: boolean,
  keepsLineBelowTable = false,
): BodyParagraphSourceInput['sectionMarkRole'] {
  const entry = sequence[index];
  if (entry?.kind !== 'body-block' || entry.block.kind !== 'paragraph') return undefined;
  const next = sequence[index + 1];
  // A mark that is all its section shows keeps its line, and in mode 15 one
  // below a table does.
  let before = index - 1;
  while (sequence[before]?.kind === 'consume-source') before -= 1;
  const previous = sequence[before];
  const suppressBefore = entry.block.inkless === true
    && previous !== undefined && previous.kind !== 'begin-section'
    && !(keepsLineBelowTable && previous.kind === 'body-block' && previous.block.kind === 'table')
    && next?.kind === 'begin-section'
    && next.section.startType === 'continuous';
  if (suppressBefore) return 'collapse-mark';
  return markCollapses && takesPageOfLoneMark(sequence, index + 1) ? 'collapse-mark' : undefined;
}

export const WORD_SECTION_MARK_OUTSIDE_BALANCE = defineCompatibilityRule({
  id: 'word-section-mark-outside-balance',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'balance-mark',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF export',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.18.77 balances the columns above a continuous section start and does not say whether the paragraph mark that carries the section properties counts. In compatibility mode 15 the empty mark below a table keeps its line there (WORD_CONTINUOUS_SECTION_MARK_SPACING), but Word divides the rows as if it had none, and the line then lengthens the last column alone. Windows Word PDF, tables of 4 to 10 rows of 14pt over two and three columns: with marks of 10 and of 24pt, 6 rows divide 3+3 and 8 rows 4+4, also with a rule of 6pt under the last row, where counting the line gives 4+2 and 5+3; a mark with text, or a paragraph with text before it, counts. 45 of the 54 divisions above an empty mark follow; the others have a rule of 6pt and one row more in the first column than the lowest height needs, or one less. Below a last row kept with the next paragraph (w:keepNext) the line counts, since the row goes with it (keep-rows-balance controls). LibreOffice has a paragraph there, which counts.',
});

/** {@link WORD_SECTION_MARK_OUTSIDE_BALANCE}: whether the entry at `index`,
 * which follows a balanced table row, is the empty mark of a section. */
export function wordSectionMarkOutsideBalance(sequence: SectionStartSequence, index: number): boolean {
  void WORD_SECTION_MARK_OUTSIDE_BALANCE;
  const entry = sequence[index];
  return entry?.kind === 'body-block' && entry.block.kind === 'paragraph' && entry.block.inkless === true
    && sequence[index + 1]?.kind === 'begin-section';
}

/** {@link WORD_CONTINUOUS_SECTION_MARK_SPACING}: how much of the space before
 * of the paragraph that opens a continuous or nextPage section lies within the
 * space after of the paragraph at `index` that ends the section before it. */
export function wordSectionMarkSpaceAfterFoldPt(sequence: SectionStartSequence, index: number): number {
  const mark = sequence[index];
  const start = sequence[index + 1];
  const opening = sequence[index + 2];
  return mark?.kind === 'body-block' && mark.block.kind === 'paragraph'
    && start?.kind === 'begin-section'
    && (start.section.startType === 'continuous' || start.section.startType === 'nextPage')
    && opening?.kind === 'body-block' && opening.block.kind === 'paragraph' && !opening.block.framed
    ? Math.max(0, Math.min(mark.block.joinsNext?.spaceAfterPt ?? mark.block.spaceAfterPt, opening.block.spaceBeforePt)) : 0;
}

export const WORD_HIDDEN_PARAGRAPH_UNJOINABLE_PAGE_BREAK = defineCompatibilityRule({
  id: 'word-hidden-paragraph-unjoinable-page-break',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/pagination.test.ts#keeps the page break of a hidden paragraph followed by a framed paragraph',
  },
  description: 'ECMA-376 does not define how a vanished paragraph mark (§17.3.1.29, §17.3.2.41) interacts with paragraph properties. A run of consecutive hidden, unframed, inkless paragraphs joins the next paragraph and takes its properties, so a pageBreakBefore (§17.3.1.23) in the run is lost; when the run is followed directly by a table or by a non-drop-cap framed paragraph (§17.3.1.11) it cannot join, and the pageBreakBefore of the only break-carrying paragraph in the run applies. Evidence: PR #2195 Word 16 for Mac page counts on synthetic probes (hidden paragraphs with and without text; the break on the first or a later hidden paragraph; page-, margin- and text-anchored frames and a table keep the break; an ordinary following paragraph, directly or after another hidden paragraph, drops it). Untested and left on the previous behaviour (break dropped): runs ending at a section break, an explicit break, the end of the body or a hidden framed paragraph, hidden framed paragraphs themselves (they stay members of their frame group, §17.3.1.11), drop-cap successors, and runs in which more than one paragraph carries pageBreakBefore.',
});

export const WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT = defineCompatibilityRule({
  id: 'word-hidden-anchor-paragraph-joins-next',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-073-hidden-anchor-paragraph',
    application: 'Microsoft Word for Microsoft 365',
    version: '16.0',
    platform: 'Windows 11 and macOS 26',
  },
  description: 'A vanished paragraph mark (§17.3.2.41) joins its paragraph to the next one; ECMA-376 does not say where floating drawings (§20.4.2.3) anchored in the joined paragraph go. Public corpus specimen docx-073-hidden-anchor-paragraph (a paragraph whose mark is vanished and whose only content is a wrapNone rectangle positioned 0 from the paragraph, Word for Microsoft 365 PDF exports on Windows and macOS): before an ordinary paragraph the hidden paragraph takes no line, the following text keeps its position and the rectangle stands beside its first line; when that paragraph (keepLines, two lines) moves to the next page by an automatic break, the rectangle moves with it; inside a splittable table row the hidden paragraphs take no line and the rectangle before the page-final cell line stays beside it on that page. Before a paragraph that starts with a column break, or that has pageBreakBefore (§17.3.1.23), the rectangle stays before the break. So a hidden paragraph whose only content is floating drawings, followed by a paragraph it can join, owns no line, spacing or page of its own and is kept with that paragraph; where it cannot join (a table, a framed paragraph, an explicit break, pageBreakBefore, the end of the story or cell) it keeps its own layout. Hidden empty paragraphs between them join too. Not measured: wrapping drawings (library choice: they join as well and keep their own wrap), numbered, framed, bordered or shaded hidden paragraphs (they keep their layout), hidden paragraphs that also hold text, and paragraph spacing around the joined pair (the joining paragraph takes none; the previous and next paragraphs keep their own spacing rather than folding with each other).',
});

export const WORD_SECTION_MARK_DRAWINGS_JOIN_NEXT = defineCompatibilityRule({
  id: 'word-section-mark-drawings-join-next',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'section-mark-anchor',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.6.17 puts the section properties into the last paragraph of the section and does not say whether that paragraph takes a line when it holds only floating drawings (§20.4.2.3). Before a continuous section start Word gives it none before compatibility mode 15, as it does an empty one (word-continuous-section-mark-spacing): the first paragraph of the next section takes its place, its space before is not laid out, its space after folds into the space before of that paragraph, and the drawings stand at that paragraph. In mode 15 it keeps its line, unless its mark is hidden. Windows Word, modes 14 and 15. A first control, 15 cases each: a wrapNone text box at the mark, 60pt above it and placed on the page, wrapSquare, wrapTopAndBottom (the next section starts below the box), a VML box, two boxes, spacing of 20pt before and 10pt after, a change to two columns. In both modes the paragraph keeps its line with one space in it and after a page break, and so does a paragraph before the mark that holds the box. A second one, 21 cases each: spacing pairs of 0, 10 and 20pt around the mark; two and three marks in a row, of which only the one that ends a section with other content loses its line; and marks where the page is full or has one line left. There a wrapNone drawing stays on the old page, at the mark, past the text area if need be, while the next section goes on (before a paragraph, a table or two columns, and for keepLines and keepNext); a hidden mark, and a drawing with square wrap, go to the next page with the text. An omitted mode follows mode 14, as one real Japanese document without compatSettings shows. Accepted differences: where the page is full, Word gives the mark with a square-wrap drawing its line on the next page, and in mode 15 leaves a mark with a wrapNone drawing on the old page, where it moves on here. Library choice: the other wraps go with the text as square does. Not measured: numbered, framed, bordered and shaded marks, which keep their line.',
});

export const WORD_STYLEREF_RESULT = defineCompatibilityRule({
  id: 'word-styleref-result',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-184-page-and-style-references',
    application: 'Microsoft Word for Microsoft 365',
    version: '16.0',
    platform: 'Windows 11',
  },
  description: 'What a STYLEREF field (ECMA-376 §17.16.5.59) in a header or footer shows where the specification is silent. Measured in Word for Microsoft 365 PDF exports of synthetic probes. Search: a style that occurs only after the page shows its first paragraph of the document; paragraphs in table cells count, those in text boxes and footnotes do not; an empty paragraph counts and shows nothing; a paragraph that goes on from the page before counts. Name: compared without regard to case; w:name and each of w:aliases count, the style id does not; 1 to 9, quoted or not, always name the built-in headings; an unquoted name ends at the first space. Text: at most 255 characters, with tabs, without note references, hidden text, deletions and w:sym characters (measured with one of the Symbol font), in the format of the field; consecutive runs of one character style are one text. Number: \\r is the full context as \\w; the full context puts the number of each level that the level text leaves out before it; trailing periods are dropped, at the end and before punctuation; \\t removes the words of the level text; \\s removes the punctuation around the rest as well; a paragraph without a number shows 0. \\p shows the text. Where Word prints an error the stored result stays. Library choices: a built-in style under its name in another language is found by the style id that such a program makes from the name; a line break is shown as a space (Word breaks the line); a period between two numbers stays (not measured); a bullet keeps the stored result.',
});

/** The longest text that {@link WORD_STYLEREF_RESULT} shows. */
export const WORD_STYLEREF_TEXT_UNITS = 255;

/** One flow item for {@link wordHiddenParagraphRetainedBreaks}: a hidden
 * (swallowed) paragraph, or any other item, which may block the join. */
export type WordHiddenParagraphRunFact =
  | Readonly<{ hidden: true; framed: boolean; pageBreakBefore: boolean }>
  | Readonly<{ hidden: false; blocksJoin: boolean }>;

/** Rule core of {@link WORD_HIDDEN_PARAGRAPH_UNJOINABLE_PAGE_BREAK} over any
 * flow representation, in one linear pass: indices of the hidden paragraphs
 * whose pageBreakBefore applies as an authored break. A run is a sequence of
 * consecutive unframed hidden paragraphs; `blocksJoin` marks a table or a
 * non-drop-cap framed paragraph. */
export function wordHiddenParagraphRetainedBreaks<T>(
  items: readonly T[],
  fact: (item: T) => WordHiddenParagraphRunFact,
): ReadonlySet<number> {
  const retained = new Set<number>();
  const facts = items.map(fact);
  const runMember = (index: number): boolean => {
    const entry = facts[index];
    return entry?.hidden === true && !entry.framed;
  };
  for (let start = 0; start < facts.length;) {
    if (!runMember(start)) {
      start += 1;
      continue;
    }
    let end = start;
    while (runMember(end)) end += 1;
    const next = facts[end];
    if (next?.hidden === false && next.blocksJoin) {
      const breaks: number[] = [];
      for (let index = start; index < end; index += 1) {
        const entry = facts[index]!;
        if (entry.hidden && entry.pageBreakBefore) breaks.push(index);
      }
      // Only a run with exactly one break was observed; several stay dropped.
      if (breaks.length === 1) retained.add(breaks[0]!);
    }
    start = end;
  }
  return retained;
}

/** Compatibility projection governed by
 * {@link WORD_HIDDEN_PARAGRAPH_UNJOINABLE_PAGE_BREAK}: sequence indices of the
 * hidden paragraphs whose pageBreakBefore applies as an authored break. */
export function wordHiddenParagraphPageBreakEntries(
  sequence: readonly BodyLayoutSequenceEntryFor<unknown>[],
): ReadonlySet<number> {
  return wordHiddenParagraphRetainedBreaks(sequence, (entry): WordHiddenParagraphRunFact => (
    entry.kind === 'consume-source'
      ? { hidden: true, framed: entry.framed !== undefined, pageBreakBefore: entry.pageBreakBefore === true }
      : {
          hidden: false,
          blocksJoin: entry.kind === 'adjacent-table-group'
            || (entry.kind === 'body-block'
              && (entry.block.kind === 'table' || entry.block.framed === 'frame')),
        }));
}

function paragraphHasOnlyDrawingAnchors(layout: ParagraphLayout): boolean {
  return layout.drawings.length > 0 && layout.lines.every((line) =>
    line.placements.every((placement) =>
      placement.kind === 'drawing' || placement.kind === 'anchor-host'));
}

/** A positive-size inline DrawingML resource that participates in line flow. */
export function wordPreBreakInlineDrawingResource(layout: ParagraphLayout): boolean {
  return layout.lines.some((line) => line.placements.some((placement) =>
    ((placement.kind === 'resource'
      && (placement.resourceKind === 'image' || placement.resourceKind === 'chart'))
      || placement.kind === 'drawing')
    && placement.advancePt > 0
    && placement.bounds !== undefined
    && placement.bounds.widthPt > 0
    && placement.bounds.heightPt > 0));
}

/** Host-relative drawing extent below the following paragraph's flow cursor. */
export function wordPreBreakHostAnchorExtentPt(
  layout: ParagraphLayout,
  anchorTopPt: number,
): number | null {
  if (!paragraphHasOnlyDrawingAnchors(layout)) return null;
  const drawings = layout.drawings.filter((drawing) => (
    drawing.anchorLayer?.verticalOwnership === 'host'
    && Number.isFinite(drawing.flowBounds.xPt)
    && Number.isFinite(drawing.flowBounds.yPt)
    && Number.isFinite(drawing.flowBounds.widthPt)
    && Number.isFinite(drawing.flowBounds.heightPt)
    && drawing.flowBounds.widthPt > 0
    && drawing.flowBounds.heightPt > 0
  ));
  if (drawings.length !== layout.drawings.length) return null;
  const bottomPt = Math.max(...drawings.map((drawing) =>
    drawing.flowBounds.yPt + drawing.flowBounds.heightPt));
  return Math.max(0, bottomPt - anchorTopPt);
}

/** Returns the retained anchor paragraph with its compatibility-only flow charge removed. */
export function wordFlowNeutralPreBreakAnchorParagraph(
  layout: ParagraphLayout,
): ParagraphLayout | null {
  if (!paragraphHasOnlyDrawingAnchors(layout)) return null;
  const { paragraphMark: _paragraphMark, ...withoutMark } = layout;
  return Object.freeze({
    ...withoutMark,
    advancePt: 0,
    flowBounds: Object.freeze({ ...layout.flowBounds, heightPt: 0 }),
  });
}

export const WORD_PARAGRAPH_FOOTNOTE_CONTINUATION = defineCompatibilityRule({
  id: 'word-paragraph-footnote-continuation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'paragraph-footnote-continuation',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS',
  },
  description: 'Existing Word-produced controls cover a completed body paragraph with a long note, following body text and a following hard page/section break without an intervening note. Registered earlier controls kept a short-note/font-size case and a long body paragraph with references on opposite pages whole; their inputs are not retained, so later classes do not claim to reproduce them. Public Word 16.113.3 controls (exact lines, one note of two or four 10pt or two 8pt lines, 6pt authored after on the paragraph whose last line closes with the reference, widowControl off/on and keepLines) split the note when the whole note missed only because of that authored after and kept it whole at the exact charged fit or without after; a one-line note there has no head and stays on the unchanged fallback. This continuation-mode policy decides only whether a note may split; where its head is reserved is governed by word-reference-line-footnote-allocation. It does not claim general Word pagination equivalence or support width-changing continuation. Notes that cannot fit with their first reference line on a fresh page use the separate content-retention policy. Evidence: PR #1726 controls.',
});

/** Decide continuation admission within the documented input classes.
 * Evaluated once for each reference-line note plan. `wholeNoteFitsOnly-
 * WithoutTrailingAfter` is the after-only class: the whole note misses beside
 * a unit that completes its paragraph but fits when only that paragraph's
 * admissible authored after (WORD_TRAILING_SPACE_AFTER_FIT_ADMISSION) is
 * excluded. It permits a split even when the whole note fits a fresh page and
 * nothing follows the reference; it does not decide where the head goes.
 * `pageOpensWithIncomingTail` is the carried-tail class: the page's band
 * already opens with real retained lines of a note continued from an earlier
 * page. Public Word 16.113.3 controls (single column, exact 10pt lines, two
 * notes; a two- or four-line second note whose reference closes its
 * paragraph, with or without authored after; and the automatic-line K03
 * document) split such a whole-missing note beside the tail instead of moving
 * the reference line, and kept it whole where the charged total fits. Pages
 * without such a tail keep the exclusion above; this is not a universal Word
 * rule. */
export function wordParagraphFootnoteMayContinue(input: Readonly<{
  wholeNoteFitsWithReference: boolean;
  wholeNoteFitsFreshPage: boolean;
  textAfterReference: boolean;
  hardBreakBeforeNextNote: boolean;
  wholeNoteFitsOnlyWithoutTrailingAfter: boolean;
  pageOpensWithIncomingTail: boolean;
  /** The note joins a column band (WORD_PER_COLUMN_FOOTNOTE_BANDS). */
  columnBand: boolean;
}>): boolean {
  return !input.wholeNoteFitsWithReference
    && (input.columnBand || !input.wholeNoteFitsFreshPage || input.textAfterReference
      || input.hardBreakBeforeNextNote
      || input.wholeNoteFitsOnlyWithoutTrailingAfter || input.pageOpensWithIncomingTail);
}

/**
 * Footnote reservation order inside one paragraph fragment (continuation
 * mode only). ECMA-376 §17.11.21 / §17.18.34 fix only ownership: a
 * note starts on the page that paints its reference. They do not prescribe
 * how a page's height is divided between a note and later body lines.
 *
 * Library policy: at each line that first references notes on the page, the
 * paginator takes one immutable note plan from that line's remaining capacity
 * (earlier plans already charged; preceding new notes whole, only the last
 * new note partitionable to at least one real line plus any native notice;
 * {@link WORD_FOOTNOTES_OF_LINE_WAIT} where that does not fit).
 * Later lines of the paragraph are admitted only beside the committed plans.
 * A later reference line can add reserve but never repartition, shrink or
 * drop an earlier plan; if its own plan does not fit, that line and every
 * later line are rejected together and no part of its plan is committed.
 *
 * Observed basis (finite, not a universal Word algorithm): Word 16.113.3
 * source-open controls with one column, exact 10pt lines, widowControl off,
 * single-paragraph notes and the reference on the first of several lines.
 * Authored exact-6pt separator stories at 36pt and 35.95pt remaining kept
 * two and one note lines beside the reference line and moved the next body
 * line; bare and missing separator stories and a fourteen-line continuing
 * paragraph also moved the body line after the note head. Extending the same
 * commitment to later reference lines is owner-approved library policy.
 */
export const WORD_FOOTNOTE_PARAGRAPH_WIDOW_CONTROL = defineCompatibilityRule({
  id: 'word-footnote-paragraph-widow-control',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'row-minimum-beside-footnote-start',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.44 widow control, on by default, also holds where a footnote continues on the next page: a paragraph of the note leaves at least two lines on the page and takes at least two to the next one, so one of two or three lines stays whole. Where that leaves no line of the note on the page, the line of its reference moves too. Windows Word PDFs of the same page ends with a note of 8 lines, mode 15: as eight paragraphs of one line it breaks 1/7, 2/6, 3/5, 5/3 and 7/1, as one paragraph 2/6, 3/5, 5/3 and 6/2, never 1/7 or 7/1; a note of two lines breaks 1/1 as two paragraphs and stays whole as one. Two Windows Word PDFs of real documents of 17 and 286 pages, modes 14 and none, break notes 3/2, 8/5, 2/8 and 3/3, none with one line on a side. The exact-line controls of word-reference-line-footnote-allocation and word-paragraph-footnote-continuation that keep one line of a note switch widow control off in the note. Library limits: a paragraph of three lines was not measured on its own; endnotes keep their breaks; on a page that cannot hold two lines of a note at all, one line is kept, and so it is in a note that no page took (content-retention policy). Not applied to OpenDocument models.',
});

/** Governed by {@link WORD_FOOTNOTE_PARAGRAPH_WIDOW_CONTROL}: where the lines
 * `lineStart` to `lineEnd` of a paragraph of `total` lines may end instead,
 * the nearest place with fewer lines (`lineStart` when there is none) or,
 * with `grow`, with more. */
export function wordFootnoteParagraphLineEnd(
  lineStart: number,
  lineEnd: number,
  total: number,
  continuesFromPrevious: boolean,
  grow: boolean,
): number {
  const legal = (end: number) => end === total
    || (total - end > 1 && (continuesFromPrevious || end - lineStart > 1));
  let end = lineEnd;
  while (end > lineStart && !legal(end)) end += grow ? 1 : -1;
  return end;
}

export const WORD_SPLIT_FOOTNOTE_ENDS_TEXT = defineCompatibilityRule({
  id: 'word-split-footnote-ends-text',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'gap-docx-notes',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'ECMA-376 §17.11 does not say what a page holds beside a note that continues on the next page. The widow control of the note can leave a line of the page unused (word-footnote-paragraph-widow-control: a note of four lines breaks 2/2 where three fit). Word leaves that line empty: the paragraph after the reference starts the next page, or the next column where each column has its own notes. Windows Word PDFs of 12 controls, compatibility modes 14 and 15: a note of 4, 5 or 6 lines with room for all but one, widow control stated and by default, also as the second note of the page, after a continued note and as a note of two paragraphs; and mode 14 at the end of a column. A paragraph of nothing but a page break also moves, so the page after the reference holds only the rest of the note (5 controls, both modes); a break after the reference, or before the text of the next paragraph, does not. Known difference: in mode 15 a pageBreakBefore paragraph also starts after the rest of the note (3 controls); here it shares that page. Not measured, and laid out as before: further lines of the paragraph with the reference, vertical sections, and columns that share one note area without compatibility mode 15.',
});

export const WORD_FOOTNOTES_OF_LINE_WAIT = defineCompatibilityRule({
  id: 'word-footnotes-of-line-wait',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-note-order',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'ECMA-376 §17.11 does not say what happens to a footnote when the one before it continues on the next page. Word prints footnotes in order, one after the other. Windows Word PDFs of two references on one line, 24 cases each in compatibility modes 14 and 15 (notes of 1, 3, 5 and 30 lines, at the top and near the end of a page; in a paragraph, before further text and in a table cell). Mode 14: the first note takes the room that is left and continues; the second starts behind its last line, on a later page than its reference. Mode 15: the line moves to the next page when its last note cannot start on this one; where the notes exceed a page, the first fills that page and the second waits as in mode 14. Both: a first note that fits leaves the second to continue; the line moves when the first cannot start. 45 more cases each in modes 12, 14 and 15 (references on one, two and three lines, widow control, keepLines, a first note that just fits, a following paragraph or continuous section) give the same for lines that are kept together, each with a note: in mode 15 they move together, in mode 14 the later note waits, except that keepLines moves on where the first note fits and the later one cannot start. A later reference outside those lines never stands on a page on which a note is cut or waits, not even in a line that widow control leaves free. OpenDocument models follow mode 15, not measured. Measured, and laid out as before: table rows whose notes fit one page, which mode 14 cuts like a paragraph line (2 cases; here the row moves). A page, or in mode 14 a column with its own notes, that holds only the middle of a note has no text above it either, also where widow control leaves a line free: Windows Word, 48 cases per mode on pages of one column and 48 in mode 14 in two, notes of 18 to 45 lines on pages of 19. Not measured, and laid out as before: beside a middle of a note whose next line is too tall for the rest of the page. Known difference: Word keeps the paragraphs of a note that have keepLines whole (10 of those cases in each set).',
});

export const WORD_REFERENCE_LINE_FOOTNOTE_ALLOCATION = defineCompatibilityRule({
  id: 'word-reference-line-footnote-allocation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'footnote-reference-line-head-boundary',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS',
  },
  description: 'With footnote continuation enabled, a referenced note is planned once at its reference line and later body lines of the paragraph are admitted only against that committed plan. Observed in exact-line single-column controls with first-line references (36pt and 35.95pt boundaries kept two and one head lines and moved the following line; a long continuing paragraph moved after the head). Later reference lines follow the same library policy and are rejected atomically when their own plan cannot fit. Separator band charges and other classes (columns, keep/widow, non-exact lines) are not established by these controls.',
});

/** Saved print controls: only a hard page/section boundary before the next
 * reference qualifies; a column break or intervening note does not. */
export function wordFootnoteLookaheadBoundary(entry: BodyLayoutInput['sequence'][number]): boolean {
  return (entry.kind === 'authored-break' && entry.break !== 'column')
    || (entry.kind === 'begin-section' && entry.section.startType !== 'continuous')
    || (entry.kind === 'body-block' && entry.block.kind === 'paragraph' && entry.block.pageBreakBefore);
}

export const WORD_FOOTNOTE_BENEATH_TEXT = defineCompatibilityRule({
  id: 'word-footnote-beneath-text',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'footnote-beneath-text',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.11.21 places beneathText footnotes "immediately below the last line of text on the page". Word reads the position from the section\'s own footnotePr only: beneathText in settings.xml alone leaves the footnotes at the page bottom, a section beneathText wins over settings pageBottom, and a section pageBottom wins over settings beneathText. The footnote area (separator band, then the notes) starts at the bottom of the last body line of the page, including a paragraph that holds a page break, and a page whose text reaches the bottom keeps the pagination of pageBottom with the notes right below its last line. A section that follows on the next page keeps its own position. In two compatibility-mode-15 columns the page-wide note area starts below the deeper column and flows through the columns. Evidence: Windows Word 16.0.20625 PDF exports, 9 controls (settings only, section only, section over settings both ways, a full page, a page ending in a page break, one note per page, beneathText then pageBottom sections, two columns).',
});

/** Consumed by body-paginator.ts footnoteStack. */
export const WORD_FOOTNOTE_COVERED_PAGE_BOTTOM = defineCompatibilityRule({
  id: 'word-footnote-covered-page-bottom',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-147-footnote-on-covered-page',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.11.21 pageBottom does not say where a footnote stands on a page whose header covers the whole body band. Word for Windows (public specimen docx-147, compatibility mode 15) keeps it at the bottom of the body, over the header, one line of the note a page. The library then takes the authored top margin, not the end of the header, as the highest place an over-tall note may start (that limit is not measured).',
});

export const WORD_PER_COLUMN_FOOTNOTE_BANDS = defineCompatibilityRule({
  id: 'word-per-column-footnote-bands',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'multi-column-footnote-ieee-controls',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.11.21 puts pageBottom footnotes at the bottom of the page without defining multi-column note geometry. In Windows Word controls of two- and three-column sections (equal and 144/288pt columns, exact 12pt body and 10pt note lines), compatibility modes 11, 12 and 14 give each column its own note band, independent of footnoteLayoutLikeWW8 and the other legacy compatibility flags: a column\'s band holds the notes referenced in that column, wraps them at that column\'s width, starts with its own one-line separator band (also for an empty separator story) and ends at the body bottom, even when a column break ends the column early; a column without references keeps its full height. A note that does not fit continues at the top of the next column\'s band, before that column\'s own notes, and then on the next page; the reference line stays with as much of the note as fits, even when the whole note would fit the next column or a fresh page with nothing after the reference (one-line paragraphs closed by the reference, 10- and 20-line notes), unlike the single-column fallback of WORD_PARAGRAPH_FOOTNOTE_CONTINUATION. Endnotes follow the text in the column flow. Compatibility mode 15 (with or without footnoteLayoutLikeWW8) instead flows one page-wide note area through the columns; see WORD_PAGE_WIDE_FOOTNOTE_AREA. An omitted compatibility mode keeps the page band.',
});

/** Gate of {@link WORD_PER_COLUMN_FOOTNOTE_BANDS} for the active region; the
 * document gate (including a producer that lays notes out per column, such as
 * LibreOffice) is DocxCompatProfile.perColumnFootnoteBands. */
export function wordPerColumnFootnoteBandsApply(
  compat: Pick<DocxCompatProfile, 'perColumnFootnoteBands'>,
  regionColumnCount: number,
): boolean {
  return regionColumnCount > 1 && compat.perColumnFootnoteBands;
}


export const WORD_PAGE_WIDE_FOOTNOTE_AREA = defineCompatibilityRule({
  id: 'word-page-wide-footnote-area',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'mode15-footnote-area-controls',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.11.21 does not define multi-column pageBottom geometry. Windows mode15 controls with two and three columns, equal and unequal widths, exact12pt body and exact10pt notes flow a source-ordered note prefix through one common-height area. Every body column is shortened by that height; later references can reflow earlier body columns. The largest prefix compatible with its retained references is selected, then the smallest common height retaining that prefix balances the area. Each destination wraps its source suffix at its own width. Only the first separator paints ink; the other columns reserve its measured advance. One-to-two and two-to-one continuous-section controls, including references on both sides, retain the first reference section as area owner. Compatibility flags do not change this mode15 observation. Omitted modes retain the page band. Single-column owners retain the independently measured physical-page split policy of WORD_PARAGRAPH_FOOTNOTE_CONTINUATION.',
});


export const WORD_PAGE_WIDE_ENDNOTE_AREA = defineCompatibilityRule({
  id: 'word-page-wide-endnote-area',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'mode15-endnote-area-controls',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'Windows Word controls with compatibility mode 15, two equal columns, exact 12pt body lines and exact 10pt note lines balance the final body columns before document-end notes. The endnotes start below their common body edge, flow through the section columns in source order and continue on subsequent pages. The smallest common height retaining the selected note prefix balances the area; only its first separator occurrence paints ink. Thirty- and hundred-line body controls with multiple endnotes, plus a combined footnote/endnote control, bound the observation. Earlier modes retain sequential endnote column flow; absent modes are not inferred.',
});


export const WORD_CONTINUOUS_SECTION_FOOTNOTE_PAGE = defineCompatibilityRule({
  id: 'word-continuous-section-footnote-page',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'continuous-section-footnote-controls',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 Part4 section14.8.3.20 allows reference-free paragraphs after a continuous section break on a page containing earlier footnotes when footnoteLayoutLikeWW8 is true. Windows controls of exact12pt single-column sections keep the following section on the same page in mode15, with or without the flag, and in mode11 with the flag; mode11 without the flag starts another page. Mode15 also keeps one-to-two and two-to-one column transitions on the page, including a later reference. A mode11 two-to-one control with a column-owned footnote band starts another page despite the flag, so that observed column-band class retains its physical-page boundary. With the normative legacy flag, a later new reference starts another page; mode15 is the separately observed exception.',
});

export function wordContinuousSectionMayShareFootnotePage(
  compat: Pick<DocxCompatProfile, 'continuousSectionKeepsFootnotePage' | 'footnoteLayoutLikeWW8'>,
  hasColumnBands: boolean,
): boolean {
  return compat.continuousSectionKeepsFootnotePage
    || (compat.footnoteLayoutLikeWW8 && !hasColumnBands);
}

export const WORD_PAGE_SECTION_AFTER_FOOTNOTE_TAILS = defineCompatibilityRule({
  id: 'word-page-section-after-footnote-tails',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-077-long-notes',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows and macOS (PDF export)',
  },
  description: 'ECMA-376 §17.11 defines continued notes and their continuation separator but not how a continued note meets a section break. Word prints the rest of the note first, on pages of the outgoing section with its columns and without body text, and starts a nextPage, oddPage or evenPage section on the page after (an omitted w:type is nextPage, §17.6.22); the empty page of a parity start comes after the note. Windows Word PDFs of 48 controls: compatibility modes 14 and 15, each start type and the omitted one, one and two columns on either side in all four combinations, 16 of them with an outgoing section that began continuously; and the public specimens docx-077 (two columns to one, also Mac Word) and docx-173 (one to one). The number of columns makes no difference, so w15:footnoteColumns is not asked. A note laid out this way was printed whole before the section, so no later reference to it prints it again (Word rejects a second reference to one note as corrupt; library policy). Left to the earlier behaviour, where the incoming page takes the waiting tails: a vertical section (docx-074: the Word PDFs of its two-column to one-column tbRl break show no tail page). Not measured, and left there too: a continuous break promoted to a new page. Continuous and nextColumn sections keep their own note policies, and OpenDocument models are left out.',
});

/** Whether a section of this start type begins on a new page (§17.18.77). */
export function startsOnNewPage(startType: string): boolean {
  return startType === 'nextPage' || startType === 'oddPage' || startType === 'evenPage';
}

/** Gate of {@link WORD_PAGE_SECTION_AFTER_FOOTNOTE_TAILS}: whether a section
 * start drains the waiting note tails first. */
export function wordPageSectionDrainsFootnoteTails(
  compat: Pick<DocxCompatProfile, 'wordFootnotePageEnds'>,
  startType: string,
  horizontal: boolean,
): boolean {
  return compat.wordFootnotePageEnds && horizontal && startsOnNewPage(startType);
}

export const WORD_FRAME_MEMBER_PAGE_BREAK_SPLITS_FRAME = defineCompatibilityRule({
  id: 'word-frame-member-page-break-splits-frame',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'frame-member-page-break-controls',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 section17.3.1.11 makes adjacent paragraphs with identical framePr one text frame, and section17.3.1.23 starts a paragraph with pageBreakBefore on a new page, without saying which wins when a later member of the frame has the break. Three Windows Word controls (a 300pt square page with 20pt margins, Arial 10pt, framePr w=2400 wrap=around vAnchor=text hAnchor=margin xAlign=right): three two-line body paragraphs, then two members whose second has pageBreakBefore, then body text; the same frame after eighteen one-line body paragraphs, so its first member takes the last line of the page; and three members whose second has the break. In all three Word splits the frame at the breaking member. The members before it stay on the earlier page where the frame was placed: the first member at the bottom of the preceding text (y=89pt mid-page, 227pt on the full page), at the right of the margin. The breaking member and the members after it form a frame at the top of the next page (y=20pt, then 32pt for a third member). The body text after the frame starts at the same top (y=20pt) and wraps beside it at the left, the next paragraph following below once the wrapped lines pass it. So in a text-anchored frame (vAnchor=text, not a drop cap) a member after the first laid-out one, by the same visibility decision that forms the group, with pageBreakBefore starts a new frame group in the body, and that continuation begins a new frame run: the earlier members, and the earlier frames of their run, are not moved to the page of the anchor paragraph after the break (WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH). Only body flow paginates; frames in table cells, headers, footers and notes, where pageBreakBefore starts no page, are not split. Not measured, and left to the earlier behaviour (the break of a later member is dropped, or the run is kept): page- and margin-anchored frames and drop caps, and pageBreakBefore on the first paragraph of a differing frame inside a run of consecutive frames (that frame keeps its break, but the run is not restarted and still follows its anchor paragraph). Not measured, following the same grouping: a multi-column section.',
});

export const WORD_SECTION_START_DISPLAYED_PARITY = defineCompatibilityRule({
  id: 'word-section-start-displayed-parity',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-section-parity',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.77 (oddPage, evenPage) and §17.6.12 (pgNumType start) do not say whether page parity is physical or displayed, nor what happens to a restart number of the wrong parity. Word decides from displayed numbers. Let prev be the displayed number of the last page before the section and N its first displayed number (the start attribute, else prev + 1). For oddPage and evenPage a wrong-parity N is raised by one (start 2 under oddPage shows 3; start 1 under evenPage shows 2), with or without facing pages. With evenAndOddHeaders or mirrorMargins, a nextPage, oddPage or evenPage section whose N has the parity of prev gets an empty page before it (no header, footer, body or notes) that takes no displayed number: 1 then start 1 or 3 pads, start 2 or none does not; after 1, 2 the outcomes reverse; first page 0 then 1 never pads; titlePg and missing header stories change nothing; mirrorMargins alone pads like evenAndOddHeaders. Without facing pages an explicit restart under oddPage or evenPage only renumbers (1 then oddPage start 2 shows 1 / 3 4), and nextPage never pads. When the section continues numbering and prev + 1 has the wrong parity, an empty page takes the skipped number whether or not facing pages are on: the docx-023-breaks public specimen, Windows and Mac Word PDFs, leaves page 5 empty before an evenPage section after page 4, then an oddPage section after page 6 starts on 7. continuous and nextColumn sections never pad, even on a forced page advance. Mirror margins themselves keep following physical pages. Evidence: 31 Windows Word 16.0.20625 PDF controls for #2545 varying one parameter at a time (section type, start number, first-section start, evenAndOddHeaders, mirrorMargins, titlePg, header stories), and the docx-023-breaks specimen. Library choices, unverified: NUMPAGES keeps counting the empty pages (physical count) and SECTIONPAGES keeps its cached result.',
});

export const WORD_NEXT_COLUMN_SECTION_UNBALANCED = defineCompatibilityRule({
  id: 'word-next-column-section-unbalanced',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'next-column-then-continuous',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'ECMA-376 §17.18.77 balances the columns of the section above a continuous section start; it does not say how a nextColumn section is balanced that starts beside the section before it and so holds only the columns left on the page. Word does not balance it there: it fills those columns in turn. Evidence: Word PDF exports in compatibility modes 14 and 15, three columns, a four-line section in the first and a nine-line nextColumn section after it, then a one-column continuous section: nine lines in the second column, none in the third. A nextColumn section that runs over to a later page holds all its columns there and is balanced as any other. Only equal column widths were measured.',
});

export const WORD_BALANCE_BESIDE_NOTES = defineCompatibilityRule({
  id: 'word-balance-beside-notes',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'columns-balanced-beside-notes',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'ECMA-376 §17.18.77 balances the columns of the section above a continuous section start; it does not say what the footnotes of the page do to the balance. Word balances each section on its own body content: notes of the section itself, of another section of the page or of a later one do not change the height it aims at, and only bound the bottom of a column. Evidence: Word PDF exports of 8 documents with 22 cases each (compatibility modes 14 and 15, two and three columns, one-line and longer paragraphs; notes in the first or the last column, one or several, long ones, in the section itself or a later one, several such sections on a page).',
});

export const WORD_ANCHOR_AFTER_TERMINAL_PAGE_BREAK = defineCompatibilityRule({
  id: 'word-anchor-after-terminal-page-break',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'anchor-after-terminal-page-break',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.3.3.1 starts the next page at a page break and does not say where the anchors of floating objects stand that follow the last break of a paragraph with nothing else behind it. Word keeps the paragraph mark on the page of such a break (§17.3.1.27, Part 4 §14.8.3.38 splitPgBreakAndParaMark), and the objects with it: they are drawn on the page before the break. Evidence: Word PDF exports of 5 documents in modes 14 and 15 with text boxes or pictures behind the break. An inline object or text behind the break takes the objects to the next page with it. With splitPgBreakAndParaMark the mark and, unmeasured, the objects stand on the next page.',
});

/** Applied by the parser (`FramePrFacts::resolve`). */
export const WORD_FRAME_PLACEMENT_DEFAULTS = defineCompatibilityRule({
  id: 'word-frame-placement-defaults',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word', version: '16.0.20625', platform: 'Windows' },
  description: 'ECMA-376 §17.3.1.11 gives a frame without w:vAnchor the page as its vertical base, and [MS-OI29500] §2.1.43 names the text. Windows Word places such a frame from the top margin (modes 14 and 15). Before mode 15 a frame whose w:y is 0 or missing, with w:yAlign absent or inline, stands at its paragraph whatever its w:vAnchor; in mode 15 it takes 0 as the position. Drop caps (w:dropCap) stand at their text and were not part of the controls.',
});

export const WORD_STYLE_SEPARATOR_PARAGRAPH = defineCompatibilityRule({
  id: 'word-style-separator-paragraph',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'style-separator-paragraph',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.3.2.36 says that a paragraph mark with w:specVanish never ends its paragraph for display; it does not say which properties the resulting paragraph has. In Word it takes the indents, the space before, the tabs, the number, the outline level, the alignment and the borders of the first paragraph, and the line spacing, the space after and the keep with next of the last. Evidence: Word PDF exports of 2 documents with 131 style separators (a run-in heading and its text): a second paragraph with 12pt before leaves no such space; 2pt after and an automatic multiple of 1.15 of the second hold, not the values of the first. The specimen docx-176 varies one property each: the indent, the tab stop, the alignment and the border are those of the first paragraph, and a number of the second is not shown. The heading in an outline is the text of the first paragraph. Joined are neighbouring paragraphs of the main text, as many as separators connect; a paragraph with section properties or a deleted mark, and table cells, headers, footers and notes, keep their blocks. Not measured, and kept as paragraphs of their own rather than losing the property: a second paragraph that starts a page or is framed, or a first one that is framed.',
});
