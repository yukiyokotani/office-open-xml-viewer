import { defineCompatibilityRule } from './compatibility.js';
import type { DocxCompatProfile } from './compat-profile.js';
import type { AnchorFrameGeometry, AnchorReferenceFramesInput } from './anchor-frame.js';
import type {
  LayoutRect, ParagraphLayout, PointPt, SectionRegionCoordinateSpace, StoryLayout, UprightResourceOrientation,
} from './types.js';
import type { FramePr } from '../types.js';

/** Evidence: Word for Mac PDF exports of synthetic controls (issue #1615):
 * margin-, page- and paragraph-relative pictures; square, full-width square
 * and topAndBottom wrap; allowOverlap on and off; single anchors, anchors in
 * adjacent paragraphs and a later anchor sharing a page with an accepted one;
 * multi-line anchor paragraphs with the anchor run on the first or last line;
 * widow control; keepNext on the preceding paragraph; a picture taller than
 * any page remainder; two newspaper columns; a full-width picture mid-body;
 * and a 400-paragraph document with six clustered anchors. */
export const WORD_PAGE_ANCHOR_LINE_DEFERRAL = defineCompatibilityRule({
  id: 'word-page-anchor-line-deferral',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'page-anchor-line-deferral',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'ECMA-376 does not say where a page-owned drawing goes when its own wrap exclusion pushes its anchor line off the page. Word tests anchor lines in flow order on each page: with the page-owned anchors already accepted on page N whose lines precede line L, plus the anchors on L, Word lays out N again; if L stays on N (any column of the region) those anchors are accepted and the earlier lines wrap around them. Otherwise page N keeps its layout without them, L starts a later page as if the page ended just above L (keepNext and widow control act as for an overflow; a mid-paragraph anchor line splits its paragraph), and the anchors go to the page where L lands. Counterexamples in the same controls: a line that still fits keeps its picture on N, and the first line of a page stays even when its picture pushes it past the body bottom. Unmeasured: a deferral whose line would otherwise fall in an earlier column of a multi-column page moves to the next page, not the next column.',
});

/** ECMA-376 §20.4.2.11 and §20.4.3.5 position a paragraph-relative float but
 * do not say what happens when its box would end below the page's text area. */
export const WORD_HOST_FLOAT_BOTTOM_MARGIN_DEFERRAL = defineCompatibilityRule({
  id: 'word-host-float-bottom-margin-deferral',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'host-float-bottom-margin',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In compatibility mode 15 a square, topAndBottom, tight or through float positioned relative to its paragraph or line, whose box would end below the bottom of the text area, either rises to end at that bottom or moves its anchor line on; the box is the drawing extent (§20.4.2.7) widened by its effect extent (§20.4.2.6), not its wrap distances (§20.4.2.3). Windows Word 16.0.20625 controls, a float anchored in the 32nd line (top 740.2pt) of a page whose text area ends at 776.7pt: line2 L2b (20pt lines grid, 20pt float ending -0.5, +0.5, +3.5 and +20pt from the bottom): at -0.5pt the line stays; at +0.5, +3.5 and +20pt it starts the next page with its float, for square and topAndBottom wrap and paragraph- or line-relative positions alike; wrapNone, margin- and page-relative floats and every mode-14 control stay and overhang. line3 L3b: tight and through floats move their line in mode 15 and overhang in mode 14. line3 L3c: the moved line meets its own float with its content box (WORD_GRID_LINE_CONTENT_FIT_ADMISSION): a topAndBottom float starting 1pt or 3pt above the cell bottom, below the 9pt line\'s content box, leaves the line at the top of its new page and pushes the next line below it, one starting 4pt above pushes the line itself, and a square float below the content box does not narrow the line; mode 14 pushes or narrows the line for any overlap with its cell. line4 L4a: a box ending 0.5pt inside the body with distB 10pt keeps its line in modes 15 and 14; the same box with effectExtent b 10pt moves the line in mode 15. line4 L4b: without a lines grid, exact 20pt lines behave the same (+3.5pt moves, -0.5pt stays, mode 14 overhangs), and so does an exact line on a grid; when the anchor line is an automatic single 9pt Noto Sans line (about 12.3pt tall), the +3.5pt square float instead rises by 3.5pt to 756.7-776.7pt and the line stays, while mode 14 overhangs. line4 L4c (two columns, column-relative float, square or topAndBottom): the crossing float in column 1 moves its line to the top of column 2 with the float 20pt below it; in column 2 the line starts the next page; mode 14 overhangs. line4 L4d: a keepNext predecessor goes with the moved line. line4 L4e (a page-top paragraph with 730pt floats, ending 11pt below the bottom, anchored in its first and second lines): the first line stays and is not wrapped by its float, the second line starts page 2 with its float and stays there as that page\'s first line, and the third line, with no float, starts page 3. line4 L4f (a two-line paragraph, a 60pt float at offset 0 anchored in its second line): the first line stays on the page without wrapping, the second line moves, and the float is placed at offset 0 from the moved line\'s top; mode 14 wraps both lines and overhangs. line5 L5a (no grid, the automatic 9pt anchor line ending near 752.5pt, square floats at +20pt): a 23.7pt float rises to 753.0-776.7pt and the line stays; 24.7, 30 and 36pt floats, which would rise to start at 752.0, 746.7 and 740.7pt, move the line. line5 L5b (20pt grid, the float anchored in line 31, cell 720.2-740.2pt, at +40pt): 20 and 36.5pt floats rise to 756.7 and 740.2pt and the line stays; a 37pt float, which would start at 739.7pt, moves line 31 to the next page with its float 40pt below. line5 L5c: a topAndBottom float rises the same way (756.7-776.7pt) and pushes the next line to the next page. line5 L5d: with effectExtent t 10pt a 20pt float, which would rise to start its widened box at 746.7pt, moves the line; a 10pt float with effectExtent b 10pt rises to 756.7-766.7pt, its effect extent ending at the bottom. line5 L5e (a one-line page-top paragraph with a 730pt float): mode 15 keeps the line at x=72pt unwrapped and starts the next paragraph on page 2; mode 14 wraps the line and both following paragraphs beside the overhanging float on page 1; a two-line page-top paragraph with the float only in line 1 starts line 2 and the next paragraph on page 2. line5 L5f: in two columns, a mid-column line of column 2 with a 730pt float moves to page 2, stays there as its first line, and the next paragraph starts page 3, not column 2. Rule: a crossing float rises to end at the bottom when its risen box, widened by its effect extent, still starts at or below its anchor line\'s bottom (the whole cell of a grid line; equality rises); otherwise its anchor line moves to the next column or page as for an overflow, the lines left behind are laid out without the moved float, and the float follows the line. A line that already starts its region stays: its crossing floats take no part in text wrap, and the page ends after that line, also in a multi-column section. Library choices, unmeasured: a line at the top of a later column on a page with content moves like any other line; balanced columns and footnote areas keep the overhang. Other compatibility modes keep the overhang.',
});

export const WORD_WRAPPING_FLOAT_PAGE_BOTTOM_RISE = defineCompatibilityRule({
  id: 'word-wrapping-float-page-bottom-rise',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'anchor-page-foot',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'ECMA-376 §20.4.3 positions a drawing and does not say what happens where its box leaves the page. In compatibility modes 11, 12, 14 and an omitted mode Word raises a square, tight, through or topAndBottom drawing whose box, widened by its effect extent (not by its text distances), would end below the page to end at the page bottom (not the margin), and never above the page top; its anchor line stays unless the raised drawing leaves it no room (word-host-anchor-line-deferral, word-page-anchor-line-deferral). The vertical reference does not matter (paragraph, line, margin, page), and drawings of headers and footers rise too. In a vertical (tbRl) section mode 15 does the same along the physical vertical. A box that ends between the bottom margin and the page bottom keeps its place. A drawing without wrapping (wrapNone, also behind the text) is never moved in any mode: it stays at its position, and what lies outside the page is not seen. In a horizontal section of mode 15 word-host-float-bottom-margin-deferral places the paragraph- and line-relative drawings, and page- and margin-relative ones stay where they are. Evidence: Word PDF exports on a 792pt page of 89 cases in modes 14 and 15 (text boxes, pictures, groups and VML shapes; heights 60 to 1200pt; anchors at the head, middle and foot of the page; one and two columns) and of 47 cases in modes 11, 12, omitted, 14 and 15 (body, effect extents, text distances, headers, footers, a tbRl section, table cells). Measured but not applied: before mode 15 a layoutInCell drawing in a table cell rises to end at the bottom of the text area, not above its cell, and one with layoutInCell off as in the body; a cell is laid out before its place on the page is known. A paragraph-relative footer drawing of mode 11 ends 20pt higher.',
});

/** {@link WORD_WRAPPING_FLOAT_PAGE_BOTTOM_RISE}: whether the rule holds in a
 * section of this direction. */
export function wordWrappingFloatsStayOnPage(
  compat: Readonly<{ wrappingFloatsStayOnPage: 'every-section' | 'vertical-section' | 'none' }>,
  verticalSection: boolean,
): boolean {
  return compat.wrappingFloatsStayOnPage === 'every-section'
    || (verticalSection && compat.wrappingFloatsStayOnPage === 'vertical-section');
}

/** {@link WORD_WRAPPING_FLOAT_PAGE_BOTTOM_RISE}: how far a wrapping drawing
 * rises to end at the bottom of `page`, all in the page's upright axes. */
export function wordWrappingFloatPageRisePt(
  geometry: Pick<AnchorFrameGeometry, 'objectFrame' | 'parentEffectExtent' | 'wrap'>,
  page: Readonly<{ yPt: number; heightPt: number }>,
): number {
  if (geometry.wrap.kind === 'none') return 0;
  const topPt = geometry.objectFrame.yPt - geometry.parentEffectExtent.topPt;
  const bottomPt = geometry.objectFrame.yPt + geometry.objectFrame.heightPt + geometry.parentEffectExtent.bottomPt;
  return Math.max(0, Math.min(bottomPt - page.yPt - page.heightPt, topPt - page.yPt));
}

export const WORD_WRAPPING_FLOAT_PAGE_TOP = defineCompatibilityRule({
  id: 'word-wrapping-float-page-top',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'anchor-page-foot',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'ECMA-376 §20.4.3.5 lets a negative offset place a drawing above its paragraph and does not limit it. Word moves a square, tight, through or topAndBottom drawing of the body that is positioned from its paragraph or line down to start at the top of the page before compatibility mode 15, and at the top margin in mode 15, where its offset would place it higher; its text then wraps around it there. Evidence: Word PDF exports with text boxes of 60 to 400pt and offsets of -100 to -400pt on a 792pt page with 72pt margins, whose anchor paragraph starts the page: all 32 cases of modes 12 and 14 start at 0pt and all 16 of mode 15 at 72pt, square and topAndBottom; exact-line controls with a 100pt box 100pt above the first line agree in modes 14 and 15, as do pictures in four documents of mode 15. Not applied, because not measured: table cells, headers, footers and vertical sections.',
});

/** {@link WORD_WRAPPING_FLOAT_PAGE_TOP}: the highest top of a wrapping body
 * drawing positioned from its paragraph or line. */
export function wordWrappingFloatMinTopPt(
  compat: Readonly<{ wrappingFloatsTop: 'margin' | 'page' | 'none' }>,
  page: Readonly<{ yPt: number }>,
  margin: Readonly<{ yPt: number }>,
): number {
  return compat.wrappingFloatsTop === 'none' ? Number.NEGATIVE_INFINITY
    : compat.wrappingFloatsTop === 'margin' ? margin.yPt : page.yPt;
}

export const WORD_HOST_ANCHOR_LINE_DEFERRAL = defineCompatibilityRule({
  id: 'word-host-anchor-line-deferral',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'anchor-page-foot',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (PDF export)',
  },
  description: 'A paragraph- or line-relative drawing that reaches above its anchor paragraph, because Word raised it (word-wrapping-float-page-bottom-rise) or by a negative offset, wraps earlier lines of its page (word-later-anchor-earlier-line-wrap), and that can push its own anchor line off the page. Word then lays out the page without the drawing, ends it above the anchor and starts the next page with it: the drawing is not on the earlier page, whose lines stay unwrapped, and room can remain at its foot. Drawings are tested in flow order, so one accepted earlier stays. The test is per page, not per column: where the anchor only reaches a later column of the page, the drawing stays at its first place. Before compatibility mode 15 the whole anchor paragraph moves, in mode 15 the lines from the anchor line on, subject to widow control. A paragraph that crosses the page before mode 15 with its anchor in the later part is laid out on the earlier page without the drawing. word-page-anchor-line-deferral is the same rule for page- and margin-relative drawings. Evidence: Word PDF exports of 29 documents with 720 cases in modes 11, 12, omitted, 14 and 15 (number of lines between the anchor and the page foot, drawing size and side, wrap distances, anchor at the start, middle and end of its paragraph, keepNext, keepLines, widow control, two drawings, two columns). In 218 cases the wrapped text pushes the anchor off the page; 191 move the anchor as described, in 23 the text still fits beside the raised drawing and it stays, 2 have two drawings of which the earlier stays and the later moves, and 2, with drawings nearly as high as the page, overlap their text. Known differences: a drawing as wide as its column in a page with later columns moves to the next column. Not applied, because not measured: vertical sections, where such a drawing keeps its first place.',
});

export const LIBRARY_ANCHOR_LINE_CYCLE_RECOVERY = defineCompatibilityRule({
  id: 'library-anchor-line-cycle-recovery',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/anchor-line-deferral.test.ts#settles a deferral that keepNext extends to an earlier anchor paragraph',
  },
  description: 'Library policy, no Office measurement, applied in every compatibility mode and column layout: word-page-anchor-line-deferral tests anchor lines in flow order with the anchors accepted before each, but the layout solver does not record acceptance, so where a test also pushes earlier accepted lines, or a deferral moves a keepNext (§17.3.1.15), keepLines (§17.3.1.14) or widow-control (§17.3.1.44) group with its drawings, those contextual tests can alternate between two layouts for ever. Only such an otherwise-fatal cycle is recovered, so every layout that converges is unchanged. First, later anchor lines on a page are deferred before earlier ones by context-checked proofs; if the run still cycles, the last oscillating drawing in source order gets a floor at the latest page it reached in the cycle, so its anchor line starts no earlier page unless it would start that page, and a persisting cycle floors the next one. Recovery shares one bounded pass budget per run, beyond which layout still fails closed. This recovers convergence where the contextual tests cycle; it is not a fidelity claim, and multi-column layouts are unmeasured. The warning channel is reserved for caller opt-outs, so it reports nothing.',
});

export const WORD_PAGE_ANCHOR_REGION_REGISTRATION = defineCompatibilityRule({
  id: 'word-page-anchor-region-registration',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'page-anchor-line-deferral',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'A page-owned drawing belongs to its page, not to the newspaper column its anchor line reaches: in a two-column control Word keeps column 1 wrapped below a margin-relative topAndBottom picture over column 1 while the anchor paragraph moves into column 2. Windows Word 16.0.20625 (mode 15) agrees where a continuous section starts below other text on the page: the text of every column and section the drawing stands over wraps, above the section of its anchor too (4 controls with wrapSquare shapes in the second column, balanced and not, and 2 over the section above). positionH relative to the margin, leftMargin or rightMargin then counts from the side margins of the section the page opens with, not of the section that holds the anchor, whatever positionV is relative to (18 controls with a left margin larger and smaller than the one above, offset and right-aligned, positionV relative to the margin, page, topMargin, paragraph and line; leftMargin starts at the page edge either way; insideMargin and outsideMargin are taken with them). A width relative to the margin (wp14:sizeRelH) counts from the anchor\'s own section all the same (4 controls). A floating table counts from its own section (word-page-table-page-registration). Register such drawings where the page opens. One placed from a column takes the column of its anchor\'s section (9 controls) and is registered where its section region opens on the page. Vertical sections, and sections with other top or bottom margins on one page, are unmeasured and keep the margins of their own section and that place too. Known to differ: with positionV relative to the paragraph, Word moves a wrapped drawing that rightMargin places past the page edge back onto the page; with positionV relative to the margin it does not.',
});

export const WORD_PAGE_TABLE_PAGE_REGISTRATION = defineCompatibilityRule({
  id: 'word-page-table-page-registration',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'page-table-columns',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A floating table (§17.4.57) whose horizontal place is that of the page or its margins is an exclusion of its page: the text of every column it stands over wraps, whichever column holds its anchor. Measured in 40 two-column controls with horzAnchor margin or page and vertAnchor margin or page: columns balanced before a continuous section, columns ended by a next-page section or the document, a full page before a balanced one, a section that starts in the middle of the page, and a table over column 2 with its anchor in column 1; compatibility modes 12, 14 and 15. The table belongs to the page on which the text before it ends when that page is laid out around the table, also when the paragraph after it then opens the next page. Where that text would not end there, the table goes to the next page for good, and this page is laid out without it. Of two tables the earlier one is settled first. Measured in 20 two-column controls with 774 to 830 words before a table of 72pt, on a page for 831 words without the table and about 810 around it, balanced and not, modes 14 and 15, three of them with two tables. The margins are those of the section that holds the anchor, also where the page starts with another (8 controls, mode 15). With horzAnchor text (16 controls) the table stands over the column that holds its anchor, so it is registered in that column only. With vertAnchor text and horzAnchor margin or page the other columns, and the text of a section above, wrap as well, and the table keeps the place found before they do, although its anchor then moves; where the paragraph after the table, its anchor, no longer starts on the page, both go to the next page, and this one is laid out without the table. Where a page or column break comes first after the table, it stays, and the other columns wrap, as long as the text before it still ends on the page around it; otherwise it goes to the next page, and the break follows there. In the column of the anchor word-text-table-earlier-line-push holds. Columns above the section of the table are balanced before the table is placed, and again around it. In balanced columns of its own section the table has the place its anchor has there in mode 15; before mode 15 a table that stands over earlier text before the balance keeps that place. An anchor that paints nothing counts like any other. Measured in 86 controls, 27 of them for that break and 30 for anchors that paint little or nothing, in modes 12, 14 and 15: columns balanced and not, offsets of -325pt to 30pt, a table over the second column, two tables, a section above of one column, and 780 to 832 words before the anchor on a page for about 810 around the table. 64 follow; of the other 22, 17 differ in the line of a section mark, the balance above such a mark, a deleted or hidden mark, a note or the text of a drawing. Known to differ: with 792 words Word moves the table on, where two lines of the anchor paragraph would still stand on the page; two controls with an empty section mark below balanced columns divide one line differently, with and without the wrapping; and beside two tables authored wider than their column Word does not wrap the next column. Vertical sections are unmeasured.',
});

export const WORD_ZERO_RELATIVE_SIZE_EXTENT_FALLBACK = defineCompatibilityRule({
  id: 'word-zero-relative-size',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/layout/anchor-frame.test.ts#uses wp:extent when Word does not support an exact-zero relative size',
  },
  description: 'Word 2010 accepts only positive wp14:pctWidth and wp14:pctHeight values under [MS-ODRAWXML] notes 125/126. Preserve an authored zero as acquisition evidence while resolving the object from wp:extent. Classification: Microsoft-note derived ([MS-ODRAWXML] notes 125/126). [MS-ODRAWXML] is not in the Microsoft evidence catalog yet, so the evidence stays a regression test.',
});

/** Evidence: Windows Word 16.0.20527 PDF exports of 40 synthetic controls
 * (A4 portrait, margins top 90 / right 36 / bottom 60 / left 50 pt; 200 x 60
 * pt objects with effectExtent l 1.5 / t 9 / r 9.75 / b 1.5 pt, or 40 x 20 pt
 * objects with l 12 / t 18 / r 3 / b 6 pt for percentages). Edges read from
 * the PDF vector paths and image placements, all within 0.05 pt of the rule:
 * - align: margin- and page-relative left/top, right/bottom and center;
 *   inside/outside on odd and even pages with and without mirrorMargins (the
 *   mirrored even page swaps the margins, the alignment keeps its parity);
 *   a tbRl section (the same physical margins as a horizontal section);
 *   effectExtent l -6 / t -3 / r -9 / b -12 and l -6 / t 9 / r 9.75 / b -3;
 *   wrapSquare and wrapTopAndBottom, whose text wraps at the widened box plus
 *   the wrap distances; pictures and wpg groups; an object without effects
 *   (the authored values apply);
 * - page-relative vertical inside/outside: the widened box starts half the
 *   header distance below the page top or ends half the footer distance above
 *   the page bottom (header/footer 36/36 and 50/25 pt, docGrid pitch 15 and
 *   18 pt and none, zero and non-zero effect extents); page-relative top and
 *   bottom and margin-relative inside/outside take no inset;
 * - header 50 / footer 25 pt: the page band on even pages (the
 *   inset follows the edge parity selects) with and without mirrorMargins,
 *   and in a tbRl section; vertical inside/outside against topMargin and
 *   insideMargin (the top band on an odd page), bottomMargin and outsideMargin
 *   (the bottom band) and line take no inset; against paragraph both hold the
 *   paragraph top; -10 % of the margin and 25/50 % in a tbRl section follow
 *   the percentage rule;
 * - pctPos: 0 places the bare extent; 1, 25, 50 and 75 % of the margin and
 *   25 and 50 % of the page add the left/top effect extent to the percentage
 *   position, also for negative effect extents;
 * - posOffset 0 places the bare extent. */
export const WORD_ALIGN_INCLUDES_EFFECT_EXTENT = defineCompatibilityRule({
  id: 'word-align-includes-effect-extent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'anchor-align-effect-extent',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §20.4.2.6 defines wp:effectExtent as the extra extent added to each edge of a drawing object to compensate for its effects; §20.4.3.1 wp:align and the wp14 percentage offsets do not say which box they place. Word aligns the extent widened by the authored, signed effect extent: leading alignment (left, top, and inside/outside where page parity makes them leading) puts the extent at the reference start plus the left/top effect extent, trailing alignment puts the extent end at the reference end minus the right/bottom effect extent, and center centres the widened box. For a page-relative vertical inside/outside alignment the reference band is the page shortened by half the header distance at the top and half the footer distance at the bottom. A paragraph-relative vertical inside or outside alignment holds the paragraph top. A non-zero wp14 pctPosHOffset/pctPosVOffset places the extent at the percentage position plus the left/top effect extent; a zero percentage and posOffset place the bare extent. Measured for shapes, pictures and groups, margin- and page-relative references, odd and even pages with and without mirrorMargins, horizontal and tbRl sections, negative and mixed-sign effect extents, and square and topAndBottom wrapping. Also measured: unequal header and footer distances on even pages, the page band in a tbRl section, vertical inside/outside against the margin bands and line (no inset), and a negative percentage.',
});

/** Origin of the extent on one axis when its effect-widened box is aligned
 * (governed by {@link WORD_ALIGN_INCLUDES_EFFECT_EXTENT}). */
export function wordAlignedAnchorOriginPt(
  placement: 'leading' | 'center' | 'trailing',
  baseStartPt: number,
  baseEndPt: number,
  sizePt: number,
  leadingEffectPt: number,
  trailingEffectPt: number,
): number {
  if (placement === 'leading') return baseStartPt + leadingEffectPt;
  if (placement === 'trailing') return baseEndPt - trailingEffectPt - sizePt;
  const boxPt = leadingEffectPt + sizePt + trailingEffectPt;
  return baseStartPt + (baseEndPt - baseStartPt - boxPt) / 2 + leadingEffectPt;
}

/** Origin of the extent on one axis for a wp14 percentage offset (governed by
 * {@link WORD_ALIGN_INCLUDES_EFFECT_EXTENT}). */
export function wordPercentAnchorOriginPt(
  baseStartPt: number,
  baseLengthPt: number,
  fraction: number,
  leadingEffectPt: number,
): number {
  if (fraction === 0) return baseStartPt;
  return baseStartPt + baseLengthPt * fraction + leadingEffectPt;
}

/** Paragraph-relative vertical inside and outside both hold the top edge
 * (governed by {@link WORD_ALIGN_INCLUDES_EFFECT_EXTENT}). */
export function wordParagraphInsideOutsideLeads(
  axis: 'horizontal' | 'vertical',
  relativeFrom: string,
  value: string,
): boolean {
  return axis === 'vertical' && relativeFrom === 'paragraph'
    && (value === 'inside' || value === 'outside');
}

/** Insets of the page band that page-relative vertical inside/outside align
 * against (governed by {@link WORD_ALIGN_INCLUDES_EFFECT_EXTENT}). */
export function wordPageBandAlignInsetsPt(
  distances: Readonly<{ headerPt: number; footerPt: number }>,
): { leadingPt: number; trailingPt: number } {
  return { leadingPt: distances.headerPt / 2, trailingPt: distances.footerPt / 2 };
}

export const WORD_VERTICAL_SECTION_PHYSICAL_DRAWING_LAYER = defineCompatibilityRule({
  id: 'word-vertical-section-physical-drawing-layer',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/anchor-vertical-physical.test.ts#lands an upright-section anchor at the recorded physical centroid',
  },
  description: 'Resolve anchored drawings in an upright vertical section against the physical page frame independently of the rotated text-flow coordinate space. Evidence (observed Office behaviour): Word output adjudicated in issue #988 (batch 3, item 2) and PR #999; origin PR #770. The page and margin references are the physical page box and its authored w:pgMar margins (context.ts uprightPhysicalPageFrames, the exact inverse of the logical section mapping for every vertical direction): in a Word 16 (Windows) PDF of an A4 tbRl section with 54 pt left/right and 72 pt top/bottom margins, margin-relative drawings (align left with a posOffset positionV; posOffset positionH and positionV) resolved from the physical margin origin x = 54, y = 72 (regression test packages/docx/src/anchor-vertical-margin-frame.test.ts). Column, character, paragraph and line references are covered by word-vertical-section-flow-anchor-frames.',
});

export const WORD_VERTICAL_SECTION_FLOW_ANCHOR_FRAMES = defineCompatibilityRule({
  id: 'word-vertical-section-flow-anchor-frames',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/anchor-vertical-margin-frame.test.ts#places tbLrV flow anchors where Word does',
  },
  description: 'Physical reference frames of the flow-owned anchor references in a vertical section (anchor-line-reference.ts verticalSectionReferenceFrames), measured in Word 16 (Windows) PDFs of synthetic A4 controls with T90/R36/B60/L50 pt margins and an 18 pt line grid, in tbRl, btLr and tbLrV: positionH column starts at the physical image of the anchor paragraph block-start edge (the right edge of its first line strip in tbRl/btLr, independent of the anchor line or column band) with positive offsets moving right, and align left/center/right place the object within that edge and the physical right edge of the column box; positionH character holds the object against the physical left edge of the anchor line, its right edge there when lines progress leftward (tbRl/btLr, offsets 0/+30/-30, any anchor position along the line) and its left edge there when they progress rightward (tbLrV, offset 0); positionV paragraph starts at the column physical top (offsets 0/+20/-10, independent of the anchor position); positionV line starts at the start of the character before the anchor, or the line start when none precedes it (10.5 and 21 pt text, offsets 0/+20). btLr matches tbRl. Unmeasured: align against character, paragraph and line, tbLrV column alignment, tbRlV, bottomToTop section flows, indented or spaced paragraphs, and layoutInCell anchors of vertical cells, which use the physical image of the cell box.',
});

export const WORD_PAGE_LEVEL_FLOAT_PRESCAN = defineCompatibilityRule({
  id: 'word-page-level-float-prescan',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/page-anchor-prescan.test.ts#pre-scan REGISTERS a page-level (relativeFrom="margin") wrap float on an earlier-scanned paragraph',
  },
  description: 'A wrapping drawing whose vertical reference is page-level participates from page start so source-earlier paragraphs on that page see its exclusion. Evidence (observed Office behaviour): Word PDF of a corpus document in PR #554; no synthetic control yet.',
});

export const WORD_PARAGRAPH_ANCHOR_PRE_SPACING_ORIGIN = defineCompatibilityRule({
  id: 'word-paragraph-anchor-pre-spacing-origin',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/anchor-paragraph-spacebefore.test.ts#anchors a wrapSquare paragraph float at the pre-spaceBefore paragraph top',
  },
  description: 'Resolve a paragraph-relative anchored drawing from the paragraph top before applying the paragraph spaceBefore contribution. Classification: normative, ECMA-376 §20.4.3.5 ST_RelFromV paragraph (offset from the paragraph that contains the anchor); Word comparison in PR #582.',
});

export const WORD_VERTICAL_SECTION_PHYSICAL_HEADER_FOOTER = defineCompatibilityRule({
  id: 'word-vertical-section-physical-header-footer',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/vertical-header-footer.test.ts#recovers the physical page box + margins from the logical (swapped) section',
  },
  description: 'Paint a vertical section header and footer in the unrotated physical page frame rather than rotating them with the body text flow. Evidence (observed Office behaviour): Word output adjudicated in issue #988 (item 3) and PR #996.',
});

export const WORD_FRAME_AUTO_WRAP_AROUND = defineCompatibilityRule({
  id: 'word-frame-auto-wrap-around',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/frame-geometry.test.ts#wrap="around" and "auto" → square float (auto ≡ around in Word)',
  },
  description: 'Resolve an authored frame wrap value of auto through the same square side-wrap path as around. Library policy, no Office measurement: ST_Wrap auto is application-defined (ECMA-376 §17.18.104), so it shares the around path (PR #520) until a Word control exists.',
});

export const WORD_LOWER_LAYER_SAME_PARAGRAPH_ANCHOR_COMPOSITION = defineCompatibilityRule({
  id: 'word-lower-layer-same-paragraph-anchor-composition',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'lower-layer-same-paragraph-anchor-composition',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'Word preserves a source-later, lower-z, page-owned drawing at its authored position when it belongs to the same anchor paragraph as already composed higher layers. This is a Word-observed compatibility override to ECMA-376 §20.4.2.3, not a normative OOXML rule.',
});

export const WORD_TEXTBOX_VISIBLE_ANCHOR_EXTENT = defineCompatibilityRule({
  id: 'word-textbox-visible-anchor-extent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'textbox-visible-anchor-extent',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'For DrawingML middle and bottom text anchoring, derive the positioned extent through the last visible retained block while preserving structural trailing empty paragraphs and terminal paragraph spacing in the complete story.',
});

export const WORD_STORY_ANCHOR_INLINE = defineCompatibilityRule({
  id: 'word-story-anchor-inline',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'story-anchor-inline',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §20.4.2.3 positions a wp:anchor drawing on the page. Inside a text box story (w:txbxContent of a wps:txbx or a VML v:textbox) and inside a footnote or endnote story, Word instead lays the anchored drawing out inline at its run, like a wp:inline of the same wp:extent: its positionH/positionV offsets (column, paragraph or page relative), wrap mode (none, square, topAndBottom, tight) and behindDoc layer are ignored, the line grows to the object height, and the following text starts after the object. Evidence: Windows Word 16.0.20625 PDF exports of a 40x20pt picture (wrapNone, wrapSquare, wrapTopAndBottom, wrapTight, behindDoc, page-relative square) and a 60x30pt chart anchored 300pt from the column, each inside a DrawingML text box, a VML text box, a footnote and an endnote (28 controls). Word does not open documents with WordprocessingShape or WordprocessingGroup drawings in these stories (6 note and 4 text box controls), so no Office reference exists for them; they take the same inline route. VML shapes in these stories (w:pict) keep their own floating placement and are outside this rule.',
});

export const WORD_STORY_VML_PAGE_POSITION = defineCompatibilityRule({
  id: 'word-story-vml-page-position',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'story-vml-page-position',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 Part 4 §19.1.2.19 positions an absolute VML shape against its mso-position-horizontal-relative / mso-position-vertical-relative frames. Inside a text box story (w:txbxContent of a wps:txbx or a VML v:textbox) and inside a footnote or endnote story, Word ignores those frames and places the shape at its margin-left / margin-top offsets from the page origin: the text box position, the host paragraph, the story position and the left margin do not move it. In a text box story a shape whose vertical frame is text or line and which wraps text (square, tight, through, topAndBottom) is held at or below the top page margin; margin- or page-relative and wrapNone shapes are not. Evidence: Windows Word 16.0.20625 PDF exports of a 40x20pt VML rect and VML pictures in DrawingML and VML text boxes (61 controls: margin-left 200/300, margin-top -20 to 100, every horizontal and vertical frame, every wrap type, text box offsets, host paragraph and story positions, top margins 36/72pt, left margins 72/144pt) and in footnotes and endnotes (24 controls with the same factors, none held at the margin). An alignment (mso-position-horizontal left/center/right/inside/outside, mso-position-vertical top/center/bottom) or a percentage position (mso-left-percent/mso-top-percent) instead keeps its authored frame: margin or page, the column for a horizontal text frame, while a vertical alignment against the text frame places the shape at the page top; inside and outside align as left and right on an odd page. For a note shape (word-note-vml-host-paragraph) the vertical margin frame ends at the top of the note area of its page (a bottom-aligned shape sits on the separator band). A shape in a table of the story is placed the same way (the cell is not its frame), and a rotated box does not rotate it. Alignment evidence: 44 further controls with margin-left 300pt and margin-top 50pt, in a DrawingML text box and in a footnote: each horizontal alignment against margin and page, each vertical alignment against margin and page, mso-left-percent 500 and mso-top-percent 200 against margin and page, and horizontal center and vertical bottom against the text frame.',
});

export const WORD_NOTE_VML_HOST_PARAGRAPH = defineCompatibilityRule({
  id: 'word-note-vml-host-paragraph',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'note-vml-host-paragraph',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 Part 4 §19.1.2.19 anchors an absolutely positioned VML shape at the run that holds it. Word does not keep such a shape in a footnote or endnote: it takes every absolutely positioned VML shape, picture or group out of the notes and hosts them in one empty paragraph in the Normal style that it appends to the end of the main story, so the body ends one Normal paragraph later (endnotes start one Normal line plus its spacing lower) and the shapes are tagged after that paragraph. Body text after the reference does not move; the paragraph takes neither the note paragraph nor the reference paragraph formatting; two shapes in one note or in two notes share the one paragraph; an inline VML picture stays in its note. A note the main story does not reference is not laid out and gives up no shape (library policy). Evidence: Windows Word 16.0.20625 PDF exports and their tagged structure trees, 20 controls (footnotes and endnotes: text after the reference paragraph, two shapes in one note, two notes with one shape each, a 20pt note paragraph with 12pt after, Normal with 12pt after, a 20pt reference paragraph, an absolute and an inline VML picture, a VML group), with the 22 VML-rect note controls of the story position rule.',
});

export const WORD_OVERLAPPING_LAYOUT_IN_CELL_OVERLAY = defineCompatibilityRule({
  id: 'word-overlapping-layout-in-cell-overlay',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/table-cell-anchor-reflow.test.ts#does not grow an automatic row for an overlapping layoutInCell wrapNone object',
  },
  description: 'Word leaves an overlap-permitted, non-wrapping layoutInCell drawing as an overlay instead of growing its automatic table row. This is an Office compatibility exception to the general resize behavior in ECMA-376 §20.4.2.3 layoutInCell; non-overlap drawings retain normative cell containment. Library policy, no Office measurement: keeps an overlap-permitted, non-wrapping layoutInCell object from growing its row (PR #1141); the Office controls in that PR covered other features.',
});

/** Compatibility projection governed by
 * {@link WORD_OVERLAPPING_LAYOUT_IN_CELL_OVERLAY}. */
export function wordLayoutInCellOwnsRowContainment(
  allowOverlap: boolean,
  wrapKind: 'none' | 'square' | 'tight' | 'through' | 'topAndBottom',
): boolean {
  return !allowOverlap || wrapKind !== 'none';
}

export const WORD_LAYOUT_IN_CELL_REFERENCE_BOX = defineCompatibilityRule({
  id: 'word-layout-in-cell-reference-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-043-floating-placement',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows and macOS',
  },
  description: 'ECMA-376 §20.4.2.3 layoutInCell positions the object relative to the cell, which is resized as needed; §20.4.3.1/§20.4.3.2 alignment and offsets keep their meaning against that box. In a horizontal section the page and margin references (positionH and positionV, align, offset and percentage) of a DrawingML wp:anchor with layoutInCell are therefore the cell content box (a VML shape, whose o:allowincell defaults to true, was not measured and keeps the frames it had before this rule): horizontally the cell content width, vertically from the cell content top with the row minimum (word-at-least-row-height-cell-margins) less the cell top and bottom margins (0 for an automatic row), grown to the object extent plus its effect extent when the object is taller; four cells have no cell box and keep the page and margin frames they had before this rule: a cell of an exact row, whose content height also leaves out the collapsed rules that are resolved only once the rows are laid out together (word-collapsed-border-row-track-footprint) and so is not known while the cell anchors are resolved, a cell of a table with cell spacing (§17.4.43-§17.4.45), whose content height also leaves out spacing insets resolved from the rows of each laid-out fragment, a vertically merged cell, whose height spans rows, and a rotated cell (§17.4.72); an overlay (wrapNone, allowOverlap) aligned in the box is placed from the cell content top, so neither a centered or bottom cell vAlign (§17.4.84) nor paragraph spacing (§17.3.1.33) or the paragraphs before its anchor, which move its paragraph, move it, and its text box story, its paint and its index entry take that one origin, while an object the row contains or that wraps text stays with its paragraph; page admission measures the overlay from the same origin; in a row split across pages no fragment has the content top and authored height of the whole cell, so in every fragment of such a row the overlay keeps the frames it had before this rule and travels with its paragraph; The object size, including a wp14 size relative to the page or margin, is resolved once against the frames before the cell box replaces them and is not resolved again against the box. Page-relative inside and outside alignment does not apply the page band insets (wordPageBandAlignInsetsPt, word-align-includes-effect-extent) in the cell box. positionH column is the cell content width as well. Because page and margin are the same box, the margin-edge references (leftMargin, rightMargin, topMargin, bottomMargin, anchor-frame.ts marginEdgeBase) are empty bands at the cell box edges, and inside/outside alignment against them stays the alignment of §20.4.3.1 within the cell box. Evidence: Windows and Mac Word 16 PDFs of the docx-043 specimen (section B: a 48 pt square-wrapped shape, positionH margin align right, positionV margin align bottom, in an automatic three-line one-cell row): the shape sits at the cell top and right edge and the row grows from 36 pt to 48 pt, which this box reproduces (the 48 pt box makes top, center and bottom coincide). Library reading, unmeasured: the cell text height is not part of the box, because it is not known while the cell anchors are resolved, so an object shorter than the text of an automatic row aligns as if the cell were as tall as the object; alignment against an at-least row height, percentage positions, the margin-edge references, vertical sections (which keep the cell image of verticalSectionReferenceFrames), merged cells and the independence of an overlay from the cell vAlign and from the place of its paragraph in the cell.',
});

export const WORD_MODE15_LAYOUT_IN_CELL_ALWAYS = defineCompatibilityRule({
  id: 'word-mode15-layout-in-cell-always',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-anchor-layout-in-cell-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §20.4.2.3 places a drawing with layoutInCell off from the page, not from the table cell that holds its anchor. In compatibility mode 15 Word lays it out as if layoutInCell were on: the cell is the reference box and the row grows for it. Evidence: Windows Word PDF exports of 18 pairs of documents that differ in layoutInCell alone, in mode 15 all alike: shapes with square, top and bottom and no wrapping, with allowOverlap off, with offsets from the margin, page, column and paragraph, right aligned, left of and above the cell; pictures with and without wrapping; a VML shape with o:allowincell off; rows of automatic, exact and least height; a drawing in a later paragraph; a drawing wider than its cell. In a further control four rows with such pictures at a page end go to the next page whole in mode 15, and are divided in modes 12 and 14. Before mode 15 the two differ in every pair (18 in mode 14, 6 in mode 12), so the attribute holds there. The width that a wrapping picture asks of an AutoFit column does depend on the attribute in every mode (word-autofit-wrapping-picture-width). Rotated cells are unmeasured and keep the authored attribute.',
});

/** WORD_MODE15_LAYOUT_IN_CELL_ALWAYS: the behavior of an anchor in a table
 * cell. */
export function wordCellAnchorBehavior<Behavior extends Readonly<{ layoutInCell: boolean | null }>>(
  authored: Behavior,
  compat: Pick<DocxCompatProfile, 'cellAnchorsAlwaysInCell'>,
  inUprightCell: boolean,
): Behavior {
  return inUprightCell && compat.cellAnchorsAlwaysInCell && authored.layoutInCell === false
    ? { ...authored, layoutInCell: true } : authored;
}

export const WORD_ROTATED_CELL_FLOATING_PICTURE = defineCompatibilityRule({
  id: 'word-rotated-cell-floating-picture',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rotated-cell-floating-picture-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A floating DrawingML picture with layoutInCell on in a tbRl or btLr cell stays upright, and its §20.4.3 offsets keep their directions on the page (x to the right, y down). They start at the corner where the text of the anchor paragraph starts: in a btLr cell the left edge of its first line and the bottom of the cell, in a tbRl cell the right edge of its first line and the top of the cell. Column, character, margin and page references share that horizontal origin, and left, centre and right put the picture right of, across and left of it; margin and page references put the vertical origin at the top of the cell, for every alignment too, and a line reference in a btLr cell starts one picture height above the bottom. A picture that wraps text does not pass the edge where the lines start (left for btLr, right for tbRl), nor the top of a tbRl cell. In a row of exact height, and in compatibility mode 15 in every row, it passes neither the top nor the bottom of the cell; a picture higher than the cell shows its upper part there, but in a btLr cell of mode 15 its lower part. In mode 15 it is cut at the cell edges; before mode 15 only a picture higher than its row of exact height is. A picture without wrapping moves freely and is never cut. Text wraps around the picture where it stands. Evidence: Windows Word 16.0.20625 PDF exports of self-authored tables with a 100pt by 150pt cell (Calibri 11pt), 87 cells for each direction in modes 14 and 15: 40 by 30pt and 30 by 60pt pictures; no, square, tight and top and bottom wrapping; offsets of -100pt to 200pt; every named reference and alignment; one line before the anchor paragraph (the picture moves by that line of 13.8pt); vAlign center (the picture moves with the text); centred and indented anchor paragraphs (no effect); and 150 cells in each of the modes 12, 14 and 15 with a picture whose colours are its coordinates, so that the painted part shows: rows of exactly 20 and 50pt and of at least 20 and 50pt, columns of 25 and 100pt, both picture sizes, offsets of -40 to 100pt, btLr, tbRl and tbRlV cells (which stand like tbRl cells). Not followed: before mode 15 such a picture is cut above and below only and may reach past the sides of the cell, here it is cut there too (2 of 150 cells in modes 12 and 14); in a tbRl cell a character reference starts further left, by the picture width in mode 14 and by one line more in mode 15, and Word shows no picture with a margin or page reference for the horizontal offset. Before mode 15 a picture below a btLr cell does not count for vAlign in Word, and in a tbRl cell a picture held at the right edge also pushes the text of the paragraph before it; neither is followed. layoutInCell off, VML pictures, groups, shapes and charts are outside this rule.',
});

/** WORD_ROTATED_CELL_FLOATING_PICTURE in a frame with the page's axes, whose
 * origin is the top of the cell and the edge where its lines start. */
export function wordRotatedCellPictureSpace(
  turn: UprightResourceOrientation,
  lineLengthPt: number,
): Pick<SectionRegionCoordinateSpace, 'logicalToPhysical' | 'physicalToLogical'> {
  return turn === 'upright-physical-counter-clockwise'
    ? {
        logicalToPhysical: { a: 0, b: -1, c: 1, d: 0, e: 0, f: lineLengthPt },
        physicalToLogical: { a: 0, b: 1, c: -1, d: 0, e: lineLengthPt, f: 0 },
      }
    : {
        logicalToPhysical: { a: 0, b: 1, c: -1, d: 0, e: 0, f: 0 },
        physicalToLogical: { a: 0, b: -1, c: 1, d: 0, e: 0, f: 0 },
      };
}

export function wordRotatedCellPictureFrames(
  turn: UprightResourceOrientation,
  lineLengthPt: number,
  paragraphTopPt: number,
  heightPt: number,
): AnchorReferenceFramesInput {
  const btLr = turn === 'upright-physical-counter-clockwise';
  const frame = (yPt: number, frameHeightPt = 0) =>
    ({ xPt: btLr ? paragraphTopPt : -paragraphTopPt, yPt, widthPt: 0, heightPt: frameHeightPt });
  const cell = frame(0, heightPt);
  const start = frame(btLr ? lineLengthPt : 0);
  return {
    page: cell, margin: cell, column: start, paragraph: start, character: start,
    line: frame(btLr ? lineLengthPt - heightPt : 0), pageParity: null, pageBandDistances: null,
  };
}

/** How far a wrapping picture at `rect` moves back into the cell, and whether
 * the cell cuts it. */
export function wordRotatedCellWrappingPicturePlacement(
  turn: UprightResourceOrientation,
  lineLengthPt: number,
  rect: LayoutRect,
  mode15: boolean,
  exactRow: boolean,
): Readonly<{ move: PointPt; cut: boolean }> {
  const btLr = turn === 'upright-physical-counter-clockwise';
  const xPt = btLr ? Math.max(0, rect.xPt) : Math.min(-rect.widthPt, rect.xPt);
  const lowestPt = lineLengthPt - rect.heightPt;
  let { yPt } = rect;
  if (btLr && mode15) yPt = Math.min(Math.max(0, yPt), lowestPt);
  else if (mode15 || exactRow) yPt = Math.max(0, Math.min(yPt, lowestPt));
  else if (!btLr) yPt = Math.max(0, yPt);
  return { move: { xPt: xPt - rect.xPt, yPt: yPt - rect.yPt }, cut: mode15 || (exactRow && lowestPt < 0) };
}

/** Compatibility projection governed by {@link WORD_LAYOUT_IN_CELL_REFERENCE_BOX}:
 * the height of the cell box a layoutInCell anchor positions against. */
export function wordLayoutInCellReferenceHeightPt(
  cellContentHeightPt: number,
  objectExtentPt: number,
): number {
  return Math.max(cellContentHeightPt, objectExtentPt);
}

function paragraphContributesTextBoxAnchorExtent(paragraph: ParagraphLayout): boolean {
  if (
    paragraph.shading
    || paragraph.borders.length > 0
    || paragraph.resources.length > 0
    || paragraph.drawings.length > 0
    || paragraph.textBoxes.length > 0
    || paragraph.lineNumbers?.some((line) => line.paintOps.length > 0)
  ) {
    return true;
  }
  return paragraph.lines.some((line) => line.placements.some((placement) => {
    if (placement.kind === 'text' || placement.kind === 'resource' || placement.kind === 'drawing') {
      return true;
    }
    return placement.kind === 'tab' && (placement.leaderGlyphs?.length ?? 0) > 0;
  }));
}

/** Compatibility projection governed by {@link WORD_TEXTBOX_VISIBLE_ANCHOR_EXTENT}. */
export function wordTextBoxVisibleAnchorExtentPt(story: StoryLayout): number {
  const startPt = story.flowBounds.yPt;
  let visibleEndPt: number | undefined;
  for (const block of story.blocks) {
    if (block.kind === 'table') {
      visibleEndPt = Math.max(
        visibleEndPt ?? startPt,
        block.flowBounds.yPt + block.advancePt,
      );
      continue;
    }
    if (block.kind !== 'paragraph' || !paragraphContributesTextBoxAnchorExtent(block)) continue;
    visibleEndPt = Math.max(
      visibleEndPt ?? startPt,
      block.flowBounds.yPt + Math.max(0, block.advancePt - block.spacing.afterPt),
    );
  }
  return visibleEndPt === undefined ? 0 : Math.max(0, visibleEndPt - startPt);
}

export const WORD_FRAME_ZERO_WIDTH_AUTOMATIC = defineCompatibilityRule({
  id: 'word-frame-zero-width-automatic',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/style-frame-cancel.test.ts#keeps the text of a w="0" frame on one line',
  },
  description: 'Size a paragraph frame (not a table cell-owner host) whose effective authored w is literally "0" to its content, as for an omitted w; another spelling that reads as 0 keeps the exact width. ECMA-376 §17.3.1.11 makes a present w exact, but Word for Mac 16.115.3 (#2618) and Word for Windows 16.0.20625 controls (#2626 C1-C6) keep the text of every w="0" frame on its lines. The authored 0 stays on the FramePr, so adjacent frames keep separate §17.3.1.11 identities.',
});

/** The parser's private fact that the effective raw w is literally "0". */
type ZeroWidthFact = Readonly<{ __wAutomatic?: boolean }>;

/** The authored paragraph-frame width in points, or `undefined` for automatic width. */
export function wordFrameAuthoredWidthPt(frame: Readonly<{ w?: number }>): number | undefined {
  return (frame as ZeroWidthFact).__wAutomatic === true ? undefined : frame.w;
}

/**
 * The paragraph frame as its geometry reads it: an authored w="0" becomes
 * an omitted w. Only paragraph-frame placement uses this; a table cell-owner
 * host keeps its exact authored width, and frame identity keeps the 0.
 */
export function wordParagraphFrameGeometry(frame: FramePr): Omit<FramePr, 'w'> & { readonly w?: number } {
  if ((frame as FramePr & ZeroWidthFact).__wAutomatic !== true) return frame;
  const { w: _zero, ...automatic } = frame;
  return automatic;
}

export function wordZeroRelativeSizeUsesExtent(fraction: number): boolean {
  return fraction === 0;
}

export function wordPageLevelAnchorY(
  relativeFrom: string | null | undefined,
  paragraphRelativeFallback: boolean,
): boolean {
  if (relativeFrom == null) return !paragraphRelativeFallback;
  return relativeFrom !== 'paragraph'
    && relativeFrom !== 'line'
    && relativeFrom !== 'character';
}

export function wordPreservesLowerLayerSameParagraphComposition(
  movingOwnership: 'page' | 'host',
  movingRelativeHeight: number | null,
  blockerRelativeHeight: number | undefined,
): boolean {
  return movingOwnership === 'page'
    && movingRelativeHeight !== null
    && blockerRelativeHeight !== undefined
    && movingRelativeHeight < blockerRelativeHeight;
}


/** Evidence: issue #1623 Word controls (compatibility modes 14 and 15; column,
 * margin and page-sized references; tight and square wrap; empty and text
 * anchor paragraphs; free gaps left, right and on both sides; paragraph
 * indents, first-line and hanging indents and centred anchor paragraphs). */
export const WORD_MODE14_COLUMN_LINE_START_ORIGIN = defineCompatibilityRule({
  id: 'word-mode14-column-line-start-origin',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cross-paragraph-float-overlap',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'In compatibility mode 14 a positionH posOffset relative to the column is measured from the left edge of the first free gap of the anchor paragraph first-line band (at the paragraph content start, before any float pushes the line down), around the floats of other paragraphs only; paragraph indents and alignment do not move it. The resolved position is kept when the line later moves. Mode 15 measures from the column edge. Alignment and percentage offsets, and modes below 14, are unmeasured and keep the column edge. Windows Word 16.0 build 16.0.20430 retest: Both platforms place the single picture at x=79.05pt, y=288pt, with identical source line partitions. There is no earlier wrapping float in these selected controls. Column edge and first-free-gap origin coincide, so the pair tests an unobstructed counterexample only and cannot validate the mode-14 displaced-origin branch. Keep the original Mac rule.',
});

export const WORD_TIGHT_WRAP_BOTTOM_EDGE = defineCompatibilityRule({
  id: 'word-tight-wrap-bottom-edge',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cross-paragraph-float-overlap',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'A line whose top lies exactly on the bottom edge of a wrapTight polygon still wraps around that edge (modes 14 and 15); a square object and a line whose bottom touches a polygon top do not.',
});

export const WORD_TIGHT_WRAP_LINE_STEP_ADVANCE = defineCompatibilityRule({
  id: 'word-tight-wrap-line-step-advance',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cross-paragraph-float-overlap',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'When no gap beside a wrapTight polygon can hold a line, Word moves the line down by its own height and tries again (modes 14 and 15) instead of jumping to the polygon bottom as it does for square wrap.',
});

/** Issue #2054 controls (blk-0898-floats-thru-mode{none,14,15}, Windows Word
 * 16.0.20527, Courier New 12, single spacing): a full-width through shape
 * whose wrap polygon has a notch open at the top, with a left wall slanting by
 * 0.5, 1, 2 or 4 pt per pt of depth and a right wall past or inside the band
 * edge (a 120 pt trailing indent), the first unit 14.4 or 108 pt. */
export const WORD_THROUGH_WRAP_LINE_STEP_ADVANCE = defineCompatibilityRule({
  id: 'word-through-wrap-line-step-advance',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-floats-thru',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A line beside a wrapThrough polygon steps down by its own line height like a wrapTight one (WORD_TIGHT_WRAP_LINE_STEP_ADVANCE): every first line of the 12 sloped-notch controls in mode 15 sits on the line grid (13.59 or 27.19 pt below the paragraph top), not at the continuous depth where the opening first holds its unit (5.1 to 20.4 pt). Each window is the free interval over the whole line band (the slanted wall read at the band top: line starts within 0.15 pt), clipped to the trailing indent: an opening whose right wall lies past the band edge is admitted by its clipped width. A line that no notch window holds also steps (a rectangular through notch 10 pt too narrow and a wrapTight copy of the notch place the line at 81.5 pt below the 80 pt shape bottom, not on it), and a wrapTight polygon does not enter the notch open at its top. Modes unset and 14 agree wherever the paragraph is the first on its page; there a paragraph further down its page sets its text below its own shape (at 80 pt, or further down), a separate pre-15 anchor-paragraph behaviour these controls do not explain, which the renderer does not reproduce.',
});

/** Only mode 15 has matched line-step evidence for through-wrap paragraphs
 * throughout a page. Pre-15 later paragraphs remain unexplained by these
 * controls; preserve their prior continuous search rather than applying the
 * mode-15 inference to them (WORD_THROUGH_WRAP_LINE_STEP_ADVANCE).
 * Gate: DocxCompatProfile.throughWrapStepsLines. */

/** ECMA-376 §§20.4.2.11, 20.4.2.17, 20.4.2.19 and 20.4.2.20 define
 * positioning and wrapping; this host-line decision records Office observation,
 * not a normative rule for resolving a self-moving line reference.
 * Issue #1805: 40 synthetic controls, Windows Word COM probes (2026-10-16).
 * Full-width, first-line anchors with line/paragraph positionV references,
 * 14pt exact lines, 28pt objects, offsets 7/18pt and 0/12pt vertical distances
 * distinguish unpadded overlap, padding-only overlap and no overlap.
 * TopAndBottom/square modes 14/15 move host caret Y from 72pt to 118.7/130.2pt
 * (nominal padded bottoms 119/130pt); tight mode 15 moves it to 127.9/141.7pt.
 * These support host-line wrapping, not exact line-top/padded-bottom equality:
 * COM Information(6) is caret Y, and painted object bounds were not measured.
 * Tight mode 14 retains 72pt for padding-only overlap in both reference frames,
 * consistent with WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP below. A topAndBottom
 * exact-touch control retains 72pt. A narrow square side-wrap probe cannot
 * distinguish exemption by Y alone; later/empty hosts lack matched controls.
 * Those cases, other modes and exact painted geometry remain outside this claim.
 * Behavioral regression: table-cell-anchor-reflow.test.ts, suite
 * 'line-relative anchor reference acquisition', test 'converges with $name'. */
export const WORD_LINE_ANCHOR_HOST_LINE_WRAPS = defineCompatibilityRule({
  id: 'word-line-anchor-host-line-wraps',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'line-anchor-host-line-wrap-1805',
    application: 'Microsoft Word',
    version: '16.0.20430.20146',
    platform: 'Windows 11 ARM64',
  },
  description: 'After acquiring an anchored drawing reference without its own exclusion, keep that exclusion active on its host line. Windows Word controls support this for full-width wrapTopAndBottom and wrapSquare in compatibility modes 14/15 and wrapTight in mode 15, with line-relative and paragraph-relative first-line anchors and both unpadded and padding-only overlap. The existing mode-14 tight anchor-line exemption remains separate. This records host-wrap participation, not an exact painted-coordinate rule or an extension to unmeasured modes and host profiles.',
});

export const WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP = defineCompatibilityRule({
  id: 'word-mode14-tight-anchor-line-rewrap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cross-paragraph-float-overlap',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'In compatibility mode 14 the line holding a wrapTight anchor is first laid out without that object; it is laid out again around the object (with distL/distR) only when the unpadded polygon intersects the line content, an empty paragraph mark counting as one paragraph-mark em. Mode 15, unmeasured modes below 14 and square wrap always wrap the anchor line.',
});

export const WORD_LATER_ANCHOR_EARLIER_LINE_WRAP = defineCompatibilityRule({
  id: 'word-later-anchor-earlier-line-wrap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cross-paragraph-float-overlap',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'A paragraph-relative wrapping drawing also wraps the lines of earlier paragraphs on its page that it overlaps (modes 14 and 15, tight and square). The drawing keeps the position resolved when its anchor paragraph was first laid out; the earlier lines move, not the drawing. The text of an earlier column, or of a section above, that it stands over wraps too. That is not measured for such a drawing: it follows from what Word does around a drawing placed from the page and a floating table placed from its anchor paragraph (word-page-anchor-region-registration, word-page-table-page-registration). The drawing is then registered where the text of the page starts. Limit of the library: a drawing too tall for the foot of its column, which moves to the next column with its anchor line (word-host-float-bottom-margin-deferral), is not registered over the column it left, whose text runs under it. Vertical sections keep it in the column of its anchor.',
});

export const WORD_SPACE_BEFORE_BELOW_FLOAT = defineCompatibilityRule({
  id: 'word-space-before-below-float',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2454-never-table-frame',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.33 gives a paragraph its space before and §17.4.57, §17.3.1.11 and §20.4.2.20 move its text past a float, without saying whether the space is taken above or below the float. Word (compatibility modes 11, 12, 14 and 15, and a document that states none) moves the paragraph as a whole: when its first line cannot stay beside or above a float, the space before is taken again below the float. Evidence: issue #2454 Windows controls whose caption (12pt before) stands 12pt below the full-width floating table (modes 14 and 15), notBeside frame or table above a frame that moved it, while an anchor paragraph without space before stands directly at the edge; the public specimen docx-027 (a wrapTopAndBottom group at the top of its own paragraph, 12pt before, Word for Windows and for Mac); a Windows control of a wrapTopAndBottom shape in the paragraph itself and in the paragraph above, and of a text-anchored table above, each with 0, 12 and 24pt before, whose PDFs in modes 11, 12 and 15 and without a mode have every line at the same place, the space before below the float; and a document with 3pt before below two floating tables. A float that ends inside the space before, without reaching the first line, and the other compatibility modes are unmeasured and keep their placement.',
});

export const WORD_MODE14_TIGHT_ANCHOR_TOP_TOUCH = defineCompatibilityRule({
  id: 'word-mode14-tight-anchor-top-touch',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cross-paragraph-float-overlap',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'In compatibility mode 14, when the first line of the anchor paragraph of a wrapTight drawing cannot be placed at its start position, an earlier line whose bottom lies exactly on the polygon top also wraps around it. Otherwise a line touching the polygon top from above is not wrapped.',
});

export const WORD_GRID_PICTURE_LINE_ORIGIN = defineCompatibilityRule({
  id: 'word-grid-picture-line-origin',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'float-grid-picture-origin',
    application: 'Microsoft Word', version: '16.113.2', platform: 'macOS 27.0' },
  description: 'Issue #1674 controlled exports (74 picture-origin cases within the 142-case gap/grid suite) in modes 14/15 keep paragraph-relative pictures at the pre-before-spacing paragraph top. On an active line grid the first line-relative picture uses that same origin before authored before-spacing, and later line references use their actual line tops. Grid pitches 12–36pt, font sizes 10/20/30pt, offsets, phases, snap overrides, exact/atLeast/auto spacing, empty/multiline paragraphs, page/margin references and square/tight/none wrap disprove a universal half-pitch picture offset. Non-grid line references, aligned line references (no wp:align control) and non-picture payloads retain their previous reference frames. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export function wordGridPictureLineOriginPt(lineTop: number, paragraphTop: number, contentStart: number): number {
  return lineTop - (contentStart - paragraphTop);
}

/** Applied by the parser (parser/vml_anchor.rs `vml_word_anchor_wrap`). */
export const WORD_VML_UNTYPED_WRAP_NONE = defineCompatibilityRule({
  id: 'word-vml-untyped-wrap-none',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vml-untyped-wrap-twins',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'ECMA-376 Part 4 §19.3.2.6 gives w10:wrap a type and no value for its omission; without the element no text wraps. A w10:wrap without type, which names only the frames of the position (anchorx, anchory), wraps no text either. Evidence: Word writes a floating drawing twice, as wp:anchor and as VML for older readers. In 1,069 such pairs of more than 130 documents every w10:wrap without type stands beside wp:wrapNone, while wp:wrapSquare and wp:wrapTopAndBottom always have a type. In Word for Windows PDFs a document of 24 pages with only VML shapes and such a w10:wrap runs its text through under the shapes, and takes 28 pages if they wrap; a form of one page takes two.',
});

export const WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH = defineCompatibilityRule({
  id: 'word-text-frame-preceding-text-push',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'text-frame-stacking-ieee-controls',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.3.1.11 anchors a text frame to the next non-frame paragraph without saying where consecutive differing frames go. Their placement from the preceding paragraph is an Office observation bounded by the controls below. 28 Windows Word controls (two to four consecutive notBeside/around frames of differing width, vSpace 0/18pt on either or both, y omitted/+36/-18/-30pt, frames first in the body, identical framePr, a page-anchored first frame, frame paragraph spacing, preceding text of one to three lines, a preceding paragraph with space after, two preceding paragraphs, a preceding table and empty paragraph, a two-column hAnchor=text case, a page-bottom case, and two replicas of a paper title block in modes 11 and 15) establish: a vAnchor=text frame (not a drop cap) is placed at the bottom of the preceding in-flow content, space after included, plus its y; frames never avoid each other (equal bases overlap, horizontally disjoint frames sit side by side). When a frame\'s exclusion (the frame box with vSpace, the §17.18.104 wrap mode) meets lines or tables laid out before it in its column on that page, those earlier lines wrap around it exactly like later text (topAndBottom lines move below it, each line separately, and following lines flow on), the frame keeps the position of that first placement, and the frames of the same run placed before it, which did not push, move to the new bottom of the preceding content; a later frame of the run is placed from that new bottom and may push again. The next in-flow paragraph collapses its spacing against the content before the frames, not against the frame paragraphs. A frame run whose anchor paragraph starts in a later column or page than the frames moves to that later column or page (a page-bottom control: the frames open the next page at its top and the anchor follows their exclusion). Page- and margin-anchored frames, drop caps, frames inside table cells, a table following the frames and frames whose exclusions push earlier content off the page remain outside the measured scope.',
});

export const WORD_HEADER_ANCHOR_WRAP = defineCompatibilityRule({
  id: 'word-header-anchor-wrap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'header-logo',
    application: 'Microsoft Word for Microsoft 365',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §20.4.2.20 (wp:wrapTopAndBottom) puts text above and below a drawing and does not say which text one of a header moves. Word follows word-header-footer-positioned-table: in mode 15 the text of the header goes below it, the text before its anchor included, and the lines count in the extent of the header, which the body starts below; in mode 14 the header is laid out as if the drawing were not there and the body starts at its bottom edge. Before mode 15 the same holds for square, tight and through drawings, and for the text of a footer: it is laid out as if the drawings anchored in its paragraphs were not there, wherever they stand and whatever places them. Control header-logo (91 pages per mode, modes 12, 14 and 15): 69 headers and 16 footers with a drawing placed from the paragraph, line, page, margin, topMargin or bottomMargin, at the left, centred, at the right and as wide as the text, a picture, shape or text box, with text before, in and after its paragraph; the text stays over the drawing in all 85 in modes 12 and 14 and in none in mode 15. A drawing anchored in a table cell wraps the text of its cell in every mode (4 cases). PDF controls, modes 14 and 15, one header each: a logo of 90 or 120pt at the page top or 120pt from its paragraph, beside a square side box, behind a full page picture, with header text in its own, the next and the preceding paragraph. A drawing placed on the page wraps the header where it stands on the page, in mode 15 whatever its wrap. In modes 14 and 15 the lines of the body wrap around a square, tight, through or topAndBottom drawing of the header as around one of the body: PDF controls with a one-line header and drawings of 439 to 520pt over a 489pt column, from 36 or 60pt on the page and from the header paragraph to below the start of the body (113.4pt), and ones that start 1 to 27pt below it (header-square, 20 pages per mode, tight and through inferred from square). Text stands in a gap of 50 or 60pt beside it, the lines before it stay, and each line that meets it goes below it where it leaves no room. A further control (header-wrap, 34 pages per mode, modes 14 and 15: square boxes at the left, at the right and as wide as the column, topAndBottom ones and one without wrap, near the start and at the end of the body) agrees for text lines, positioned tables and drawings of the body. Library limits: a table in the flow, of the header or the body, stays over such a drawing, as over one of the body, where Word (for one of the header from mode 15 on) sets it beside the drawing if it fits there and below it if not; footnotes and endnotes stay over such a drawing. See word-covered-column-line for the columns they leave no room in. From mode 15 on a footer also wraps around a drawing placed from the page or a margin, and the lines of a header or footer before the anchor paragraph wrap around a drawing placed over them from that paragraph. Controls footer-wrap (95 pages per mode, modes 14 and 15) and footer-tall (81 pages in mode 15, 8 in mode 14); in mode 14 the text stays over every drawing. (1) A footer with such a page-placed drawing is laid out from the edge of the bottom margin, where its first line would stand if it began there. The height this gives, with the lines that the drawing moves, ends the body as the height of any footer does. Where that leaves the margin as it is, the same height places the footer at its distance from the page end. Where it does not, the footer is laid out a second time from the new end of the body, and that height places it; margin and bottomMargin of its drawings then mean that end. The text is laid out in this place and is not placed again: lines that now meet the drawing run on below the end of the footer, off the page if need be, and a footer that fits rises for a drawing at the edge of the margin that it does not meet in its place. All 81 pages of footer-tall agree in the place of the lines (square and topAndBottom; 3 to 6 lines; bottom margins of 60, 72 and 200pt; drawings from above the body end to the page end; also on the second and third page of a section, and with a body of one line), and 69 in the end of the body; on the other 12 the drawing reaches into the body. Other rules agree in both on fewer: the place without the drawings 9, one layout from the margin edge 28, layouts until the footer stops growing 40, this rule only for a footer that passes the margin without its drawings 51. (2) A drawing over lines before its paragraph keeps the place it has beside the unwrapped lines; those lines wrap around it and the paragraph moves down, without the drawing (24 cases of footer-wrap, and 2 of header-logo). The lines gained count in the extent: the body starts lower, and a footer rises. Together 89 of the 95 cases of footer-wrap in mode 15 equal Word. Not followed: Word wraps the body around a drawing of the footer too, also in mode 14 (3 and 12 cases), and tables of the story do not take part (3 cases). LibreOffice, whose stories are shown whole (word-header-footer-displayed-extent), never moves the text of a header for a drawing of the header: PDFs of LibreOffice 26.8.2.2, 72 headers of one or four paragraphs with drawings of every wrap, narrow or as wide as the column, placed from the page or the paragraph; the lines of the body wrap around the same drawings as in Word.',
});

export const WORD_FOOTER_PAGE_FRAME_FIXED_BAND = defineCompatibilityRule({
  id: 'word-footer-page-frame-fixed-band',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-094-footer-page-frames',
    application: 'Microsoft Word',
    version: '16.0.20625 (Windows), 16.115.2 (Mac)',
    platform: 'Windows (ExportAsFixedFormat) and Mac (Best for printing)',
  },
  description: 'ECMA-376 §17.3.1.11 places a page- or margin-anchored frame on the page but does not say how a footer whose text the frame displaces is positioned. Rule, for page- or margin-anchored footer frames: the frame keeps its page position; the footer takes its band, and its body reserve, from its layout without those frames\' wrap exclusions (its last line ends at the footer distance); the wraps then apply inside that band, so text a notBeside (or full-width around) frame covers moves below the frame and may extend below the footer distance. Such a frame with wrap="none" displaces nothing: footer text stays under it (docx-094 pages 9-12). A margin-anchored footer frame that ends below the bottom margin keeps its position (docx-094 page 13: the frame on the anchor line, 12pt into the bottom margin); its overflow clamp is the page, not the margin box. Evidence: public specimen docx-094 (15 pages; Windows and Mac agree; wrap around/notBeside/none with a 12pt frame two lines above, half a line above, on and two lines below a one-line anchor, a margin-anchored frame, a full-width around frame, an empty anchor) and 29 Windows controls (notBeside with the frame top from 30pt above to 12pt below the one-line anchor top in 3pt steps and at +13/15/18/21/23/24/30pt; a two-line frame at -6/0pt; a two-line anchor with the frame 6pt above and on its first line; full-width around at +12/+18pt). The rule reproduces 35 of the 44 cases. Measured differences, with positions relative to the undisplaced line top: (1) Word moves the text up instead for single-line anchors with the frame top at -21, -18, -15 and -6pt (text at -3, -6, -3 and -24pt where the rule gives 0, 0, 0 and +6pt; the -6pt case is both a control and docx-094 page 6) and for the two-line anchor with the frame on its first line (first line at -24pt where the rule gives +12pt); frame tops at -24, -12, -9 and -3pt, and the two-line anchor with the frame 6pt above its first line, follow the rule. No single-pass or converging placement reproduces the five, so the rule keeps a deterministic band. (2) A frame whose top exactly meets the bottom of the line (+12pt, notBeside twice and full-width around once) moves that line below it in Word; at +13pt and below it does not, and the rule treats the touching frame as clear.',
});
