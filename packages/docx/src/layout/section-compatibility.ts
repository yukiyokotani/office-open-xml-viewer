import { defineCompatibilityRule } from './compatibility.js';
import type { HeaderFooterDisplayedExtentMode } from './compat-profile.js';

export const WORD_NOTE_SEPARATOR_OFF_GRID = defineCompatibilityRule({
  id: 'word-note-separator-off-grid',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'sepgrid1',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Issue #2362: in compatibility mode 15, the separator story keeps its natural single-line advance in lrTb and tbRl sections with an 18pt lines or linesAndChars grid, while numbered note paragraphs take the grid pitch. Explicit single automatic spacing and style snapToGrid=0 leave the separator unchanged. Which story is used: word-note-separator-geometry. The PDF controls measure ordinary footnote separators; the same story acquisition handles continuation and endnote separators.',
});

export const WORD_DEFAULT_LINE_NUMBER_DISTANCE = defineCompatibilityRule({
  id: 'word-default-line-number-distance',
  evidence: {
    kind: 'library-policy',
    reference: "packages/docx/src/layout/compatibility.test.ts#uses Word's observed 18pt line-number distance only when omitted",
  },
  description: 'ECMA-376 §17.6.8 leaves an omitted line-number distance implementation-defined. Preserve Word-compatible 18pt placement only when the authored distance is absent. Library policy, no Office measurement: 18pt default line-number distance; ECMA-376 §17.6.8 leaves it implementation-defined (8e3212767).',
});

export const WORD_CONTINUOUS_SECTION_PAGE_NUMBER_RESTART = defineCompatibilityRule({
  id: 'word-continuous-section-page-number-restart',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'continuous-section-page-number-restart',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'Issue #804 records that Word anchors a continuous section page-number restart to the first physical page containing that section body content, even when another section owns the page top. An empty same-page region does not consume the restart. An authored page break is such content, although it paints nothing: a section that opens with one, alone in its paragraph or before text, restarts on the page the break stands on and its text takes the second number, while w:pageBreakBefore on its first paragraph restarts on the next page (Windows Word 16.0.20625 controls of continuous sections in modes 14 and 15). Evidence: issue #804 / PR #818 fixture, and the #1896 controls in Windows Word 16.0.20430 (a shared first page, a section starting near the page bottom, a section first painting on the next page, and a one-page document).',
});

export const WORD_TRAILING_EMPTY_MARK_BASELINE_ADMISSION = defineCompatibilityRule({
  id: 'word-trailing-empty-mark-baseline-admission',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'trailing-empty-mark-grid-page-edge',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'At the physical body edge, an undecorated empty paragraph mark off the document grid is admitted only when its single line fits; an automatic multiple\'s extra space below that line may hang below the bottom margin. Windows Word controls (compatibility mode 14 with useFELayout, an ink paragraph following): on 16.0.20527 a Times New Roman 11pt mark (12.65pt single line) stays with 13.15pt left and moves with 12.15pt and 9.65pt left, although its baseline fits; on 16.0.20625 exact 12pt and 20pt lines, atLeast 12pt and 20pt lines, an Angsana New 16pt (Thai) and an MS Mincho 11pt (CJK) mark at single spacing all move 0.5pt below their full line; automatic 1.15, 1.5 and 2.0 multiples stay 0.5pt below their full line and move 0.6pt below the baseline. A bottom raised by a footer taller than the margin is judged alike off the grid (16.0.20625, a footer distance growing by 1pt over 42 sections, Calibri 11pt empty marks: 2.0 and single spacing keep the marks whose single line fits, 84 of 84 pages; a footnote area is unmeasured). The earlier baseline admission (issue #981, inferred from a private document) is withdrawn. On a document grid the mark keeps its centered natural/authored content box inside the body (Windows Word 16.0.20430 trr3 family D, 272 controls: modes 14/15, lines/linesAndChars, 16.4pt pitch, 11pt MS Mincho, zero/one preceding empty mark: 15pt remaining moves, 15.5–16.35pt stays, 16.4pt fully fits; Windows Word 16.0.20527, 20pt pitch, Times New Roman/MS Mincho 11pt marks: 16.0pt moves, 16.25pt moves, 16.5pt stays), so grid-only trailing leading may overhang; the complete advance remains retained. Other fonts/pitches use the same resolved metrics. What follows the mark does not matter: PDF exports of 8 documents on a grid, or with an automatic multiple off it, end on the page whose last empty mark fits this way, with nothing visible behind it. Next-page section marks retain their separate blank-page suppression.',
});

export const WORD_SECTION_MARK_BLANK_PAGE_SUPPRESSION = defineCompatibilityRule({
  id: 'word-section-mark-blank-page-suppression',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'next-page-section-mark-bottom-edge-admission',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'Where the next section starts a page, Word consumes an undecorated inkless paragraph that carries the section boundary on the outgoing page instead of creating an otherwise empty intermediate page solely for that non-painting mark. The following section still starts its requested page. Word for Windows 16.0.20625 does the same where a three-line footer, or a three-line header, moves the body edge (controls sb-footer-nextpage, sb-footer-nextpage-auto, sb-header-nextpage: 25 exact 24pt lines leave 12pt, the mark needs 24pt or one automatic line, and the next section starts at the top of page 2); a plain empty paragraph in the same place moves to page 2 (sb-footer-empty). Windows PDFs of 12 documents (nextPage, evenPage and oddPage, modes 14 and 15, with and without a footnote on the page) show the same for each of 21 marks: with 0, 6 or 12pt left for a 12pt line, plain, numbered, with keepNext, with 10pt before and 8pt after, or with a heading style that has both, and after a table. A mark with text starts a page of its own. Not measured: a paragraph with keepNext before such a mark, and a mark with borders or shading, which draws neither here and is consumed like a plain one.',
});

export const WORD_BOOK_FOLD_GUTTER_RIGHT_EDGE = defineCompatibilityRule({
  id: 'word-book-fold-gutter-right-edge',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §§2.1.389, 2.1.391',
  },
  description: 'For book-fold printing Word places the automatic gutter at the right-margin bisector edge, including reverse book-fold mode.',
});

export const WORD_TWO_PAGE_SHEET_IMPOSITION = defineCompatibilityRule({
  id: 'word-two-page-sheet-imposition',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'book-fold-two-on-one-imposition',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §§17.15.1.11/.13/.64 describe dividing the section page in half. Word instead keeps the authored pgSz (§17.6.13) as every editing page and uses pgSz/@orient for the sheet arrangement. Margins L/R/T/B, gutter G; page 1, 3, … is the mirrored member (page 2, 4, … under bookFoldRevPrinting). Landscape sheet, book fold or two-up: the normal page has left L and right R+G, the mirrored page left R+G and right L; with gutterAtTop the top becomes T+G, the normal page has left L and right R, and the mirrored page keeps that width but starts at R+G (right L-G). Bottom stays B. When G exceeds L that right margin is negative and Word runs the mirrored column past the page edge; library policy keeps body columns inside the page box (page-factory invariant), so the right margin stops at 0 and only those lines wrap earlier. Book-fold headers and footers keep the single-page extent (gutter on the left, mirrorMargins and gutterAtTop as usual); two-up headers and footers follow the imposed page without gutterAtTop. Portrait sheet, two-up: left L and right R on every page, the mirrored page has top B+G and bottom T, the other top T and bottom B+G; gutterAtTop and mirrorMargins have no effect; headers and footers use L/R. Portrait sheet, book fold: the body uses L/R/T/B with no gutter or mirroring; headers and footers keep the single-page extent. mirrorMargins left the imposed body unchanged in both measured cases (landscape-sheet book fold, portrait-sheet two-up). A tbRl section binds on the right: its single-page gutter joins the right margin (left L, right R+G, header and footer alike); book fold leaves it on those single-page margins on every page; two-up on a landscape sheet mirrors page 2, 4, … instead (page 1 left L and right R+G, page 2 left R+G and right L, header and footer following); two-up on a portrait sheet is unchanged. A tbLrV section binds on the right in the same way, although its lines advance from the left margin: single page left L and right R+G (gutterAtTop moves the gutter to the top instead), mirrorMargins page 2 left R+G, landscape-sheet two-up page 1 left L and page 2 left R+G, landscape-sheet book fold left L on every page. Vertical-section headers and footers take these physical margins. Evidence: 44 Windows Word PDF exports in three runs, with margins chosen so that no two candidate rules coincide: book fold and reverse book fold on landscape sheets of portrait and landscape shape, gutterAtTop with both, book fold on a portrait sheet, two-up on portrait and landscape sheets of either shape with and without gutterAtTop, mirrorMargins with book fold and two-up, gutters smaller than, equal to and larger than the left margin under book fold and landscape two-up with and without gutterAtTop, tbRl sections under book fold, landscape and portrait two-up and no imposition, tbLrV sections (gutter 36pt, margins L40 R90 T60 B80) with no imposition, mirrorMargins, gutterAtTop, landscape two-up and landscape book fold, and single-page controls; plus a corpus document whose half-Legal booklet pages export at the authored 7in x 8.5in. Not measured: reverse book fold or gutterAtTop on a portrait sheet, two-up on a landscape sheet with mirrorMargins, rtlGutter with any imposition, gutterAtTop or mirrorMargins in a tbRl section, gutterAtTop with mirrorMargins and portrait-sheet imposition of a tbLrV section, book fold of a tbRl section on a portrait sheet, other vertical text directions (btLr, tbRlV, lrTbV keep the left-bound rules), and margin placement after a page-number restart (margins still follow physical pages, while section padding and header selection use displayed numbers).',
});

export const WORD_DEFAULT_LINE_NUMBER_DISTANCE_PT = 18;

export function wordLineNumberDistancePt(authoredDistancePt: number | null | undefined): number {
  return authoredDistancePt ?? WORD_DEFAULT_LINE_NUMBER_DISTANCE_PT;
}

export function wordContinuousSectionRestartDisplayNumber(
  authoredStart: number,
  physicalPageIndex: number,
  firstAppearancePageIndex: number,
): number {
  return authoredStart + physicalPageIndex - firstAppearancePageIndex;
}

export function wordTrailingEmptyMarkAdmissionAllowancePt(input: Readonly<{
  hasContinuationBoundary: boolean;
  inkless: boolean;
  undecorated: boolean;
  keepNext: boolean;
  markReservePt: number;
  pageBottomIsUnreserved: boolean;
  /** No footnote area on the page; a header or footer may still reserve. */
  pageBottomIsFootnoteFree: boolean;
  physicalRegionBottomIsActive: boolean;
  /** The mark ends its section and the next one starts a page or is continuous. */
  markStaysOnPage: boolean;
  markExtentPt: number;
  markOnLineGrid: boolean;
  markGridAfterLeadingPt?: number;
  markMultipleLeadingPt?: number;
}>): number {
  if (input.hasContinuationBoundary || !input.inkless || !input.undecorated || input.markReservePt !== 0) return 0;
  // `word-section-mark-blank-page-suppression` and
  // `word-continuous-section-mark-spacing`: whatever ends the body here.
  if (input.markStaysOnPage) return Math.max(0, input.markExtentPt);
  if (input.keepNext || !input.physicalRegionBottomIsActive) return 0;
  // Off the grid a bottom the footer raised is judged as the physical one.
  if (!input.pageBottomIsUnreserved && (input.markOnLineGrid || !input.pageBottomIsFootnoteFree)) return 0;
  // Windows trr3 family D contradicts the earlier full-cell empty-mark
  // inference. Keep the centered natural/authored content box inside the body,
  // just as WORD_GRID_LINE_CONTENT_FIT_ADMISSION does for plain text. The full
  // grid advance still positions successors; baseline-only admission is too lax.
  if (input.markOnLineGrid) {
    return input.markGridAfterLeadingPt ?? 0;
  }
  // Off the grid the mark's single line must fit; an automatic multiple's
  // extra space below it may hang (no baseline allowance).
  return input.markMultipleLeadingPt ?? 0;
}

export const WORD_SECTION_TBRLV_TBLRV_PAGE_FRAME = defineCompatibilityRule({
  id: 'word-section-tbrlv-tblrv-page-frame',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-tbrlv-frame',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Part 4 §14.11.7 names tbRlV as lines flowing from right to left with rotated glyphs. Word lays a section-level tbRlV out exactly as tbLrV (word-section-tblrv-left-page-frame, word-section-tblrv-line-strip): the first line strip starts at the physical left margin, later lines advance rightward, and everything measured for tbLrV holds unchanged. Evidence: Windows Word 16.0.20527 PDFs of ten synthetic A4 documents, each exported once as tbRlV and once as tbLrV with no other difference: glyph facing on a 36pt grid (Latin, brackets, underline, emphasis dots, ruby); an 80-character paragraph, a block table and a paragraph; a 36pt gutter; mirrored margins with a gutter over two pages; a default header and footer; two columns with a column break; an inline 60x40pt picture; underlines, strike-through and emphasis marks; two pages per sheet and book fold on a landscape sheet with a 36pt gutter, two pages each. In every pair each glyph box, each vector path and each picture box of the tbRlV export equals the tbLrV export to 0.1pt, on every page. Outside this evidence: tbRlV on a table cell, which keeps its own handling.',
});

export const WORD_SECTION_TBLRV_LEFT_PAGE_FRAME = defineCompatibilityRule({
  id: 'word-section-tblrv-left-page-frame',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-body-margins',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A section-level tbLrV (Part 4 §14.11.7, equivalent to lrV: lines flow from left to right) lays its body out in the vertical-lr page frame: the first line strip starts at the physical left margin and the top margin, and later lines advance rightward, so the logical top/right/bottom/left margins are the physical left/bottom/right/top. Evidence: Windows Word PDF exports of A4 one-column sections with an 18pt line grid and distinct margins (left 40, right 90, top 60, bottom 80pt): tbLrV put its first line strip at x 40–58pt with its top at y 60pt and advanced right by 18pt per line, while the tbRl and btLr controls started at the right margin (strip 487.3–505.3pt). Line-strip content is word-section-tblrv-line-strip; gutter and imposition are word-two-page-sheet-imposition; upright tables, the line grid of headers and footers, and column-break paragraph marks of a tbLrV section are outside this evidence.',
});

export const WORD_SECTION_TBLRV_LINE_STRIP = defineCompatibilityRule({
  id: 'word-section-tblrv-line-strip',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-line-strips',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Inside each line strip a tbLrV section has the arrangement of a tbRl section: East Asian glyphs upright, Latin text turned clockwise, ruby and emphasis marks on the physical right of the base text, and the underline at the same place across the glyph column; only the order of the strips differs (left to right from the left margin instead of right to left). The vertical-lr page frame is a reflection, so each tbLrV line is reflected across its own block band before that frame applies, which composes to the tbRl quarter turn translated onto the strip. Evidence: Windows Word PDF exports of paired tbLrV and tbRl A4 sections on a 36pt line grid with Latin text, full-width brackets, an underlined run, dot emphasis marks and a ruby run: every glyph, ruby and emphasis mark and the underline sat at the same offset from its strip edge in both directions (base glyph columns centred in the strip, a ruby line\'s base column 2.6pt left of centre), and the glyph and Latin text directions matched. Where the underline of vertical text lies across the glyph column (the physical right edge of the column in these controls) is the same question in both directions and is not settled by this rule. Inline pictures of both directions are word-vertical-inline-picture-upright-extent.',
});

export const WORD_VERTICAL_INLINE_PICTURE_UPRIGHT_EXTENT = defineCompatibilityRule({
  id: 'word-vertical-inline-picture-upright-extent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-inline-picture',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'An inline picture in a tbRl or tbLrV section stays upright at its §20.4.2.7 wp:extent: its physical height is its advance along the line and its physical width is its extent across the line, so the line strip grows to hold the width. Evidence: Windows Word PDF exports of a 60 x 40pt inline picture in tbRl and tbLrV A4 sections on an 18pt line grid: the picture painted upright and unmirrored at 60 x 40pt, centred in a 72pt (four-pitch) strip, and the following text started 40pt after the picture start.',
});

export const WORD_HEADER_FOOTER_OFF_LINE_GRID = defineCompatibilityRule({
  id: 'word-header-footer-off-line-grid',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'header-footer-line-grid',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A §17.6.5 docGrid (types lines, linesAndChars and snapToChars) applies to the body but not to anything in a header or footer: top-level and framed paragraphs, table cells, and the text boxes the header or footer hosts (VML and DrawingML, inline and anchored, as complete stories or compatibility text) keep the paragraph\'s own line height, their characters\' own advances (no charSpace, no cells) and the authored right indent. Evidence: Windows Word PDF exports of A4 sections with an 18pt line pitch, 10.5pt MS Mincho text and 36pt header/footer distances. A one-line header and footer in lrTb, tbRl, btLr and tbLrV sections under a "lines" grid, and in lrTb and tbRl under linesAndChars and snapToChars grids (charSpace 0): every header glyph box started 1.5pt below the header distance and every footer glyph box ended 1.5pt above the footer distance (a 13.6pt natural line), while body lines stayed centred in 18pt grid lines. Two-paragraph header and footer items in lrTb and tbRl under all three grid types, together and one at a time: plain paragraphs, a one-cell table, an inline and an anchored VML text box and an inline and an anchored DrawingML text box all advanced 13.5 to 13.7pt per line. In the snapToChars controls header and footer glyphs also kept their natural positions and advances while the body moved onto the character grid. Character grids with a charSpace, in mode 11, 14 and 15 documents (linesAndChars, charSpace 974 to 4542, sizes 9 to 11pt): the characters of header and footer paragraphs, with snapToGrid on or off, stood at their natural advances and right-aligned lines ended at the margin to within 0.2pt, while the body around them was set on the grid. Synthetic linesAndChars and snapToChars controls with charSpace 8192 and 8 to 10pt Latin text agreed to 0.4pt over a line for a top-level and a framed paragraph, a table cell, an anchored text box and a footer line.',
});

export const WORD_VERTICAL_UNDERLINE_OVER_SIDE = defineCompatibilityRule({
  id: 'word-vertical-underline-over-side',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-underline-side',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'In an upright vertical section (tbRl, tbLrV; not the all-rotated btLr) a §17.3.2.40 underline lies on the physical right of the glyph column, the over side of the vertical line, for East Asian and turned Latin text alike; strikethrough stays across the column centre. Library implementation: each underline keeps its horizontal geometry and, where the line\'s paint frame turns the logical top to the physical right (the clockwise tbRl frame), is reflected across the centre of its own run\'s or tab\'s font box. The decision uses the composed paint frame (section frame with the line frame): tbRl lines and tbLrV lines, whose block-reflected line frame composes with the vertical-lr section frame to the same turn, are both reflected. Evidence: Windows Word PDF exports of tbRl sections on 36pt and 18pt line grids and a tbLrV section on a 36pt grid with 10.5pt MS Mincho single, double and thick underlines, a 21pt single underline, a Latin-only underlined run and a strikethrough: every underline lay against the right edge of its glyph column (10.5pt single 0.6pt wide from the column edge outward, 21pt single 0.2pt outside, double 0.6pt apart, thick straddling the edge), the strikethrough at the column centre. Exact offsets and widths follow the run font\'s own underline metrics and are not fitted.',
});

export const WORD_HEADER_FOOTER_DISPLAYED_EXTENT = defineCompatibilityRule({
  id: 'word-header-footer-displayed-extent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-095-tall-header-footer',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.10 sets no limit on the extent of a header or footer, and [MS-OI29500] adds none. Word shows only the first lines of a story whose line box ends within a share of the page height from the story top, dropping whole lines (the exported pages carry no clip path) rather than clipping one; the share and the body reserve depend on the compatibility mode (compat-profile.ts headerFooterDisplayedExtent). Compatibility mode 15 shows 40% and reserves the whole story above or below the body (body-paginator.ts measurePageHeaderFooterReserve). An earlier mode, or no compatibilityMode setting at all (Word treats a file without it as an earlier mode), shows 50% and reserves only the shown lines, so the body flows directly below a tall header or above a tall footer. A footer is placed by its shown lines, so its last shown paragraph, with its space after, ends at the footer distance. Evidence for the earlier modes (#2483): synthetic Windows Word PDF controls without settings.xml, a 140x200pt page with 10pt top and bottom margins and 5pt header and footer distances, Arial 10pt auto-spaced lines, a body of a 3-row bordered table and a paragraph, varying one parameter at a time: a 25-line header shows 8 lines (the 8th ending 92pt below the story top, within 100pt; a 9th would end at 103.5pt) and the body flows from just below them (about 97pt), everything on page 1; with exact 12pt lines also 8 lines (ending at 96pt), the body below them; on A4 (841.9pt) an 80-line header shows 36 lines (ending at 414pt, within 421.0pt; a 37th would end at 425.5pt), the body below them on page 1; a 25-line footer shows 8 lines and the body starts at the top margin, on page 1; an 8-line header with an 8-line footer (both shown whole) leaves a band of about 6pt (WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT). The same controls with compatibilityMode 15 show 6 lines (ending 69pt below the story top, within 80pt), with or without exact lines, and keep the body below the whole story (no body text drawn, 4 pages), and with a 25-line footer 6 lines with one body item per page from the top margin, as the mode 15 evidence below. Evidence for mode 15: public specimen docx-095 (A4, header distance 32.7pt, footer distance 41.2pt, 12pt exact lines: 28 lines of every tall header and footer shown, the body still below or above the whole story), and synthetic Windows Word PDF controls varying one parameter at a time, 70 numbered 12pt exact lines unless noted: A4 portrait (841.9pt) 28 lines of a header and of a footer, alone or together; A4 landscape and A5 (595.3pt) 19 lines each; Letter (792pt) 26 lines each; with the header distance raised to 150pt, or the footer distance raised to 150pt, or the top margin raised to 200pt, still 28 lines of either story; 20pt exact lines on A4 portrait 16 lines (320pt, a 17th would end at 340pt). So the extent is 40% of the page height (336.8pt, 238.1pt and 316.8pt), independent of both distances and the margins; pageHeight / 2 - headerDistance - footerDistance would show 18 lines on A4 landscape and 19 with either larger distance. 12pt lines with 6pt space after on A4 portrait: 19 lines of a header or footer, the 19th ending at 336pt with its space after past the extent, and the footer 19th line ending 6pt above the footer distance. A story of a 6pt line and a table of 60 exact 12pt rows, then a paragraph: rows 1 to 27 shown (ending at 330pt), the straddling 28th row and everything after it dropped. Recorded, not implemented: a story whose cutoff falls inside a table is shown whole, as before this rule, since cutting a table needs the page-split fragment border pipeline (a table wholly past the cutoff is dropped with what follows). A 70-line header with a PAGE field in line 5 and line 45 and a page-positioned text box at page y 400pt anchored in line 50: line 5 shows its page number, line 45 and the text box are not drawn. titlePg with evenAndOddHeaders, tall first, even and odd headers: each shows 28 lines on its own pages. Library choices, unmeasured: the story first line stays even when it alone is taller than the extent; a paragraph of several lines cut by the extent ends the story at its last shown line. Unmeasured, so shown whole as before this rule (body-paginator.ts plainStoryBlock): a story holding a framePr paragraph, a page- or margin-owned or anchored table host, a positioned nested table, a cell-owned floating drawing or text box, an anchored drawing in a story paragraph (wrapped or not: it records anchorFrames), a wrap exclusion, or a band-dependent placement; such a story is laid out and placed exactly as without the rule. Known gap: Word drops a page-positioned text box with its dropped anchor line (measured above), but a story carrying any anchored drawing is shown whole for now. A story shown whole (above) is reserved whole in every mode. A compatibility mode above 15 keeps the mode 15 rule (unmeasured). Word only: a model source that sets the producer setting __wholeHeaderFooterStories (the OpenDocument reader, as LibreOffice grows a header or footer to its content) shows and reserves every story whole (compat-profile.ts headerFooterDisplayedExtent).',
});

/** `word-header-footer-displayed-extent`: the largest header or footer story
 * extent a page shows, measured from the story top: 40% of the page height
 * in compatibility mode 15, 50% in an earlier or omitted mode (the measured
 * ratios), and the whole story for a producer that grows stories to their
 * content. */
export function headerFooterDisplayedExtentPt(
  pageHeightPt: number,
  mode: HeaderFooterDisplayedExtentMode,
): number {
  if (mode === 'whole-story') return Number.POSITIVE_INFINITY;
  return pageHeightPt * (mode === 'mode15' ? 0.4 : 0.5);
}

/** `word-header-footer-displayed-extent`: an earlier or omitted compatibility
 * mode reserves only the shown part of a header or footer for the body, so
 * the body flows directly below (or above) the shown lines; mode 15 reserves
 * the whole story. */
export function headerFooterReservesDisplayedPart(mode: HeaderFooterDisplayedExtentMode): boolean {
  return mode === 'pre-mode15';
}
