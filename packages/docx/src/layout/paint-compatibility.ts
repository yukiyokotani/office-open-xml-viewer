import { relativeLuma } from '@silurus/ooxml-core';
import { defineCompatibilityRule } from './compatibility.js';
import type { DocxRunEffects } from '../types.js';
import type { LayoutRect, ParagraphLayout, PointPt, RetainedTextEffects } from './types.js';

export const WORD_DRAWINGML_PATTERN_PAGE_GRID = defineCompatibilityRule({
  id: 'word-drawingml-pattern-page-grid',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'header-body-footer-drawingml-pattern-phase-controls',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'Header, body and footer anchored DrawingML pct50 and dnDiag fills use a 64×64 image tile at 8pt, with 1pt cells on the page-origin 8pt grid. All three stories preserve page axes under 315-degree rotation; header page-sized controls do as well. Chart and VML hosts are outside this rule.',
});

export const WORD_CLASSIC_CHART_SPACE_FRAME = defineCompatibilityRule({
  id: 'word-classic-chart-space-frame',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'classic-chart-space-frame-style-matrix',
    application: 'Microsoft Word',
    version: '16.112.4',
    platform: 'macOS 26.6.2',
  },
  description: 'For classic DOCX charts with omitted direct frame properties, the complete ST_Style 1..48 matrix uses 10pt rounded chart-space corners; omitted style and styles 1..40 use a 0.5pt #898989 outline, while styles 41..48 use no outline. Direct roundedCorners and line paint remain authoritative, followed by a linked chartStyle chartArea role.',
});

export const WORD_VML_HORIZONTAL_RULE_SHADING = defineCompatibilityRule({
  id: 'word-vml-horizontal-rule-shading',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2579-horizontal-rule-controls',
    application: 'Microsoft Word for Microsoft 365',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'ECMA-376 Part 4 §19.1.2 gives a horizontal rule (o:hr) 3-D shading unless o:hrnoshade is true and leaves its appearance unspecified. Word paints the rule fill in both cases and, for a shaded rule only, a groove 0.24pt wide inside its edges: top and left #A0A0A0, bottom and right #E3E3E3 (the Windows default 3-D shadow and 3-D light colours), whatever the fill, with the top-right corner dark and the bottom-left corner light. Evidence: Windows PDF export of synthetic controls with 1.5pt #A0A0A0 and 12pt #FF0000 rules, shaded and hrnoshade: identical fills, and 0.24pt edges at 0.627 and 0.89 grey on the shaded rules only. The groove keeps that point thickness at every zoom and resolution: no control establishes a device-pixel rule on screen.',
});

/** Implemented by the parser (`resolve_vml_stroke`). */
export const WORD_VML_DEFAULT_STROKE_WEIGHT = defineCompatibilityRule({
  id: 'word-vml-default-stroke-weight',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-192',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 Part 4 §19.1.2.19 gives a VML outline without strokeweight a width of 1pt. Word draws it 0.75pt wide: every outline without a weight in corpus specimen docx-192 (right brace, smiley, curved arrow, can, arrow, arc, a filled path and a callout, with and without a shapetype) has this width in the PDF of Word for Windows and in that of Word for Mac, and the one with strokeweight 3pt has 3pt. All are v:shape elements of the body in compatibility mode 15; other elements (v:rect, v:roundrect, v:oval, v:line, group members), stories and modes take the same width unmeasured. The single edges of a box (o:left, o:top, o:right, o:bottom, o:column) are not covered and keep 1pt.',
});

export const WORD_TRACK_CHANGE_AUTHOR_PALETTE = defineCompatibilityRule({
  id: 'word-track-change-author-palette',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'track-change-author-palette-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.13.5 defines no revision display. Windows Word 16.0.20625 (default track-changes options, PDF export with markup) paints the text and the revision rule of an insertion or deletion in one colour per author: the twelve authors of the control, in order of first appearance, take the first twelve colours of WORD_TRACK_CHANGE_AUTHOR_COLORS, the thirteenth author of public specimen docx-138 takes the thirteenth, and an author who returns keeps the colour. Revisions with an empty w:author were #605E5C in the same control. The library gives every revision without an author #605E5C and counts it as no author. Not measured, library policy: a fourteenth author starts the palette again, the author of a move takes a place in the order although the move is not painted in it, and authors found only outside the main text follow those of the main text: of text boxes, footnotes, endnotes, headers, then footers.',
});

export const WORD_TRACK_CHANGE_DECORATION = defineCompatibilityRule({
  id: 'word-track-change-decoration',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'track-change-decoration-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.13.5 defines no revision display. Windows Word 16.0.20625 (default track-changes options, PDF export with markup) shows an insertion underlined and a deletion struck through once, text and rule in the author colour. A w:moveFrom or w:moveTo is a move only when a move range of its side (w:moveFromRangeStart/End, w:moveToRangeStart/End) encloses it and a range of the other side has the same w:name: a move is struck through twice at its source and underlined twice at its destination, text and rules #2C6234 whatever its author, its text alike or not. Without range markers, with different names or with one side only, moveFrom is shown exactly as a deletion and moveTo as an insertion, in the author colour. An insertion inside a move destination stays an insertion. The revision colour replaces the authored text colour, automatic included, also over black shading and a highlight (no contrast adjustment), and colours emphasis marks; shading, highlight and w:bdr keep their own paint. An insertion or a move destination shows its own underline in place of an authored one and keeps an authored strike or double strike in the revision colour. A deletion or a move source keeps an authored underline, in its explicit w:color or else the revision colour; a deletion with an authored double strike shows two strokes, and a move source always two. A tab inside an insertion is underlined. Deleted text inside the insertion of another author has text and strike in the deleter colour over an underline in the inserter colour. The number of a paragraph whose mark is a tracked insertion takes the revision colour, underlined from the number through its suffix to the text. Header text behaves like body text. Not measured, library policy: move ranges pair within one story, a text box being a story of its own; other nested revisions take the innermost one; the number of a paragraph whose mark is deleted or moved is plain; a tab leader takes the revision colour; adjacent runs of one kind and author are shaped as one text whatever is shown of them, so where a paired move adjoins an unpaired one in a cursive script the colours meet at the cluster boundary, not at the joined glyph edge. Not reproduced: Word also strikes the number a list item had before the revision.',
});

export const WORD_STRIKE_GEOMETRY = defineCompatibilityRule({
  id: 'word-strike-geometry',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'track-change-decoration-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.37 strike and §17.3.2.9 dstrike put one or two horizontal lines through the centre of the text and give no geometry. In the PDF exports of Windows Word 16.0.20625 both lines of a double strike have the thickness of the single one and lie one thickness above and one below its centre. Calibri 14pt: 0.96pt thick, centre 3.00pt above the baseline, double 2.04 and 3.96pt. Its superscript, painted at 9pt: 0.60pt thick, centre 1.98pt above the raised baseline, double 1.38 and 2.58pt, so the lines take the size of the raised text. Public specimen docx-037 section E (9pt text of another face): 0.48pt thick, centre 2.64pt, double 2.16 and 3.12pt. Calibri 12 and 24pt and Times New Roman 12 and 24pt, alone and inside a struck sequence of any colour: superscript and subscript have the same lines, those of their painted size (Calibri 12pt, painted at 8.04pt: 0.48pt thick, centre 1.80pt), and each part of the sequence keeps its own. Library reading: thickness and centre are those of the hyphen of the selected face at the size a superscript or subscript is painted at (Word follows the strikeout metrics of the font, which Canvas does not give: Times New Roman 24pt is 1.20pt thick with its centre at 5.64pt, its hyphen 1.77 and 5.39pt); small capitals keep the size of the run, so that one word is struck at one height.',
});

/** Applied by retainedTextDecorations. */
export const WORD_UNDERLINE_FACE_POSITION = defineCompatibilityRule({
  id: 'word-underline-face-position',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-037-run-decoration',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.40 u does not say how far below the text an underline lies. Windows Word 16.0.20625 (PDF export) draws it at the distance from the baseline and with the thickness that the face gives, through the descenders of the text: under 9pt Noto Sans, in words with p and g and in words without (public specimens docx-037 section D, docx-013 and docx-011), the line is 0.48pt thick with its centre 1.08pt below the baseline, and the descenders reach 2pt. Calibri 14pt gives 0.96 and 2.04pt (WORD_SHIFTED_UNDERLINE_GEOMETRY), where a descender reaches 2.6pt. Word for macOS gives 0.48 and 1.20pt for the Noto Sans lines. The library takes both values from the low line of the selected face, because Canvas does not give the underline metrics of a font.',
});

export const WORD_SHIFTED_UNDERLINE_GEOMETRY = defineCompatibilityRule({
  id: 'word-shifted-underline-geometry',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'shifted-text-rule-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.40 u and §17.3.2.42 vertAlign do not say where the underline of raised or lowered text lies. In the PDF exports of Windows Word 16.0.20625 (single, double and thick, Calibri 14pt and Times New Roman 24pt) the underline of superscript or subscript text alone has the thickness and the distance from its own baseline of the painted size: Calibri 14pt 0.96pt thick, centre 2.04pt below the baseline; painted at 9pt 0.60 and 1.26pt. In an underlined sequence a superscript takes the line of the text on the baseline beside it, at that height and thickness, in its own underline colour; a subscript keeps the line of its painted size below its own baseline, and the line breaks there. Text raised by w:position, underlined in the same colour, shares the line in the same way; in another colour it is not measured and keeps the line of its own height. The library does the same with the low line of the selected face. Library policy where nothing is measured: the text on the baseline must touch the superscript, directly or through other superscripts, and have the same underline style; the one before it wins over the one after it. A superscript that touches only a subscript shares one line with it at the lower height.',
});

export const WORD_THICK_UNDERLINE_GEOMETRY = defineCompatibilityRule({
  id: 'word-thick-underline-geometry',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'shifted-text-rule-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.99 ST_Underline thick is a single thick line without a given size. In the PDF exports of Windows Word 16.0.20625 its upper edge lies half as far below the baseline as that of the single line, and its thickness is half the single thickness plus that half distance, or plus 1pt where the distance is smaller. Thickness and upper edge: Calibri 14pt 1.44 and 0.84pt (single 0.96 and 1.56pt), painted at 9pt 1.32 and 0.48pt (0.60 and 0.96pt); Times New Roman 24pt 1.92 and 1.32pt (1.20 and 2.64pt), painted at 15.48pt 1.32 and 0.84pt (0.72 and 1.68pt). The library applies this to the low line of the selected face (WORD_UNDERLINE_FACE_POSITION). The heavy dotted, dashed and wavy styles have no control and keep the single thickness.',
});

export const WORD_LINE_BACKGROUND_ORDER = defineCompatibilityRule({
  id: 'word-line-background-order',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'track-change-decoration-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.15 highlight and §17.3.2.32 shd put a colour behind the run contents and do not order it against the contents of the other runs of the line. Windows Word 16.0.20625 (PDF export, order of the paint operations) fills the shading and highlight of every run of a line first, then paints the text with its emphasis marks, then the underlines, then the strikes; the fills of the next line follow the rules of the line before. In a table each cell is finished (cell shading, text, rules) before the next cell is filled. The library fills all backgrounds of a line before its first glyph, mark, rule or run border, in every direction of the line, and otherwise keeps its order run by run, so a rule or an overhanging glyph of one run is never covered by the background of another one of its line.',
});

export const WORD_PARAGRAPH_SHADING_BORDER_BOX = defineCompatibilityRule({
  id: 'word-paragraph-shading-border-box',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/paragraph.test.ts#extends paragraph shading through visible border spacing',
  },
  description: 'Extend paragraph shading through each visible paragraph-border spacing interval so the fill reaches the painted border box. Library policy, no Office measurement: shading extent equals the border box; ECMA-376 §17.3.1.31 does not define it (32ffc42a4, test only).',
});

export const WORD_AUTO_TEXT_CONTRAST_EFFECTIVE_BACKGROUND = defineCompatibilityRule({
  id: 'word-auto-text-contrast-effective-background',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/cell-shading-auto-contrast.test.ts#paints a color-less run white inside a near-black cell',
  },
  description: 'Resolve automatic or never-authored text color against the nearest effective run, paragraph, or cell background before applying the deterministic contrast picker. Classification: normative, ECMA-376 §17.3.2.6 color auto (chosen from the background behind the run); it does not say when to change colour. Word uses two limits. On cell or paragraph shading the text is white below a luma (0.299 R + 0.587 G + 0.114 B) of 60 and black from 60 on: a Windows Word PDF (compatibility mode 15) of every grey from #101010 to #7F7F7F, of red, green and blue alone in steps of 4, of blue rising on a dark grey, and of 27 other fills agrees with this at every colour. On run shading and highlights it agrees with the shared picker (white below 128) for the same 27 fills and the 16 highlight colours, except on an auto-fill pattern composite: its docx-037 PDFs (Windows and Mac) paint automatic text black on the pct50 #7F7F7F run shading. Run shading comes before paragraph shading, and that before cell shading.',
});

/** Automatic text color on an auto-fill pattern composite run background
 * (`word-auto-text-contrast-effective-background`). White only below a
 * rounded luma of 127: the shared core picker switches at 128, which turns
 * the pct50 composite #7F7F7F (luma 127) white, while Word's docx-037 PDFs
 * paint black text there. Every other background keeps the core picker. */
export function wordAutoTextColor(background: string): '#000000' | '#FFFFFF' {
  return Math.round(relativeLuma(background)) < 127 ? '#FFFFFF' : '#000000';
}

/** Automatic text colour on paragraph or cell shading
 * (`word-auto-text-contrast-effective-background`). */
export function wordAutoTextOnShading(background: string): '#000000' | '#FFFFFF' {
  return relativeLuma(background) < 60 ? '#FFFFFF' : '#000000';
}

export const WORD_RUN_DECORATION_JUSTIFIED_ADVANCE = defineCompatibilityRule({
  id: 'word-run-decoration-justified-advance',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/run-inline-formatting.test.ts#extends the border frame across justified inter-word slack',
  },
  description: 'Extend run shading, borders, underline, and strike decoration through the justification pitch owned by that run, including widened spaces. Library policy, no Office measurement: decorations follow the justified advance (PR #588); asserted, not measured.',
});

export const WORD_SNAP_TO_CHARS_TERMINAL_UNDERLINE = defineCompatibilityRule({
  id: 'word-snap-to-chars-terminal-underline',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'snap-to-chars-terminal-underline-boundaries',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'In the observed horizontal LTR snapToChars matrix, retain trailing character-cell slack in line advance while ending a terminal underline at the retained final-glyph ink extent. Line-end spaces carry an underline with ulTrailSpace only (WORD_LINE_END_SPACE_HANGS), and RTL/vertical text stays outside this rule.',
});

export const WORD_PARAGRAPH_BORDER_FLOW_RESERVATION = defineCompatibilityRule({
  id: 'word-paragraph-border-flow-reservation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'paragraph-border-extent-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.42 and §17.3.1.7 place a top or bottom paragraph border w:space from the text but do not say how much flow it takes or where the stroke lies. Windows Word 16.0.20625 controls (pbdr1, Noto Sans 9pt, single borders of w:sz 2, 4, 8, 12, 24 and 48 with w:space 0, 1 and 4 on all four sides, exact 12pt and automatic single lines, compatibility modes 15 and 14) reserve space + the full stroke width above the first line and below the last line, and draw the whole stroke outside the border box (text ± w:space): a 1.5pt top stroke over w:space 1 spans 0-1.5pt above the paragraph top and the text starts 2.5pt below it, likewise below. Thick, dotted and dashed borders of w:sz 12 take the same width; a top-only or bottom-only border reserves only its own side. Space before and space after add to the reservation rather than overlapping it (a 6pt space after a 5.5pt reservation moves the next paragraph 11.5pt). Two paragraphs with identical borders form one box with no reservation between them, except that Word drew three closed boxes in docx-025 (Windows and Mac Word PDFs: four-sided single boxes where only the direct left indent of the middle paragraph differs). The library generalizes that measurement in compatibility mode 15, the mode of that control (DocxCompatProfile.paragraphBorderBoxSplitsOnEdgeChange); an omitted or earlier mode, which includes the mode-11 model of a binary Word document, keeps the one group, as do headers, footers, notes and text boxes and the tables inside them in every mode (the control is main-body text). In mode 15 a main-body group, or one in a cell of a main-body table, whose borders are visible on all four sides and that has no visible w:between border (an authored separator stays) splits wherever the physical left or right edge of the painted box (resolved indents, start/end swapped under w:bidi, less a hanging indent) moves by more than half a twip, so mixed-direction pairs split only by those resolved edges; any other group stays one group. The split is decided before line layout, so it applies only where the painted box is known from the paragraph properties: a pair with a numbered paragraph (its marker widens the box after layout) or with different w:adjustRightInd settings (the character-grid right-indent adjustment) keeps the one group. Hanging, mirrorIndents and mixed-direction cases are this generalization, not measured; a between border takes its w:space on both sides of its stroke (w:sz 4 w:space 1: 2.5pt; w:sz 12 w:space 4: 9.5pt); different borders keep both reservations. A bar border and shading alone reserve nothing. Shading fills the box between the outer strokes; word-paragraph-box-gap says how the two members of a between rule share its bands. The library applies the same reservation to body and table-cell paragraphs, on the same side of the text in both (measured in a cell for `none` edges, word-paragraph-none-border-space); frame groups keep their centered strokes and their own gap model. Compound styles reserve their whole painted thickness the same way (pbdr2: 17 styles at w:sz 4, 12, 24 and 48, w:space 0 and 4, box, top-only, bottom-only and a between pair): double 3w, triple 5w, thin-thick and thick-thin small gap w + 1.5 (0.75pt thin stroke and gap), thin-thick-thin small gap w + 3, medium gap 2w (thin stroke and gap w/2), thin-thick-thin medium gap 3w, large gap w + 2.25 (1.5pt and 0.75pt strokes, gap w), thin-thick-thin large gap 2w + 3, 3-D emboss and engrave w plus two outer strokes of w/2 clamped to 0.75-1.5pt, inset and outset w, double wave 5.25pt and wave 3pt, except wave at w:sz 12, which takes 3.75pt (pbdr3: wave and doubleWave at w:sz 2, 4, 6, 8, 10, 12, 14, 16, 18, 20, 24, 36 and 48, w:space 0 and 4 boxes and w:space 1 top-only borders, exact 12pt lines, mode 15: every reservation matches within the 0.1pt PDF precision). The wave ink does not depend on w:sz: Word paints a hairline zigzag about 0.375pt thick (one 1/192in raster cell) that fills the band, rising and falling the band height over the band height of run (a 6pt period in a 3pt band, 7.5pt at w:sz 12); a double wave paints two such zigzags stacked in its 5.25pt band, each about half the band high with a period of about 5.2pt (Word\'s PDF export draws these as raster tiles of which only part of the ink survives, so the zigzag shape beyond its band, period and hairline is inferred). The library paints each style\'s own stroke pattern centred in that band, waves as one or two hairline zigzags filling it. The earlier regression evidence (PR #847, a 1.5pt bottom rule followed by text) measured the rule-to-following-text gap, which the full-width model leaves unchanged because the stroke moves with the reservation. Double and compound patterns: Windows Word 16.0.20625 controls (#2406: double w:sz 4, 6, 12 and 24 boxes, a grouped box with a between rule, double top/bottom with single sides and the reverse, and eight compound styles) paint the left and right rails with the same rail and gap widths as the top and bottom (3pt rails and a 3pt gap at w:sz 24), growing outward from an inner side edge that is the same at w:sz 4 and 24, and join outer rail to outer rail and inner rail to inner rail at every corner.',
});

export const WORD_COMPOUND_BORDER_LINES = defineCompatibilityRule({
  id: 'word-compound-border-lines',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-082-compound-borders',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.2 names the lines of a thin/thick border and a small, medium or large gap between them, without widths. With w = w:sz / 8 Word paints, within the 0.24pt grid of the PDF: small gap, a thick line of w, and a gap and thin lines of 0.75pt; medium gap, a thick line of w, and gaps and thin lines of w/2; large gap, a thick line of 1.5pt, thin lines of 0.75pt and gaps of w, so there only the gaps grow with w:sz. Their sums are the bands of word-paragraph-border-flow-reservation. The top, between and bottom borders of a paragraph have their lines in the same order from top to bottom, the last one the token names first: thinThick has the thick line above the thin one, thickThin below it. Evidence: docx-082, top, between and bottom borders of w:sz 4, 12 and 24 in the styles thinThickSmallGap, thickThinMediumGap, thinThickThinLargeGap, thickThinLargeGap, thinThickMediumGap and thinThickThinSmallGap, alike in the PDFs of Word for Windows and for Mac. The three styles not among them follow from the others. The left and right borders of a paragraph take the same order from left to right, which was not measured. Table borders, of which only the whole band was measured (word-table-compound-border-band), and the borders of text frames (w:framePr), pages and runs are not covered: their lines share the band by the weights the token suggests.',
});

export const WORD_PARAGRAPH_BOX_SIDE_REACH = defineCompatibilityRule({
  id: 'word-paragraph-box-side-reach',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'side-paragraph-border-position-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.17 and §17.3.1.28 place the left and right paragraph borders w:space from the text, §17.3.1.31 shades the contents of the paragraph, and [MS-OI29500] adds nothing about where the box ends. Windows Word 16.0.20625 controls put each side of the box 1.5pt outside the text area (indents, less a hanging indent or a number), plus w:space where that side has a visible border. The fill, and a top, bottom or between rule without side borders, end there; a side stroke grows outward from there, so its inner edge does not depend on w:sz, and the top and bottom rules reach the outer edge of the side strokes. The distance is the same for w:space 0, 1, 4, 10 and 31, w:sz 4, 8 and 24, single, double, compound and dotted styles, Noto Sans 9pt, Arial 10pt and 11pt, compatibility modes 15, 14 and 12, left, right, negative, hanging and first-line indents, numbered paragraphs, w:bidi, one-sided borders, border groups, columns, notes, text boxes and table cells. The PDF export of Word scales the drawings, not the text, of a page whose width is not a whole number of device units: on Letter (12240 twips) both sides measure 1.5pt, on A4 (11906) 1.5pt on the left and 0.95pt on the right, and 19 page widths between 11880 and 12240 give a sawtooth of 0.75 to 1.6pt on the right while the left moves by a seventh of that, in proportion to x; right margins and indents 1 twip apart do not change it. The library uses the unscaled 1.5pt. With a left border and no right border the fill starts at the unbordered box edge and leaves out the left w:space (a right border alone extends the fill). The fill of a frame without side borders and without w:hSpace ends at the frame width, without the 1.5pt. A line beside a float is filled 1.5pt past both ends of the gap it occupies, without any w:space. In a table cell the fill and all four borders are cut at the cell edge (word-cell-content-clip): at side margins of 5.4pt and w:space 4 the side strokes lie outside it and are not seen. A producer whose lines are laid out as LibreOffice does (`libreOfficeLineBoxes`) has none of this: its fill ends at the text area plus w:space, and a single side stroke is centred on that edge.',
});

export const WORD_EXACT_FRAME_BOX = defineCompatibilityRule({
  id: 'word-exact-frame-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-049-frames-floating-table',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.11 gives a frame with w:hRule exact its height w:h and does not say how far the borders and the shading of its paragraphs reach. Word for Windows (public specimen docx-049, box borders w:sz 4, w:space 0 and a fill): F1, 36pt high with two 12pt lines, is filled to the bottom border, which ends at the frame bottom (188.66 to 224.66pt), and its side borders stand outside the frame width over that whole height. F4, 24pt high with two lines, shows the same side borders but not its bottom border: the clip ends at the frame bottom (740.74pt), where the lines end, and the border is drawn below it (741.22 to 741.70pt). So the box of the last paragraph reaches down to the frame bottom where the lines end above it, and the clip of an exact frame leaves the strokes of the box alone at the sides and the top but ends at the frame bottom. Frames of other height rules with lines that end above w:h were not measured and keep the box of their lines.',
});

/** `word-exact-frame-box`: a placed paragraph of a frame with an exact height,
 * clipped to the frame and, except below it, the strokes of its own box. */
export function wordExactFrameBox(
  paragraph: ParagraphLayout, frame: LayoutRect, lastOfFrame: boolean,
): ParagraphLayout & Readonly<{ clipBounds: LayoutRect }> {
  if (!paragraph.shading && paragraph.borders.length === 0) return { ...paragraph, clipBounds: frame };
  const bottom = paragraph.borders.find((border) => border.edge === 'bottom');
  const boxEndPt = paragraph.inkBounds.yPt + paragraph.inkBounds.heightPt;
  // The bottom stroke is centred on the box edge and ends at the frame bottom.
  const addedPt = lastOfFrame
    ? Math.max(0, frame.yPt + frame.heightPt - (bottom?.widthPt ?? 0) / 2 - boxEndPt) : 0;
  const lower = (point: PointPt): PointPt => ({ ...point, yPt: point.yPt + addedPt });
  const borders = addedPt === 0 ? paragraph.borders : paragraph.borders.map((border) =>
    border.edge === 'bottom' ? { ...border, from: lower(border.from), to: lower(border.to) }
      : border.edge === 'left' || border.edge === 'right' ? { ...border, to: lower(border.to) } : border);
  const inkBounds = { ...paragraph.inkBounds, heightPt: paragraph.inkBounds.heightPt + addedPt };
  const halfPt = (edge: string): number => (borders.find((border) => border.edge === edge)?.widthPt ?? 0) / 2;
  const xs = [frame.xPt, frame.xPt + frame.widthPt, inkBounds.xPt, inkBounds.xPt + inkBounds.widthPt,
    ...borders.flatMap((border) => [border.from.xPt, border.to.xPt])];
  const left = Math.min(...xs) - halfPt('left');
  const top = frame.yPt - halfPt('top');
  return {
    ...paragraph, borders, inkBounds,
    clipBounds: {
      xPt: left,
      yPt: top,
      widthPt: Math.max(...xs) + halfPt('right') - left,
      heightPt: frame.yPt + frame.heightPt - top,
    },
  };
}

export const WORD_EXACT_LINE_HIGHLIGHT = defineCompatibilityRule({
  id: 'word-exact-line-highlight',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-037-run-decoration',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.15 colours the background of a highlighted run and does not give its height. Word for Windows and Word for Mac (public specimen docx-037 A) end the highlight at the box of a line with exact spacing: on exact 12pt lines the highlights of 9pt and of 12pt runs, whose font boxes are taller, are the same 12pt band, and the bands of consecutive lines meet without covering each other. On an exact line taller than the font box, which was not measured, the highlight keeps the font box.',
});

/** `word-exact-line-highlight`: the font box of a run inside its exact line. */
export function wordExactLineHighlightBand(
  fontBox: Readonly<{ yPt: number; heightPt: number }>, line: Readonly<{ topPt: number; advancePt: number }>,
): { yPt: number; heightPt: number } {
  const topPt = Math.max(fontBox.yPt, line.topPt);
  const endPt = Math.min(fontBox.yPt + fontBox.heightPt, line.topPt + line.advancePt);
  return endPt > topPt ? { yPt: topPt, heightPt: endPt - topPt } : fontBox;
}

export const WORD_BORDERED_FRAME_TEXT_CLEARANCE = defineCompatibilityRule({
  id: 'word-bordered-frame-text-clearance',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-049-frames-floating-table',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.11 gives w:hSpace as the distance between a frame and the text around it and does not say that side borders, which Word draws outside the frame width (`word-paragraph-box-side-reach`), count. Word for Windows (public specimen docx-049, box borders w:sz 4, w:space 0) starts the text on the right of F1 (w:hSpace 283) 16.27pt from the frame, which is 14.15pt and 2.1pt, and that of F4 (no w:hSpace) 2.06pt from it: the outer edge of the side border, 1.5pt and the 0.5pt stroke, plus w:hSpace. So w:hSpace starts at the outer edge of a side border that stands outside the frame. The left side is taken to do the same, and another w:space to move the border and the text with it. A frame without side borders keeps its own edge (docx-083). Drop caps, and borders of frames above and below, were not measured and keep the frame edge.',
});

/** `word-bordered-frame-text-clearance`: the exclusion of a frame widened by
 * what its side borders stand outside it. */
export function wordBorderedFrameExclusion(
  exclusion: LayoutRect, frame: LayoutRect, members: readonly ParagraphLayout[],
): LayoutRect {
  let leftPt = 0;
  let rightPt = 0;
  for (const border of members.flatMap((member) => member.borders)) {
    if (border.edge === 'left') leftPt = Math.max(leftPt, frame.xPt - border.from.xPt + border.widthPt / 2);
    if (border.edge === 'right') {
      rightPt = Math.max(rightPt, border.from.xPt + border.widthPt / 2 - frame.xPt - frame.widthPt);
    }
  }
  return leftPt === 0 && rightPt === 0 ? exclusion : Object.freeze({
    ...exclusion, xPt: exclusion.xPt - leftPt, widthPt: exclusion.widthPt + leftPt + rightPt,
  });
}

/** `word-paragraph-box-side-reach`: how far each side of a paragraph box lies
 * outside its text area, before any w:space. */
export const WORD_PARAGRAPH_BOX_SIDE_REACH_PT = 1.5;

export const WORD_PARAGRAPH_BOX_GAP = defineCompatibilityRule({
  id: 'word-paragraph-box-gap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'paragraph-box-gap-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.24 puts identical neighbours in one set of borders and §17.3.1.31 shades the contents of one paragraph; neither says what happens to the space between two such paragraphs (§17.3.1.33). Windows Word 16.0.20625 controls (119 cases of Arial 11 in compatibility modes 15, 14 and 12, and in mode 15 with doNotUseHTMLParagraphAutoSpacing; 87 more in modes 15 and 14) paint it: the upper paragraph\'s box runs through its own space after, the lower one\'s through the remainder of the gap. With text bottom at 97.7pt, after 6 and before 12 change colour at 103.7, after 12 and before 6 at 109.7, after 0 and before 12 at 97.7; the additive gap of doNotUseHTMLParagraphAutoSpacing changes at 103.7 and ends at 115.7; a contextualSpacing side loses its own part. A border group (same borders) carries its side borders and any shading through the gap. Two shaded paragraphs without borders do so when their left and right edges, less a hanging indent, are the same, whatever the two colours (white and pattern fills count, a clear auto fill does not) and the styles; an indent 1pt apart, a first-line-only difference aside, leaves the whole gap unpainted, as do an unshaded neighbour, different borders, a border on one side only and a table between. A between rule stands below the space after, with its w:space on both sides, and the upper box ends at it: after 6, before 12 and w:space 4 put the rule at 113.1, after 12 and before 6 at 119.1. pageBreakBefore on the lower paragraph closes both boxes. A natural page end does not: the upper box keeps its part below the last line and the lower one starts above the top margin (66.4pt for a 72pt margin). The same holds in table cells, notes, headers, text boxes and frames, except at a between rule: in a cell and in a frame Word leaves the 4pt w:space above the rule unfilled, and the frame shows no bottom rule (one control each, modes 15, 14 and omitted for the frame). The library does not follow this exception. The library leaves unpainted the gap of a border group whose indents differ but which it does not split (word-paragraph-border-flow-reservation; Word closes both boxes there). Not covered: an unshaded paragraph with only side borders, which Word extends over its own spacing beside any neighbour, and the last paragraph of a text box, which Word extends to the box bottom.',
});

export const WORD_PARAGRAPH_NONE_BORDER_SPACE = defineCompatibilityRule({
  id: 'word-paragraph-none-border-space',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-none-border-space',
    application: 'Microsoft Word',
    version: 'Microsoft 365 (16.0.20625)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.2 ST_Border gives `none` and `nil` the same meaning (no border), and §17.3.4 CT_Border says nothing about the w:space of either. Windows Word 16.0.20625 controls (#2545: Calibri 11, single lines, compatibility modes 14 and 15) keep the w:space of a paragraph border edge of w:val="none" (with w:sz="0" or no w:sz) and reserve it exactly as for a zero-width visible border: top and bottom w:space 10, 20 and 31 add 10, 20 and 31pt above and below the paragraph, a top-only or bottom-only edge adds only its own side, the top space applies at the top of the first page, inside a table cell, and from a paragraph style, and nothing is painted. In a cell the space stands above and below the text as in the body (public specimen docx-139 G, Word for Windows: 12pt above and 12pt below). Two adjacent paragraphs with identical `none` w:space 10 top and bottom edges form one border group (space above the first and below the second, none between), as identical single borders do; `none` w:space 10 followed by `none` w:space 20 are separate groups. A `none` edge without w:space, a `nil` edge with w:space 10, and a style\'s single w:space 10 border cleared by a direct `none` edge without w:space or by `nil` take no space. The library keeps w:space only on `none` pBdr edges (the parser stores `nil` with space 0) and charges a top or bottom `none` edge its w:space in body and table-cell flow, never painting it. Border-group matching (§17.3.1.24) now lets a top or bottom `none` edge with w:space make a paragraph groupable and compares its w:space with the neighbour\'s; frame (w:framePr) groups share that grouping predicate, but their own flow model (no top reservation, centred-stroke bottom extent) still gives a `none` edge no space. Left, right and between `none` edges are unchanged: they take no space and compare in grouping as absent edges, whatever their w:space (Word moves nothing for a left or right `none` edge; a `none` between edge was not measured). Run w:bdr, table and page borders are unchanged, and shading does not extend over a `none` edge\'s space (not measured).',
});

/** `word-track-change-author-palette`, in order of first appearance. */
export const WORD_TRACK_CHANGE_AUTHOR_COLORS = Object.freeze([
  '#D13438',
  '#0078D4',
  '#5C2E91',
  '#498205',
  '#CC3595',
  '#7160E8',
  '#038387',
  '#6D5700',
  '#CF0F1F',
  '#4E6AED',
  '#B146C2',
  '#394146',
  '#0B6A0B',
] as const);

/** `word-track-change-author-palette`: a revision without an author. */
export const WORD_TRACK_CHANGE_NO_AUTHOR_COLOR = '#605E5C';

/** `word-track-change-decoration`: a move, whatever its author. */
export const WORD_TRACK_CHANGE_MOVE_COLOR = '#2C6234';

export const WORD_TRACK_CHANGE_BAR = defineCompatibilityRule({
  id: 'word-track-change-bar',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'track-change-decoration-controls',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.13 defines no display of revisions. Windows Word 16.0.20625 (default track-changes options, PDF export with markup) draws a black bar 0.72pt wide in the margin where the lines of the page start, beside every line that contains revised text and none beside the others: lines of the body, headers, footers, footnotes, endnotes and table rows, and of text boxes on the line or floating anywhere on the page, always in the margin of the page. The bar of a table line covers that line at its place on the page, once for the two revised cells of the row, and joins the bar of the line above it. It starts at half the margin and at most 36pt before the text: 24.96pt from the page edge in a margin of 50.04pt, 36.00 in 72pt, 54.00 in 90pt (in a vertical section too), 108.02 in 144pt. In a tbRl section the bars of the body and of its footnotes are horizontal, in the top margin above their lines. Its horizontal header and footer and its tables, which are laid out upright, have no bar beside their lines; for the header line and for the table line Word draws one short stray piece in the top margin, which matches neither the line nor its cell or row, and which the library omits. The library draws a bar 0.75pt wide at the same place. Not measured, library policy: several columns (one bar position for all), rotated text of a cell or text box (the extent of its line on the page), and lines that are clipped away (no bar; a line cut in part has its whole bar).',
});

const NO_TRACK_CHANGE_DECORATION = Object.freeze({
  underline: false,
  strike: false,
  double: false,
});
const INSERTION_TRACK_CHANGE_DECORATION = Object.freeze({
  underline: true,
  strike: false,
  double: false,
});
const DELETION_TRACK_CHANGE_DECORATION = Object.freeze({
  underline: false,
  strike: true,
  double: false,
});
const MOVE_TO_TRACK_CHANGE_DECORATION = Object.freeze({
  underline: true,
  strike: false,
  double: true,
});
const MOVE_FROM_TRACK_CHANGE_DECORATION = Object.freeze({
  underline: false,
  strike: true,
  double: true,
});

export function wordTrackChangeDecoration(
  kind: string | null | undefined,
): Readonly<{ underline: boolean; strike: boolean; double: boolean }> {
  // `word-track-change-decoration`: `moveFrom` and `moveTo` are the two halves
  // of a move here; an unpaired container arrives as a deletion or insertion
  // (track-changes.ts trackChangeMarkup).
  if (kind === 'moveTo') return MOVE_TO_TRACK_CHANGE_DECORATION;
  if (kind === 'moveFrom') return MOVE_FROM_TRACK_CHANGE_DECORATION;
  if (kind === 'insertion') return INSERTION_TRACK_CHANGE_DECORATION;
  if (kind === 'deletion') return DELETION_TRACK_CHANGE_DECORATION;
  return NO_TRACK_CHANGE_DECORATION;
}

export const WORD_TEXT_BOX_CONTENT_CLIP = defineCompatibilityRule({
  id: 'word-text-box-content-clip',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'cell-content-clip-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §20.4.2.37 / §21.1.2.1.1 define the text-box insets but no clip. Windows Word 16.0.20625 clips a fixed-size (noAutofit, which §21.1.2.1.2 also implies when bodyPr names no auto-fit) horizontal DrawingML text box to one box: horizontally the whole shape (a 300pt box with 2.83pt left and right insets clips at its edges, not at the insets), vertically inside the top and bottom insets (28.35pt and 2.83pt). A picture raised past the first line is cut at the top inset; one lowered past the last line is drawn while it stays above the bottom inset. The clip is the box, not the line, as for table cells (word-cell-content-clip). The clip edges lie a further half outline (0.25pt) inside; the library clips at the shape edge. Library scope: vertical text boxes, VML text boxes and autofit boxes keep their established clip (unmeasured).',
});

/** WORD_TEXT_BOX_CONTENT_CLIP: the clip of a horizontal DrawingML text box,
 * from its shape bounds and its inner (inset) bounds. */
export function wordTextBoxContentClipBounds<Rect extends Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>>(
  shapeBounds: Rect,
  innerBounds: Rect,
): Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }> {
  void WORD_TEXT_BOX_CONTENT_CLIP;
  return { xPt: shapeBounds.xPt, yPt: innerBounds.yPt, widthPt: shapeBounds.widthPt, heightPt: innerBounds.heightPt };
}

export const WORD_UNWRAPPED_TEXT_BOX_PARENT_CONTAINER = defineCompatibilityRule({
  id: 'word-unwrapped-text-box-parent-container',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.1347',
  },
  description: 'ECMA-376 §20.1.10.85 ST_TextWrappingType none lets words spill out of the bounding rectangle. [MS-OI29500] §2.1.1347: Word lets the text flow to the maximum width of the shape\'s anchor\'s parent container (for example a page column or a page) and then draws the bounding box around the text. A line of a horizontal unwrapped text body (bodyPr wrap="none", not stacked WordArt) therefore breaks only where it would otherwise be wider than its anchor\'s column less the box\'s left and right insets, whatever the box\'s own width.',
});

/** WORD_UNWRAPPED_TEXT_BOX_PARENT_CONTAINER: the widest text band a
 * horizontal unwrapped body sets its lines in, from its anchor's parent
 * container width and its left and right insets. */
export function wordUnwrappedTextBoxMaximumBandPt(
  containerWidthPt: number,
  inlineInsetsPt: number,
): number {
  void WORD_UNWRAPPED_TEXT_BOX_PARENT_CONTAINER;
  return Math.max(0, containerWidthPt - inlineInsetsPt);
}

export const WORD_FLIPPED_SHAPE_TEXT = defineCompatibilityRule({
  id: 'word-flipped-shape-text',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §20.1.7.6 flips a shape and does not say what becomes of its text. Windows Word mirrors no glyph: a horizontal flip only moves the text rectangle of the preset (§20.1.9.22) with the outline, and a vertical flip turns the text by half a turn about the centre of the shape, with the text rectangle flipped first. The text of a triangle turned over so stands in the lower half of the box, where the rectangle of the unflipped triangle is, and runs past the outline. Controls: right arrow and right triangle with flipH, triangle with flipV, each also turned by 0, 30, 90 and 180 degrees in part, zero insets. Not measured: vertical flips of presets whose text rectangle is not symmetric from left to right, and of vertical text, which keeps its direction (stacked WordArt excepted).',
});

export const WORD_UNWRAPPED_TEXT_BOX_EXTENT = defineCompatibilityRule({
  id: 'word-unwrapped-text-box-extent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §20.1.10.85 none does not say which width the box itself keeps. Windows Word draws a horizontal unwrapped text box (bodyPr wrap="none", and VML mso-wrap-style:none) as wide as its widest line plus its left and right insets, wider or narrower than the stored extent, whatever the autofit: noAutofit, normAutofit, spAutoFit, and VML with and without mso-fit-shape-to-text (modes 14 and 15, stored 100pt, lines of about 40 and 145pt). The height stays the stored one except under spAutoFit or mso-fit-shape-to-text. A box placed by an offset keeps its left edge whatever the alignment of its text; wp:align and mso-position-horizontal left, center and right align the new width, and text around a wrapSquare box keeps clear of the new width. The lines are aligned within the new box. Measured on floating rectangles, and limited to them (prstGeom rect, v:rect and a text box shape); an inline rectangle takes the same rule. Not measured, and only grown under spAutoFit as before: every other outline, vertical, turned and grouped boxes; a box with a table or a tab does not shrink, and a box without text keeps its stored width.',
});

export const LIBRARY_UNWRAPPED_VERTICAL_TEXT_BOX_COLUMN_HEIGHT = defineCompatibilityRule({
  id: 'library-unwrapped-vertical-text-box-column-height',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/textbox-vertical-render.test.ts#breaks a vertical unwrapped body at its column height (library policy)',
  },
  description: 'Library policy, no Office measurement: [MS-OI29500] §2.1.1347 gives a width limit only. A vertical unwrapped text body (bodyPr wrap="none" with vert, vert270, eaVert or mongolianVert), whose lines run down the page, takes the same bound along its own line axis: a line breaks only where it would otherwise be longer than its anchor\'s column height less the box\'s top and bottom insets.',
});

/** LIBRARY_UNWRAPPED_VERTICAL_TEXT_BOX_COLUMN_HEIGHT: the longest text band a
 * vertical unwrapped body sets its lines in. */
export function libraryUnwrappedVerticalTextBoxMaximumBandPt(
  containerHeightPt: number,
  inlineInsetsPt: number,
): number {
  void LIBRARY_UNWRAPPED_VERTICAL_TEXT_BOX_COLUMN_HEIGHT;
  return Math.max(0, containerHeightPt - inlineInsetsPt);
}

export const WORD_RUN_TEXT_EFFECTS = defineCompatibilityRule({
  id: 'word-run-text-effects',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-037-run-decoration',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows and macOS',
  },
  description: 'ECMA-376 §17.3.2.23 outline, §17.3.2.31 shadow, §17.3.2.13 emboss and §17.3.2.18 imprint name an appearance only (a one pixel outline of each glyph; a shadow beneath the text; text raised off or pressed into the page). Their geometry is taken from the glyph operations of the Windows and Mac Word PDF exports of public specimen docx-037 section E (black 9 pt text): outline strokes each glyph, never filled, with round joins, 0.14 pt wide on Windows (0.24 pt, one 1/300 in unit, on Mac); shadow paints a 0.753 grey (C0C0C0) copy 0.36 pt right and down (Mac 0.48 pt) and then the glyph in the run colour; emboss paints a 0.6 grey (999999) copy at the glyph origin, a run-colour copy two 0.96 pt steps up and left and then the glyph one step up and left; imprint paints a run-colour copy two 0.96 pt steps down and right, the grey copy at the origin and then the glyph one step down and right. Glyph advances are unchanged; a run boundary where only the effects change delimits shaping as any other paint difference does (text-sequence formattingKey). Windows is followed where the two differ. Library reading of a single observation: the lengths are kept proportional to the run em (one size measured), the grey copies are the run colour carried that share of the way towards white (Word greys for black text; coloured text unmeasured), the outline never paints thinner than one device pixel (the specification text), and the specification-forbidden combinations resolve as emboss or imprint alone, emboss winning over imprint (unmeasured).',
});

export const WORD_RUN_SHADOW_RIGHT = defineCompatibilityRule({
  id: 'word-run-shadow-right',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.93',
  },
  description: 'ECMA-376 §17.3.2.31 casts a run shadow beneath the text and to its right for left-to-right text and to its left for right-to-left text; Word always casts it beneath and to the right, whatever the direction of the text ([MS-OI29500] §2.1.93(a)).',
});

export const WORD_PICTURE_OUTLINE_OUTSIDE = defineCompatibilityRule({
  id: 'word-picture-outline-outside',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/paint/picture-outline.test.ts#lies outside the picture and reaches one device pixel under it',
  },
  description: 'ECMA-376 §20.1.2.2.24 knows a line centred on its edge or inset (a:ln@algn ctr, in), but none outside it. Word draws the line of a DrawingML picture (pic:spPr/a:ln) wholly outside the picture, with its centre half its width out on every side, and gives it no room in the layout. Evidence (observed Office behaviour): PDF exports of Word for Microsoft 365 on Windows for the 24 of 1457 surveyed documents that have such a line; the 74 of their 81 lines that could be located in the PDFs all lie so, at widths from 0.5pt to 6pt, on inline, anchored, grouped, cropped and dashed cases, and also where algn is ctr. Synthetic controls exported from Word for Windows (0, 6 and 12pt lines on rectangular inline pictures) agree and show the line cut at the edges of table cells and text boxes. Around a picture cut by another geometry the line follows that geometry: one surveyed picture (snip2DiagRect); other shapes follow PowerPoint. algn="in" does not occur in the survey; ignoring it follows PowerPoint, measured with controls.',
});

const OUTLINE_WIDTH_EM = 0.14 / 9;
const SHADOW_OFFSET_EM = 0.36 / 9;
const RELIEF_STEP_EM = 0.96 / 9;
const SHADOW_TINT = 0.753;
const RELIEF_TINT = 0.6;

/** The retained geometry of a run's §17.3.2.13/.18/.23/.31 effects at
 * `fontSizePt` ({@link WORD_RUN_TEXT_EFFECTS}), or `undefined` when none is
 * on. Emboss or imprint excludes outline and shadow, and emboss imprint. The
 * shadow falls to the right in either direction ({@link WORD_RUN_SHADOW_RIGHT}). */
export function wordRunTextEffects(
  effects: DocxRunEffects | undefined,
  fontSizePt: number,
): RetainedTextEffects | undefined {
  if (!effects) return undefined;
  if (effects.emboss || effects.imprint) {
    const stepPt = RELIEF_STEP_EM * fontSizePt;
    return { relief: { kind: effects.emboss ? 'emboss' : 'imprint', stepPt, tint: RELIEF_TINT } };
  }
  if (!effects.outline && !effects.shadow) return undefined;
  const shadowPt = SHADOW_OFFSET_EM * fontSizePt;
  return {
    ...(effects.outline ? { outlineWidthPt: OUTLINE_WIDTH_EM * fontSizePt } : {}),
    ...(effects.shadow ? { shadow: {
      offset: { xPt: shadowPt, yPt: shadowPt },
      tint: SHADOW_TINT,
    } } : {}),
  };
}
