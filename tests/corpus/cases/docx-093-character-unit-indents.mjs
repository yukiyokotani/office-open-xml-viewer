import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';

// Paragraph indents in character units (w:ind firstLineChars, hangingChars,
// leftChars/startChars, rightChars), with no point companions, so Word must
// compute every indent from its character unit. Normal is 9 pt; the caption
// paragraphs are 8 pt (mark and text), so the size each axis uses is visible:
//   A. No character grid. A1 first line 10 units of a 9 pt paragraph, A2 the
//      same on an 8 pt paragraph, A3 left 10 units on an 8 pt paragraph, A4
//      left 5 and hanging 5 units, A5 right 10 units (right-aligned), A6 a
//      style's 10-unit left indent cancelled by a direct leftChars="0" in
//      favour of a direct point indent.
//   B. linesAndChars grid with charSpace -2048 (cells 0.5 pt narrower): B1
//      first line 10 units, B2 left 10 units.
// Each paragraph names where its text should start.
const { colStart, LINE } = DOCX;
const at = DOCX.rowLine;
const para = (lines, attrs, extra = {}) => ({
  kind: 'p', lines, ind: Object.fromEntries(Object.entries(attrs).map(([k, v]) => [`w:${k}`, v])), ...extra,
});
const caption = (text) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1 });
const GRID = `<w:docGrid w:type="linesAndChars" w:linePitch="${LINE}" w:charSpace="-2048"/>`;
const INDENTED = '<w:style w:type="paragraph" w:styleId="Indented"><w:name w:val="Indented"/><w:basedOn w:val="Normal"/>'
  + '<w:pPr><w:ind w:leftChars="1000"/></w:pPr></w:style>';

export default {
  id: 'docx-093',
  slug: 'character-unit-indents',
  format: 'docx',
  title: 'Indents in character units',
  covers: [
    'word/document.xml|w:ind@w:firstLineChars',
    'word/document.xml|w:ind@w:hangingChars',
    'word/document.xml|w:ind@w:leftChars',
    'word/document.xml|w:ind@w:rightChars',
    'word/document.xml|w:docGrid@w:type=linesAndChars',
    'word/document.xml|w:docGrid@w:charSpace',
    'word/styles.xml|w:pPr>w:ind',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-093',
      title: 'Indents in character units',
      verify: [
        'Verify: each paragraph starts where its text says; a',
        'unit is the size of the first character for the first',
        'line, the Normal size (9 pt) for left and right indents.',
      ],
    }),
    { ...caption('A. No character grid'), at: at(2), before: 0 },
    para(['A1: first line 10 units of 9 pt = 90 pt in; this', 'second line starts at the margin.'], { firstLineChars: 1000 }),
    para(['A2: first line 10 units of 8 pt = 80 pt in; this', 'second line starts at the margin.'], { firstLineChars: 1000 }, { style: 'caption', before: 1 }),
    para(['A3: left 10 units of the 9 pt Normal size = 90 pt,', 'on an 8 pt paragraph: both lines.'], { leftChars: 1000 }, { style: 'caption', before: 1 }),
    para(['A4: left 5 + hanging 5 units: this first line', 'starts at 45 pt, this second line at 90 pt.'], { leftChars: 500, hangingChars: 500 }, { before: 1 }),
    para(['A5: right 10 units = 90 pt from the right margin:', 'both right-aligned lines end there.'], { rightChars: 1000 }, { jc: 'right', before: 1 }),
    para([`A6: style left 10 units cancelled by leftChars 0:`, `both lines start at ${colStart(2) / 20} pt, column 2.`],
      { leftChars: 0, left: colStart(2) }, { pStyle: 'Indented', before: 1 }),
    { kind: 'section', type: 'continuous', docGrid: GRID },
    caption('B. linesAndChars grid, charSpace -2048: 8.5 pt cells'),
    para(['B1: first line 10 cells of 8.5 pt = 85 pt in; this', 'second line starts at the margin.'], { firstLineChars: 1000 }),
    para(['B2: left 10 cells of 8.5 pt = 85 pt: both lines.', 'Compare with A1 and A3 at 90 pt.'], { leftChars: 1000 }, { before: 1 }),
  ], { styles: INDENTED }),
};
