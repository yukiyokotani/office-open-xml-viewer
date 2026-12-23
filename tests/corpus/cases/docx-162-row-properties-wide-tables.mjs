import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// Rows that repeat the properties of their table, and tables wider than the
// text (ECMA-376 §17.4.50, §17.4.61, §17.4.63). Every table is an AutoFit
// table with two cells of equal preferred width; the saved grid makes the
// second column far wider than the first.
//   A. No row property: Word lays out two equal columns.
//   B. As A; every row repeats the alignment of the table and has an
//      exception with cell margins only. Word lays out the same columns.
//   C. A centred table two gutters wider than the text: Word keeps its width,
//      so it stands one gutter outside on both sides.
//   D. The same width, right-aligned: it ends at the right edge of the text.
const { GUTTER, LIVE_W, span } = DOCX;
const WIDE = LIVE_W + 2 * GUTTER;
const RULES = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((n) => `<w:${n} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const NO_MARGINS = '<w:tblCellMar>' + ['top', 'left', 'bottom', 'right']
  .map((n) => `<w:${n} w:w="0" w:type="dxa"/>`).join('') + '</w:tblCellMar>';
const table = ({ width, jc, rows, repeated = false }) => ({
  kind: 'raw',
  xml: `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:jc w:val="${jc}"/>${RULES}`
    + `<w:tblLayout w:type="autofit"/>${NO_MARGINS}</w:tblPr>`
    + `<w:tblGrid><w:gridCol w:w="${span(1, 1)}"/><w:gridCol w:w="${span(2, 4)}"/></w:tblGrid>`
    + rows.map((cells) => `<w:tr>${repeated ? `<w:tblPrEx>${NO_MARGINS}</w:tblPrEx><w:trPr><w:jc w:val="${jc}"/></w:trPr>` : ''}`
      + cells.map((value) => `<w:tc><w:tcPr><w:tcW w:w="${width / 2}" w:type="dxa"/></w:tcPr>`
        + `${p(`<w:ind w:left="${GUTTER}"/>`, r(value))}</w:tc>`).join('') + '</w:tr>').join('')
    + '</w:tbl>',
});
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], before: 1, after: 1 });
const ROWS = [['Kilometre', '1000 metres'], ['Hectare', '10 000 square metres']];

export default {
  id: 'docx-162',
  slug: 'row-properties-wide-tables',
  format: 'docx',
  title: 'Repeated row properties and tables wider than the text',
  covers: [
    'word/document.xml|w:trPr>w:jc',
    'word/document.xml|w:tblPrEx>w:tblCellMar',
    'word/document.xml|w:tblPr>w:tblW',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-162',
      title: 'Rows and widths',
      verify: [
        'Verify: every table has two equal columns. A and B',
        'are the same. C passes both edges of the text by the',
        'same length, D only the left one, by twice as much.',
      ],
    }),
    caption('A. Centred table'),
    table({ width: LIVE_W, jc: 'center', rows: ROWS }),
    caption('B. Every row repeats the properties of the table'),
    table({ width: LIVE_W, jc: 'center', rows: ROWS, repeated: true }),
    caption('C. Centred table, 10 mm wider than the text'),
    table({ width: WIDE, jc: 'center', rows: ROWS }),
    caption('D. Right-aligned table, 10 mm wider than the text'),
    table({ width: WIDE, jc: 'right', rows: ROWS }),
    { kind: 'p', lines: ['This sentence follows the tables.'], before: 1 },
  ]),
};
