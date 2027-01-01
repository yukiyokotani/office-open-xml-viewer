import { COLOR, DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A nested table (ECMA-376 §17.4.37) wider than the cell that holds it. The
// specification does not say whether the cell cuts it. Word paints it past the
// cell where it is the first thing in the cell, and cuts it at the cell edge
// where anything stands before it. Each nested table has two columns: the
// left one lies inside its cell, the right one wholly past it.
//   A. The nested table opens the cell: both columns are painted.
//   B. After a paragraph: the right column is cut.
//   C. Two nested tables with a paragraph between them: the first is painted
//      whole, the second is cut.
//   D. As A, in a row of exact height: the right column is cut.
const { LINE, GUTTER } = DOCX;
const CELL = DOCX.colStart(2);
const RULES = (color) => '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((n) => `<w:${n} w:val="single" w:sz="8" w:space="0" w:color="${color}"/>`).join('') + '</w:tblBorders>';
const NO_MARGINS = '<w:tblCellMar>' + ['top', 'left', 'bottom', 'right']
  .map((n) => `<w:${n} w:w="0" w:type="dxa"/>`).join('') + '</w:tblCellMar>';
const table = (cells, width, color, rowPr = '') => `<w:tbl><w:tblPr><w:tblW w:w="${cells.length * width}" w:type="dxa"/>`
  + `${RULES(color)}<w:tblLayout w:type="fixed"/>${NO_MARGINS}</w:tblPr>`
  + `<w:tblGrid>${`<w:gridCol w:w="${width}"/>`.repeat(cells.length)}</w:tblGrid><w:tr>${rowPr}`
  + cells.map(({ xml, fill }) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>`
    + `${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}</w:tcPr>${xml}</w:tc>`).join('')
  + '</w:tr></w:tbl>';
const text = (value) => p(`<w:ind w:left="${GUTTER}"/>`, r(value));
const NESTED = table([{ xml: text('Inside') }, { xml: text('Past the cell'), fill: COLOR.accent }], CELL, COLOR.accent);
const outer = (content, rowPr) => ({
  kind: 'raw', xml: table([{ xml: content }, { xml: p('') }], CELL, '000000', rowPr),
});
const EXACT = `<w:trPr><w:trHeight w:val="${3 * LINE}" w:hRule="exact"/></w:trPr>`;
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], before: 1, after: 1 });

export default {
  id: 'docx-159',
  slug: 'nested-table-past-its-cell',
  format: 'docx',
  title: 'Nested table wider than its cell',
  covers: [
    'word/document.xml|w:tc>w:tbl',
    'word/document.xml|w:trHeight@w:hRule=exact',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-159',
      title: 'Table past its cell',
      verify: [
        'Verify: a colored cell, "Past the cell", stands',
        'in the right column only in A and beside the',
        'first inner table of C. B and D show none.',
      ],
    }),
    caption('A. The inner table opens the cell'),
    outer(NESTED + text('After')),
    caption('B. The inner table follows a paragraph'),
    outer(text('Before') + NESTED + text('After')),
    caption('C. Two inner tables'),
    outer(NESTED + text('Between') + NESTED + text('After')),
    caption('D. As A, in a row of exact height'),
    outer(NESTED + text('After'), EXACT),
    { kind: 'p', lines: ['This sentence follows the tables.'], before: 1 },
  ]),
};
