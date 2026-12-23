import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// Tab stops at and past the end of the line (ECMA-376 §17.3.1.37), mode 15.
//   A. The right indent ends the line in column 1, the stop is at column 3:
//      Word uses it, and the text after the tab runs to the text margin.
//   B. The same stop in a cell as wide as column 1: the tab takes a line of
//      its own and its text starts the line below.
//   C. The stop at the right edge of the cell: with text after the tab as B;
//      a tab that no text follows stays on the line.
//   D. A right stop: the spaces at the end of the second row's length stand
//      behind the stop, so both lengths end at the same place.
const { colStart, colEnd, LIVE_W } = DOCX;
const CELL = colEnd(1);
const RULES = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((n) => `<w:${n} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const table = (stop, texts) => ({
  kind: 'raw',
  xml: `<w:tbl><w:tblPr><w:tblW w:w="${CELL * texts.length}" w:type="dxa"/>${RULES}<w:tblLayout w:type="fixed"/>`
    + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
    + `<w:tblGrid>${texts.map(() => `<w:gridCol w:w="${CELL}"/>`).join('')}</w:tblGrid><w:tr>`
    + texts.map((parts) => `<w:tc><w:tcPr><w:tcW w:w="${CELL}" w:type="dxa"/></w:tcPr>`
      + `${p(`<w:tabs><w:tab w:val="left" w:pos="${stop}"/></w:tabs>`, parts.map((part) => (part === '\t' ? '<w:r><w:tab/></w:r>' : r(part))).join(''))}</w:tc>`).join('')
    + '</w:tr></w:tbl>',
});
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], before: 1, after: 1 });

export default {
  id: 'docx-164',
  slug: 'tab-stops-past-line-end',
  format: 'docx',
  title: 'Tab stops at and past the end of the line',
  covers: [
    'word/document.xml|w:tabs>w:tab',
    'word/document.xml|w:tab@w:val=left',
    'word/document.xml|w:tab@w:val=right',
    'word/document.xml|w:ind@w:right',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-164',
      title: 'Stops past the end',
      verify: [
        'Verify: A has its length on the first line, at column 3.',
        'B and the first cell of C have it on the third line; the',
        'other cell of C is one line. In D the lengths end alike.',
      ],
    }),
    caption('A. Right indent before the stop'),
    {
      kind: 'p', tabs: [['left', colStart(3)]], ind: { 'w:right': LIVE_W - CELL },
      text: 'Distance\t42.195 kilometres are one marathon and 21.0975 kilometres are a half marathon.',
    },
    caption('B. Stop past the edge of the cell'),
    table(colStart(3), [['Distance', '\t', '42.195 km'], ['Half', '\t', '21.0975 km']]),
    caption('C. Stop at the edge of the cell'),
    table(CELL, [['Distance', '\t', '42.195 km'], ['Distance', '\t']]),
    caption('D. Spaces at the end of right-aligned text'),
    { kind: 'p', tabs: [['right', colEnd(2)], ['left', colStart(3)]], text: 'Marathon\t42.195 km\tone race' },
    { kind: 'p', tabs: [['right', colEnd(2)], ['left', colStart(3)]], text: 'Half marathon\t21.0975 km   \thalf a race' },
  ]),
};
