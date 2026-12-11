import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Table grid columns without a width (w:gridCol with no w:w, ECMA-376
// §17.4.16) in a table as wide as the text area (w:tblW 100 %). Each table
// has a heading row that spans both columns and two rows of two cells.
//   A. Fixed layout; the first cell of each row asks for 25 % (w:tcW), the
//      second for nothing. The first column takes a quarter of the table and
//      the second the rest.
//   B. The same with autofit layout.
//   C. The same without w:tblLayout.
//   D. Fixed layout, no cell width at all: the columns are equal.
// A consumer that scales the sized column up to the table width gives the
// first column the whole table and leaves the second at zero.
const BORDER = '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
  + '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
  + '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>';
const QUARTER = '<w:tcW w:w="1250" w:type="pct"/>';
const tc = (text, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p><w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p></w:tc>`;
const table = (layout, firstWidth) => ({
  kind: 'raw',
  height: 3,
  xml: '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>'
    + `<w:tblBorders>${BORDER}</w:tblBorders>`
    + (layout ? `<w:tblLayout w:type="${layout}"/>` : '')
    + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>'
    + '</w:tblPr><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>'
    + `<w:tr>${tc('Heading across both columns', '<w:gridSpan w:val="2"/>')}</w:tr>`
    + ['One', 'Two'].map((label) => `<w:tr>${tc(label, firstWidth)}${tc('The second column takes what the first leaves.')}</w:tr>`).join('')
    + '</w:tbl>',
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

export default {
  id: 'docx-100',
  slug: 'table-unsized-grid-columns',
  format: 'docx',
  title: 'Unsized grid columns',
  covers: [
    'word/document.xml|w:tblGrid>w:gridCol',
    'word/document.xml|w:tcW@w:type=pct',
    'word/document.xml|w:tblW@w:type=pct',
    'word/document.xml|w:tblLayout@w:type=autofit',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-100',
      title: 'Unsized grid columns',
      verify: [
        'Verify: every table is as wide as the text area. In A, B',
        'and C the rule between the columns stands a quarter of',
        'the way across; in D it stands in the middle.',
      ],
    }),
    caption('A. Fixed layout, first cell 25 %', 0),
    table('fixed', QUARTER),
    caption('B. Autofit layout, first cell 25 %'),
    table('autofit', QUARTER),
    caption('C. No layout element, first cell 25 %'),
    table('', QUARTER),
    caption('D. Fixed layout, no cell width'),
    table('fixed', ''),
  ]),
};
