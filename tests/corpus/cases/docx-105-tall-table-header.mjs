import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// Unlike docx-035, the body row fits a fresh page only without a copy of
// the header. Repeating it leaves room for just 12 of the 16 paragraphs.
const width = DOCX.span(1, 4);
const row = (properties, content) => `<w:tr><w:trPr>${properties}</w:trPr>`
  + `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;

export default {
  id: 'docx-105',
  slug: 'tall-table-header',
  format: 'docx',
  title: 'Tall table header',
  covers: [
    'word/document.xml|w:trPr>w:tblHeader',
    'word/document.xml|w:trPr>w:cantSplit',
    'word/document.xml|w:trHeight@w:hRule=exact',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-105',
      title: 'Tall table header',
      verify: ['Verify: all 16 numbered lines and the paragraph', 'after the table are visible.'],
    }),
    { kind: 'raw', xml: `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
      + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
      + `<w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>`
      + row(`<w:trHeight w:val="${48 * DOCX.LINE}" w:hRule="exact"/><w:tblHeader/>`, p('', r('Header row, 48 lines high')))
      + row('<w:cantSplit/>', Array.from({ length: 16 }, (_, i) => p('', r(`Body row, line ${i + 1} of 16`))).join(''))
      + '</w:tbl>' },
    { kind: 'p', lines: ['This paragraph follows the table.'] },
  ]),
};
