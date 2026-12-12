import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';

// A PAGE field (ECMA-376 §17.16.5.44) in a table header row (w:tblHeader,
// §17.4.49) that repeats on two more pages. Page numbering starts at 9
// (w:pgNumType/@w:start), so the table runs over pages 9, 10 and 11.
// Expected in Word, from controls on a smaller page and not yet verified for
// this file (its Office reference PDFs are pending): the header row is
// repeated as it was laid out on the table's first page, so the field reads
// 9 on every page, and a PAGE field in the paragraph after the table is
// evaluated on its own page and reads 11. A consumer that evaluates the
// field again for each repetition prints 10 and 11 in the header.
const { LINE, LIVE_W } = DOCX;
const ROWS = 130;

const page = (cached) => `<w:fldSimple w:instr=" PAGE "><w:r><w:t>${cached}</w:t></w:r></w:fldSimple>`;
const text = (value, bold = false) => `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${value}</w:t></w:r>`;
const tr = (trPr, content) => `<w:tr><w:trPr><w:trHeight w:val="${LINE}" w:hRule="exact"/>${trPr}</w:trPr>`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr><w:p>${content}</w:p></w:tc></w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + tr('<w:tblHeader/>', text('Header row: the table starts on page ', true) + page(9))
  + Array.from({ length: ROWS }, (_, i) => tr('', text(`Row ${i + 1} of ${ROWS}`))).join('')
  + '</w:tbl>';

export default {
  id: 'docx-110',
  slug: 'repeated-header-page-field',
  format: 'docx',
  title: 'PAGE field in a repeated table header row',
  covers: [
    'word/document.xml|w:trPr>w:tblHeader',
    'word/document.xml|w:p>w:fldSimple',
    'word/document.xml|w:pgNumType@w:start',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-110',
      title: 'PAGE in a header row',
      verify: [
        'Verify: the pages are numbered 9, 10 and 11.',
        'The header row reads "page 9" at the top of',
        'the table on all three pages. The paragraph',
        'after the table reads "page 11".',
      ],
    }),
    { kind: 'raw', xml: TABLE, at: DOCX.rowLine(2) },
    { kind: 'raw', xml: `<w:p>${text('This paragraph is on page ')}${page(11)}</w:p>` },
  ], { firstSection: { pgNumType: '<w:pgNumType w:start="9"/>' } }),
};
