import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// Two rows of a one-column table joined by a vertical merge (w:vMerge,
// ECMA-376 §17.4.84), each with a minimum height (w:trHeight
// w:hRule="atLeast", §17.4.80) of 70 lines on pages of 60, and without
// w:cantSplit. The merged cell holds one line, so the second row has no
// content of its own: nothing in it can be cut between lines (#2609).
// Expected, not yet verified in Word (the Office reference PDFs are
// pending): the layout completes and no row is lost. This library places
// each row as one fragment clipped at the bottom margin, as it places the
// same rows with w:cantSplit, so the rows take pages 2 and 3 and row 3 and
// the last sentence follow on page 4.
const { LINE, LINES, LIVE_W } = DOCX;
const ROW_LINES = LINES + 10;

const rule = (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
const tr = (trPr, tcPr, content) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc></w:tr>`;
const atLeast = `<w:trHeight w:val="${ROW_LINES * LINE}" w:hRule="atLeast"/>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH'].map(rule).join('')}</w:tblBorders>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + tr(atLeast, '<w:vMerge w:val="restart"/>', p('', r(`Rows 1 and 2, merged; each at least ${ROW_LINES} lines tall`)))
  + tr(atLeast, '<w:vMerge/>', p('', ''))
  + tr('', '', p('', r('Row 3')))
  + '</w:tbl>';

export default {
  id: 'docx-125',
  slug: 'merged-rows-over-page',
  format: 'docx',
  title: 'Merged rows taller than a page',
  covers: [
    'word/document.xml|w:trHeight@w:hRule=atLeast',
    'word/document.xml|w:tcPr>w:vMerge',
    'word/document.xml|w:vMerge@w:val=restart',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-125',
      title: 'Merged rows over a page',
      verify: [
        `Verify: rows 1 and 2, each at least ${ROW_LINES} lines and`,
        'merged, are laid out; nothing after them is lost.',
        'Row 3 and the last sentence follow the merged rows.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ]),
};
