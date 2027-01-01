import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// A row of exact height (w:trHeight w:hRule="exact", ECMA-376 §17.4.80) three
// lines taller than the page, in a table nested in a cell, without a
// compatibility mode. docx-114 and docx-115 have such a row in the outermost
// table. The specification does not say how a page divides it. Word (#2505,
// #2614) treats it as one unit that starts on a fresh page and is clipped at
// the end of the page band; what follows starts the next page.
const { LINE, LINES, LIVE_W } = DOCX;
const ROW_LINES = LINES + 3;
const lines = (name, count) => Array.from({ length: count }, (_, i) => p('', r(`${name}, line ${i + 1} of ${count}`))).join('');
const tbl = (rows) => `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>${rows}</w:tbl>`;
const tr = (content, trPr = '') => `<w:tr>${trPr}<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const NESTED = tbl(tr(lines('Nested exact row', ROW_LINES), `<w:trPr><w:trHeight w:val="${ROW_LINES * LINE}" w:hRule="exact"/></w:trPr>`));
const TABLE = tbl(tr(NESTED + p('', r('Outer row 1: this sentence follows the nested table.'))) + tr(p('', r('Outer row 2.'))));

export default {
  id: 'docx-149',
  slug: 'nested-exact-row-over-page-no-compat',
  format: 'docx',
  title: 'Nested exact row taller than the page, no compatibility mode',
  covers: [
    'word/document.xml|w:tc>w:tbl',
    'word/document.xml|w:trHeight@w:hRule=exact',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-149',
      title: 'Nested exact row',
      verify: [
        `Verify: page 2 shows lines 1-${LINES} of the nested row and`,
        `nothing below the body band; lines ${LINES + 1}-${ROW_LINES} appear on no`,
        'page. Page 3 starts with the sentence after it.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the outer table.'] },
  ], { parts: { 'word/settings.xml': `${XML_DECL}<w:settings ${W}/>` } }),
};
