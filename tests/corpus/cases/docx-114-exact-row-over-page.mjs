import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Table rows of exact height (w:trHeight w:hRule="exact", ECMA-376 §17.4.80)
// taller than a page: 70 lines of an exact 70-line track on pages of 60.
// The specification gives the row its height whatever its content and does
// not say what happens when no page holds it.
//   A. The row, then a second row.
//   B. A one-line repeated header row (w:tblHeader, §17.4.49) and a row of
//      four lines, then the exact row, then a last row.
// docx-114 is in compatibility mode 15; docx-115 has the same body and a
// settings part without a compatibility mode.
// Expected in Word, from controls on a smaller page (#2505) and not yet
// verified for these files (their Office reference PDFs are pending): the
// exact row is never cut between its lines. It starts a page and is placed
// there once; the next row starts the next page, and its lines past the page
// are on no page. Mode 15 paints it past the bottom margin to the page edge;
// without a compatibility mode it is clipped at the bottom margin (lines
// 1-60), except below repeated header rows, where it is painted to the page
// edge. In B, mode 15 leaves the header row out of the page of the exact
// row, which does not fit below it; without a compatibility mode the header
// row heads that page. The header row heads the page of the last row in
// both.
const { LINE, LINES, LIVE_W } = DOCX;
const ROW_LINES = LINES + 10;

const tr = (trPr, content) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const table = (rows) => `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>${rows}</w:tbl>`;
const exact = (lines) => `<w:trHeight w:val="${lines * LINE}" w:hRule="exact"/>`;
const lines = (name, count) => Array.from({ length: count }, (_, i) => p('', r(`${name}, line ${i + 1} of ${count}`))).join('');

const TABLE_A = table(
  tr(exact(ROW_LINES), lines(`A row 1 (exact, ${ROW_LINES} lines)`, ROW_LINES))
  + tr('', p('', r('A row 2'))),
);
const TABLE_B = table(
  tr(`<w:tblHeader/>${exact(1)}`, p('', r('B header row')))
  + tr('', lines('B row 1', 4))
  + tr(exact(ROW_LINES), lines(`B row 2 (exact, ${ROW_LINES} lines)`, ROW_LINES))
  + tr('', p('', r('B row 3'))),
);

/** The specimen in compatibility mode 15, or (`mode15` false) with a
 * settings part that states no compatibility mode. */
export function exactRowOverPage({ id, slug, mode15 }) {
  const verify = mode15
    ? [
      'Verify (mode 15): A row 1 and B row 2 each fill',
      'a page alone, past the bottom margin. A row 2 and',
      'B row 3 start the next page. No header row above',
      'B row 2; the header row heads B row 3.',
    ]
    : [
      'Verify (no compatibility mode): A row 1 fills a',
      `page alone, clipped after line ${LINES}. B row 2 is below`,
      'the header row, past the bottom margin. A row 2',
      'and B row 3 start the next page.',
    ];
  return {
    id,
    slug,
    format: 'docx',
    title: `Exact row taller than a page${mode15 ? '' : ', no compatibility mode'}`,
    covers: [
      'word/document.xml|w:trHeight@w:hRule=exact',
      'word/document.xml|w:trPr>w:tblHeader',
    ],
    parts: () => docxPackage([
      ...header({ id, title: `Exact row over a page${mode15 ? '' : ' (no compat mode)'}`, verify }),
      { kind: 'section', type: 'nextPage' },
      { kind: 'raw', xml: TABLE_A },
      { kind: 'p', lines: ['This sentence follows table A.'] },
      { kind: 'section', type: 'nextPage' },
      { kind: 'raw', xml: TABLE_B },
      { kind: 'p', lines: ['This sentence follows table B.'] },
    ], mode15 ? {} : {
      parts: {
        'word/settings.xml': `${XML_DECL}<w:settings ${W}/>`,
      },
    }),
  };
}

export default exactRowOverPage({ id: 'docx-114', slug: 'exact-row-over-page', mode15: true });
