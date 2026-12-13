import { DOCX } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r, spacing } from '../lib/wml.mjs';

// Table rows whose lines no page band holds (ECMA-376 §17.4.6 lets a row
// continue across pages and says nothing of a line taller than every band).
// The table section's header holds one line fewer than reaches the bottom
// margin, which leaves a 12 pt body band; the row lines are 24 pt exact.
// The document is in compatibility mode 15.
// Expected in Word, from controls on a smaller page (#2505) and not yet
// verified for this file (its Office reference PDFs are pending): each line
// of row 1 starts a page of its own, painted whole past the band, and
// nothing of it is clipped; row 2 takes the next page, and the sentence
// after the table the page after that.
const { LINE, PAGE_H, MARGIN, LIVE_W, HEADER_DIST } = DOCX;
const HEADER_LINES = (PAGE_H - MARGIN.bottom - HEADER_DIST) / LINE - 1;
const ROW_LINES = 3;

const line = (text) => p(spacing(2 * LINE, 'exact'), r(text));
const tr = (content) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + tr(Array.from({ length: ROW_LINES }, (_, i) => line(`Row 1, line ${i + 1} of ${ROW_LINES}`)).join(''))
  + tr(line('Row 2'))
  + '</w:tbl>';
const HDR = XML_DECL + `<w:hdr ${W}>`
  + Array.from({ length: HEADER_LINES }, (_, i) => p('', r(`Header line ${i + 1} of ${HEADER_LINES}`))).join('')
  + '</w:hdr>';

export default {
  id: 'docx-116',
  slug: 'row-line-over-narrow-band',
  format: 'docx',
  title: 'Table row lines taller than a narrow body band',
  covers: [
    'word/document.xml|w:tc>w:p',
    'word/document.xml|w:spacing@w:lineRule=exact',
    'word/header1.xml|w:hdr>w:p',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-116',
      title: 'Row lines over a narrow band',
      verify: [
        `Verify: a ${HEADER_LINES}-line header leaves a 12 pt band.`,
        `Lines 1-${ROW_LINES} of row 1 and row 2 are one a page,`,
        'each whole, past the band; the sentence after',
        'the table is on the page after row 2.',
      ],
    }),
    {
      kind: 'section',
      type: 'nextPage',
      refs: '<w:headerReference w:type="default" r:id="rIdH1"/>',
      headerDist: HEADER_DIST,
    },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ], {
    ns: [R_NS],
    parts: { 'word/header1.xml': HDR },
    rels: [['rIdH1', 'header', 'header1.xml']],
    overrides: { 'word/header1.xml': `${WML}.header+xml` },
  }),
};
