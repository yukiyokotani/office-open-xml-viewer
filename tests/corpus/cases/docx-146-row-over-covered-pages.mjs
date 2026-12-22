import { DOCX } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// A row that may not split (w:cantSplit, ECMA-376 §17.4.6), three lines taller
// than the page, in a section whose header covers the whole body band from its
// second page on (w:titlePg leaves the first page without a header). The
// specification does not say where the rest of the row goes. Word (#2505,
// #2651, mode 15) puts one line on each later page, below the header.
// Word shows only the first 40% of the page of such a header (docx-116).
// docx-116 has the same header with one line of band left. Where the sentence
// after the table goes was not measured: compare the PDF.
const { LINE, LINES, PAGE_H, MARGIN, LIVE_W, HEADER_DIST } = DOCX;
const HEADER_LINES = (PAGE_H - MARGIN.bottom - HEADER_DIST) / LINE;
const ROW_LINES = LINES + 3;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>`
  + Array.from({ length: ROW_LINES }, (_, i) => p('', r(`Row, line ${i + 1} of ${ROW_LINES}`))).join('')
  + '</w:tc></w:tr></w:tbl>';
/** A header story of the lines that cover the body band, at HEADER_DIST. */
export const COVERING_HEADER = XML_DECL + `<w:hdr ${W}>`
  + Array.from({ length: HEADER_LINES }, (_, i) => p('', r(`Header line ${i + 1} of ${HEADER_LINES}`))).join('')
  + '</w:hdr>';
export const COVERING_REF = '<w:headerReference w:type="default" r:id="rIdH1"/>';
export const HEADER_REL = ['rIdH1', 'header', 'header1.xml'];
export const HEADER_TYPE = `${WML}.header+xml`;

export default {
  id: 'docx-146',
  slug: 'row-over-covered-pages',
  format: 'docx',
  title: 'Row over pages covered by the header',
  covers: [
    'word/document.xml|w:trPr>w:cantSplit',
    'word/document.xml|w:sectPr>w:titlePg',
    'word/header1.xml|w:hdr>w:p',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-146',
      title: 'Row over covered pages',
      verify: [
        `Verify: page 2 has lines 1-${LINES} of the row and no header.`,
        `Pages 3-5 keep the room of the ${HEADER_LINES}-line header and have`,
        `one line each below it, ${LINES + 1} to ${ROW_LINES}.`,
      ],
    }),
    { kind: 'section', type: 'nextPage', refs: COVERING_REF, headerDist: HEADER_DIST, titlePg: true },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ], {
    ns: [R_NS],
    parts: { 'word/header1.xml': COVERING_HEADER },
    rels: [HEADER_REL],
    overrides: { 'word/header1.xml': HEADER_TYPE },
  }),
};
