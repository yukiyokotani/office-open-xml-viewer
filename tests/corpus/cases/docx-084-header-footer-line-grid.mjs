import { DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS, wpsShape } from '../lib/drawing.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r, spacing } from '../lib/wml.mjs';

// Header and footer stories under a line grid (issue #2320). Section 1 has
// w:docGrid type lines, linePitch 360 (18 pt cells); section 2 (next page)
// type linesAndChars and inherits the header and footer. Header and footer
// lines take their natural height (single line spacing), not one 18 pt grid
// cell: the 10 pt footer line sits one natural line above the w:footer
// distance, and the header's two flow lines (a one-row table, then the
// top-level paragraph) take their natural 8 pt height, so the body is not
// pushed down. The header holds a top-level paragraph (H1), a framed paragraph
// (H2, w:framePr placed on the page), a one-row table (H3) and a text box (H4).
const { LINE, HEADER_DIST, colStart, emu, span } = DOCX;
const SZ8 = '<w:sz w:val="16"/>';
const SZ10 = '<w:sz w:val="20"/>';
const AUTO = spacing(DOCX.LINE, 'auto');
const NS = [R_NS, WP_NS, A_NS, WPS_NS, MC_NS].join(' ');

const H2 = p(`<w:framePr w:w="${span(3, 4)}" w:wrap="around" w:vAnchor="page" w:hAnchor="margin" w:x="${colStart(3)}" w:y="${HEADER_DIST}"/>${AUTO}`,
  r('H2 framed paragraph, w:framePr', SZ8));
const H3 = '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${span(1, 2)}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${span(1, 2)}"/></w:tblGrid>`
  + `<w:tr><w:tc><w:tcPr><w:tcW w:w="${span(1, 2)}" w:type="dxa"/></w:tcPr>${p(AUTO, r('H3 one-row table', SZ8))}</w:tc></w:tr></w:tbl>`;
const box = wpsShape({
  id: 1, cx: emu(span(3, 4)), cy: emu(LINE), h: { from: 'margin', offset: emu(colStart(3)) },
  v: { from: 'page', offset: emu(HEADER_DIST + LINE) }, wrap: '<wp:wrapNone/>',
  text: p(AUTO, r('H4 text box, 8 pt line', SZ8)),
});
const HEADER = XML_DECL + `<w:hdr ${W} ${NS}>${H2}${H3}${p(AUTO, r('H1 top-level paragraph', SZ8) + box)}</w:hdr>`;
const FOOTER = XML_DECL + `<w:ftr ${W} ${NS}>${p(AUTO, r('F1 footer line, 10 pt, one natural line above w:footer', SZ10))}</w:ftr>`;

const dist = { headerDist: HEADER_DIST, footerDist: DOCX.FOOTER_DIST };
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });

export default {
  id: 'docx-084',
  slug: 'header-footer-line-grid',
  format: 'docx',
  title: 'Header and footer on a line grid',
  covers: [
    'word/document.xml|w:docGrid@w:type=lines',
    'word/document.xml|w:docGrid@w:type=linesAndChars',
    'word/document.xml|w:docGrid@w:linePitch',
    'word/document.xml|w:sectPr>w:headerReference',
    'word/document.xml|w:sectPr>w:footerReference',
    'word/header1.xml|w:hdr>w:tbl',
    'word/header1.xml|w:pPr>w:framePr',
    'word/header1.xml|wp:anchor>wp:wrapNone',
    'word/header1.xml|w:txbxContent>w:p',
    'word/footer1.xml|w:ftr>w:p',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-084',
      title: 'Header and footer, grid',
      verify: [
        'Verify: header lines H1-H4 sit at natural',
        'height inside the top margin; the footer',
        'line is one natural line above its distance.',
        'Page 2 is linesAndChars with the same head.',
      ],
    }),
    caption('Section 1: w:docGrid type lines, linePitch 360', { at: DOCX.rowLine(2) }),
    { kind: 'p', lines: ['Body text lines snap to the 18 pt grid;', 'the header and footer lines do not.'] },
    { kind: 'section', type: 'nextPage', ...dist, docGrid: '<w:docGrid w:type="linesAndChars" w:linePitch="360"/>' },
    caption('Section 2: w:docGrid type linesAndChars, linePitch 360'),
    { kind: 'p', lines: ['The header and footer repeat from section 1.'] },
  ], {
    ns: [R_NS, WP_NS, A_NS, WPS_NS, MC_NS],
    firstSection: {
      refs: '<w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/>',
      ...dist,
      docGrid: '<w:docGrid w:type="lines" w:linePitch="360"/>',
    },
    parts: { 'word/header1.xml': HEADER, 'word/footer1.xml': FOOTER },
    rels: [['rId3', 'header', 'header1.xml'], ['rId4', 'footer', 'footer1.xml']],
    overrides: { 'word/header1.xml': `${WML}.header+xml`, 'word/footer1.xml': `${WML}.footer+xml` },
  }),
};
