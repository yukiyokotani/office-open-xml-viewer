import { DOCX } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// An empty paragraph that carries a section break (w:sectPr in w:pPr,
// ECMA-376 §17.6.18) right after a page that is exactly full. The second
// section has a footer of five lines: it reaches three lines above the bottom
// margin, so the body of its page ends three lines early and holds 57 lines.
// The 57 numbered lines fill that page; the empty paragraph that ends the
// section has no room left. Word keeps that paragraph mark on the full page
// and starts the third section on the next page, so the document has three
// pages. A consumer that moves the mark to a page of its own shows a page
// with nothing but the footer between pages 2 and 3.
const { LINES } = DOCX;
const FOOTER_LINES = 5;
const BODY_LINES = LINES - (FOOTER_LINES - 2); // FOOTER_DIST leaves room for two lines
const footer = XML_DECL + `<w:ftr ${W}>${Array.from({ length: FOOTER_LINES }, (_, i) => p('', r(`Footer line ${i + 1}`))).join('')}</w:ftr>`;

export default {
  id: 'docx-101',
  slug: 'section-mark-after-full-page',
  format: 'docx',
  title: 'Section mark after a full page',
  covers: [
    'word/document.xml|w:pPr>w:sectPr',
    'word/document.xml|w:type@w:val=nextPage',
    'word/document.xml|w:sectPr>w:footerReference',
    'word/footer1.xml|w:ftr>w:p',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-101',
      title: 'Full-page section mark',
      verify: [
        'Verify: the document has three pages. Page 2',
        `ends with line ${BODY_LINES} above a five-line footer;`,
        'page 3 starts with the last sentence. No page',
        'holds a footer alone.',
      ],
    }),
    {
      kind: 'section',
      type: 'nextPage',
      refs: '<w:footerReference w:type="default" r:id="rIdF1"/>',
      footerDist: DOCX.FOOTER_DIST,
    },
    // One paragraph per line, written raw: the composer counts lines per
    // document, not per page.
    { kind: 'raw', xml: Array.from({ length: BODY_LINES }, (_, i) => p('', r(`Line ${i + 1} of ${BODY_LINES}`))).join('') },
    { kind: 'p', lines: [''] },
    { kind: 'section', type: 'nextPage', footerDist: DOCX.FOOTER_DIST },
    { kind: 'p', lines: ['The third section starts at the top of page 3.'] },
  ], {
    ns: [R_NS],
    parts: { 'word/footer1.xml': footer },
    rels: [['rIdF1', 'footer', 'footer1.xml']],
    overrides: { 'word/footer1.xml': `${WML}.footer+xml` },
  }),
};
