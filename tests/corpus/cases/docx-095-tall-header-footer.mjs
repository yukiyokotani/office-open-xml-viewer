import { DOCX } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// Headers and footers taller than the body area (ECMA-376 §17.10 sets no
// limit on their extent). Each page is its own section with its own header
// and footer; the header or footer holds N one-line 12 pt paragraphs, growing
// from one that fits, to one that leaves a few body lines, to one that leaves
// no body area, to one taller than the page. The body of each section is three
// short lines, so the PDFs record where Word puts the body when the header or
// footer takes the body area, and whether the story is clipped or overflows.
const { LINE, PAGE_H, MARGIN, LINES, HEADER_DIST, FOOTER_DIST } = DOCX;
const pt = (twips) => twips / 20;
// Lines of 12 pt the header can hold before it reaches the bottom margin.
const HEADER_ROOM = Math.floor((PAGE_H - MARGIN.bottom - HEADER_DIST) / LINE);
const CASES = [
  { label: 'header 20 lines (fits)', header: 20, footer: 1 },
  { label: `header ${HEADER_ROOM - 3} lines (3 body lines left)`, header: HEADER_ROOM - 3, footer: 1 },
  { label: `header ${HEADER_ROOM} lines (no body area left)`, header: HEADER_ROOM, footer: 1 },
  { label: `header ${HEADER_ROOM + 8} lines (past the page bottom)`, header: HEADER_ROOM + 8, footer: 1 },
  { label: `footer ${HEADER_ROOM - 3} lines`, header: 1, footer: HEADER_ROOM - 3 },
  { label: `footer ${HEADER_ROOM + 8} lines (past the page top)`, header: 1, footer: HEADER_ROOM + 8 },
  { label: `header and footer ${Math.ceil(LINES / 2) + 6} lines each`, header: Math.ceil(LINES / 2) + 6, footer: Math.ceil(LINES / 2) + 6 },
];

const lines = (prefix, n) => Array.from({ length: n }, (_, i) => p('', r(`${prefix} ${i + 1}`))).join('');
const hdr = (c, i) => XML_DECL + `<w:hdr ${W}>${lines(`H${i + 1}`, c.header)}</w:hdr>`;
const ftr = (c, i) => XML_DECL + `<w:ftr ${W}>${lines(`F${i + 1}`, c.footer)}</w:ftr>`;
const section = (i) => ({
  refs: `<w:headerReference w:type="default" r:id="rIdH${i + 1}"/><w:footerReference w:type="default" r:id="rIdF${i + 1}"/>`,
  headerDist: HEADER_DIST,
  footerDist: FOOTER_DIST,
});
const body = (c, i) => [
  { kind: 'p', style: 'caption', bold: true, lines: [`Case ${i + 1}: ${c.label}`] },
  { kind: 'p', lines: [`Body ${i + 1} line 2`, `Body ${i + 1} line 3`] },
];

export default {
  id: 'docx-095',
  slug: 'tall-header-footer',
  format: 'docx',
  title: 'Headers and footers taller than the body',
  covers: [
    'word/header1.xml|w:hdr>w:p',
    'word/footer1.xml|w:ftr>w:p',
    'word/document.xml|w:sectPr>w:headerReference',
    'word/document.xml|w:sectPr>w:footerReference',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-095',
      title: 'Tall headers and footers',
      verify: [
        'Verify: each section\'s header or footer',
        `grows past the body area (${pt(PAGE_H)} pt page);`,
        'the page still renders, with the body',
        'below the header or on a later page.',
      ],
    }),
    { kind: 'section', type: 'nextPage', ...section(0) },
    ...CASES.flatMap((c, i) => [
      ...(i === 0 ? [] : [{ kind: 'section', type: 'nextPage', ...section(i) }]),
      ...body(c, i),
    ]),
  ], {
    ns: [R_NS],
    parts: Object.fromEntries(CASES.flatMap((c, i) => [
      [`word/header${i + 1}.xml`, hdr(c, i)], [`word/footer${i + 1}.xml`, ftr(c, i)],
    ])),
    rels: CASES.flatMap((_, i) => [[`rIdH${i + 1}`, 'header', `header${i + 1}.xml`], [`rIdF${i + 1}`, 'footer', `footer${i + 1}.xml`]]),
    overrides: Object.fromEntries(CASES.flatMap((_, i) => [
      [`word/header${i + 1}.xml`, `${WML}.header+xml`], [`word/footer${i + 1}.xml`, `${WML}.footer+xml`],
    ])),
  }),
};
