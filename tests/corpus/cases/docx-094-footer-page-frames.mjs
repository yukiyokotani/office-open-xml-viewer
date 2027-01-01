import { DOCX } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// Footer paragraphs with w:framePr anchored to the page or margin
// (ECMA-376 §17.3.1.11, §17.18.100). Each page is its own section with its
// own footer: a frame paragraph followed by its anchor paragraph. One
// parameter changes at a time: the wrap mode (around, notBeside, none) and
// the frame's page position against the footer's one anchor line (two lines
// above it, half a line above its top, on its top, and below the footer
// distance). The frame is one 12 pt line in grid columns 3-4; the anchor text
// fits in columns 1-2, so "around" can keep it beside the frame. Extra pages:
// a margin-anchored frame, a full-width "around" frame, and an empty anchor
// paragraph (the page-number footer shape). The spec places the frame on the
// page; how the footer text and the footer's position respond to a frame that
// covers it is what the Office PDFs record.
const { LINE, PAGE_H, MARGIN, FOOTER_DIST, colStart, span } = DOCX;
const ANCHOR_TOP = PAGE_H - FOOTER_DIST - LINE;
const POSITIONS = [
  ['above', ANCHOR_TOP - 2 * LINE],
  ['half', ANCHOR_TOP - LINE / 2],
  ['on', ANCHOR_TOP],
  ['below', ANCHOR_TOP + 2 * LINE],
];
const WRAPS = ['around', 'notBeside', 'none'];

const framed = ({ wrap, y, vAnchor = 'page', x = colStart(3), w = span(3, 4) }, label) =>
  p(`<w:framePr w:w="${w}" w:wrap="${wrap}" w:vAnchor="${vAnchor}" w:hAnchor="margin" w:x="${x}" w:y="${y}"/>`,
    r(`FRAME ${label}`));

const CASES = [
  ...WRAPS.flatMap((wrap) => POSITIONS.map(([name, y]) => ({
    label: `wrap=${wrap} y=${name}`, frame: { wrap, y }, anchor: 'Anchor line',
  }))),
  { label: 'vAnchor=margin wrap=notBeside y=on', frame: { wrap: 'notBeside', vAnchor: 'margin', y: ANCHOR_TOP - MARGIN.top }, anchor: 'Anchor line' },
  { label: 'full width wrap=around y=on', frame: { wrap: 'around', y: ANCHOR_TOP, x: 0, w: span(1, 4) }, anchor: 'Anchor line' },
  { label: 'empty anchor wrap=notBeside y=on', frame: { wrap: 'notBeside', y: ANCHOR_TOP }, anchor: '' },
];

const footerPart = (c) => XML_DECL + `<w:ftr ${W}>${framed(c.frame, c.label)}${p('', c.anchor ? r(c.anchor) : '')}</w:ftr>`;
const rId = (index) => `rIdF${index + 1}`;
const section = (index) => ({
  refs: `<w:footerReference w:type="default" r:id="${rId(index)}"/>`,
  footerDist: FOOTER_DIST,
});
const caption = (text) => ({ kind: 'p', style: 'caption', bold: true, lines: [text] });

export default {
  id: 'docx-094',
  slug: 'footer-page-frames',
  format: 'docx',
  title: 'Footer frames on the page',
  covers: [
    'word/footer1.xml|w:pPr>w:framePr',
    'word/footer1.xml|w:framePr@w:vAnchor=page',
    'word/footer13.xml|w:framePr@w:vAnchor=margin',
    'word/footer1.xml|w:framePr@w:wrap=around',
    'word/footer5.xml|w:framePr@w:wrap=notBeside',
    'word/footer9.xml|w:framePr@w:wrap=none',
    'word/document.xml|w:sectPr>w:footerReference',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-094',
      title: 'Footer frames on the page',
      verify: [
        'Verify: each page holds one footer frame',
        'placed on the page and one anchor line;',
        'the page caption names the wrap mode and',
        'the frame position against the anchor.',
      ],
    }),
    ...CASES.flatMap((c, index) => [
      ...(index === 0 ? [] : [{ kind: 'section', type: 'nextPage', ...section(index) }]),
      caption(`Case ${index + 1}: ${c.label}`),
    ]),
  ], {
    ns: [R_NS],
    firstSection: section(0),
    parts: Object.fromEntries(CASES.map((c, index) => [`word/footer${index + 1}.xml`, footerPart(c)])),
    rels: CASES.map((_, index) => [rId(index), 'footer', `footer${index + 1}.xml`]),
    overrides: Object.fromEntries(CASES.map((_, index) => [`word/footer${index + 1}.xml`, `${WML}.footer+xml`])),
  }),
};
