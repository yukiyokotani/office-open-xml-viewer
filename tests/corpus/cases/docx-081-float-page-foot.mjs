import { DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { anchor, r } from '../lib/wml.mjs';

// A paragraph-relative float near the page foot (issue #2339), in
// compatibility mode 15 (the corpus default; settings.xml is the composer's).
// Each page anchors a 30 pt tall accent box (cx one column pair) on the last
// grid line of the live area, at paragraph offset 0, so the box would end
// 18 pt below the bottom margin. Word raises the float to end at the margin or
// moves the anchor line to the next page; nothing is painted below the margin.
//   Page 1  wrapSquare        box in columns 1-2, the anchor line wraps at the right
//   Page 2  wrapTopAndBottom  the anchor line cannot sit beside the box
//   Page 3  wrapTight         rectangular polygon, as wrapSquare
//   Page 4  a float on a page-top line taller than the band minus a few lines:
//           59 lines (708 pt) anchored on line 3, so it would end on line 61.
// No section-level difference separates mode 14 from mode 15 here, so the file
// has no mode-14 control; a control would need its own settings part.
const { emu, LINE, LINES, span } = DOCX;
const PT = 12700;
const FOOT_H = 30 * PT;
const TALL_H = 59 * LINE * 635;
const POLYGON = '<wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/>'
  + '<wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon>';
const WRAP = {
  square: '<wp:wrapSquare wrapText="bothSides"/>',
  topBottom: '<wp:wrapTopAndBottom/>',
  tight: `<wp:wrapTight wrapText="bothSides">${POLYGON}</wp:wrapTight>`,
};
let nextId = 1;
const box = (wrap, cy) => anchor({
  id: nextId++, h: { from: 'margin', offset: 0 }, v: { from: 'paragraph', offset: 0 },
  cx: emu(span(1, 2)), cy, wrap,
});
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });
// Filler lines (numbered, one paragraph) carry the anchor line to its grid line
// without space-before, so nothing but the float decides where the line falls.
const filler = (name, from, to) => ({
  kind: 'p', style: 'caption', lines: Array.from({ length: to - from + 1 }, (_, i) => `${name} line ${from + i}`),
});
const page = (name, text, wrap, cy, line) => [
  caption(`${name}: ${text}`, { pageBreakBefore: true }),
  filler(name, 2, line - 1),
  { kind: 'p', height: 1, runs: [box(wrap, cy) + r(`${name} anchor line ${line} of ${LINES}`)] },
  { kind: 'p', text: `${name}: paragraph after the anchor line.` },
];

export default {
  id: 'docx-081',
  slug: 'float-page-foot',
  format: 'docx',
  title: 'Float near the page foot',
  covers: [
    'word/document.xml|wp:anchor>wp:wrapSquare',
    'word/document.xml|wp:anchor>wp:wrapTopAndBottom',
    'word/document.xml|wp:anchor>wp:wrapTight',
    'word/document.xml|wp:wrapTight>wp:wrapPolygon',
    'word/document.xml|wp:positionV@relativeFrom=paragraph',
  ],
  parts: () => {
    nextId = 1;
    return docxPackage([
      ...header({
        id: 'docx-081',
        title: 'Float near the page foot',
        verify: [
          'Verify: no box ends below the bottom',
          'margin: it is raised to end at the margin',
          'or its anchor line moves to the next page.',
        ],
      }),
      caption('Page 1 wrapSquare: 30 pt box anchored on the last grid line', { at: DOCX.rowLine(2) }),
      filler('Page 1', 12, LINES - 1),
      { kind: 'p', height: 1, runs: [box(WRAP.square, FOOT_H) + r(`P1 anchor line ${LINES} of ${LINES}`)] },
      ...page('Page 2', 'wrapTopAndBottom, same box', WRAP.topBottom, FOOT_H, LINES),
      ...page('Page 3', 'wrapTight, same box', WRAP.tight, FOOT_H, LINES),
      ...page('Page 4', 'wrapSquare, box 59 lines tall on line 3', WRAP.square, TALL_H, 3),
    ], { ns: [R_NS, WP_NS, A_NS, WPS_NS, MC_NS] });
  },
};
