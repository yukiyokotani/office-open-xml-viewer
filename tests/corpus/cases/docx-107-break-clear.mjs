import { DOCX } from '../lib/grid.mjs';
import { A_NS, PIC_NS, WP_NS, pictureGraphic } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header, run } from '../lib/docx.mjs';
import { gridPicture } from '../lib/png.mjs';

// Text-wrapping breaks with w:clear (ECMA-376 17.3.3.1, ST_BrClear
// 17.18.3) beside square-wrapped pictures. Each case is a caption and one
// paragraph anchoring a picture four baselines high; the paragraph's first
// line ends in the break, and the caption says where the text after it
// restarts: below the picture, beside it on the next line, or in the next
// text region of the same line.
const { emu, span, colStart, LINE } = DOCX;
const PX = 20;
const png = gridPicture({ cols: 1, rows: 1, field: Math.round(span(1, 1) / PX), gutterX: 0, fieldH: 4 * LINE / PX, gutterY: 0 });
const ONE = { cx: emu(span(1, 1)), cy: emu(4 * LINE) };
const TWO = { cx: emu(span(2, 3)), cy: emu(4 * LINE) };
let nextId = 1;
function anchor({ x, size }) {
  const id = nextId++;
  const dist = emu(DOCX.GUTTER);
  return '<w:r><w:drawing>'
    + `<wp:anchor distT="0" distB="0" distL="${dist}" distR="${dist}" simplePos="0" relativeHeight="${id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
    + '<wp:simplePos x="0" y="0"/>'
    + `<wp:positionH relativeFrom="column"><wp:posOffset>${x}</wp:posOffset></wp:positionH>`
    + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    + `<wp:extent cx="${size.cx}" cy="${size.cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/>`
    + `<wp:docPr id="${id}" name="Picture ${id}"/>${pictureGraphic(id, `Picture ${id}`, 'rId3', size.cx, size.cy)}`
    + '</wp:anchor></w:drawing></w:r>';
}
const brk = (clear) => (clear ? `<w:r><w:br w:type="textWrapping" w:clear="${clear}"/></w:r>` : '<w:r><w:br/></w:r>');
const caption = (text, at) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], at });
// Caption on line `at`, the paragraph on the next five: the picture is four
// baselines high and the line below it holds text that restarts there. A
// paragraph whose text stays beside the picture (`lines` of text) takes the
// rest of the five as space after, so the next caption starts below it.
const item = (at, title, picture, before, clear, after, lines = 5) => [
  caption(title, at),
  { kind: 'p', height: lines, after: 5 - lines, runs: [anchor(picture), run(before), brk(clear), run(after)] },
];

export default {
  id: 'docx-107',
  slug: 'break-clear',
  format: 'docx',
  title: 'Breaks clearing pictures',
  covers: [
    'word/document.xml|w:br@w:type=textWrapping',
    'word/document.xml|w:br@w:clear=all',
    'word/document.xml|w:br@w:clear=left',
    'word/document.xml|w:br@w:clear=right',
    'word/document.xml|wp:anchor>wp:wrapSquare',
  ],
  parts: () => build(),
};

function build() {
  nextId = 1;
  const left = { x: 0, size: ONE };
  const right = { x: emu(colStart(4) - colStart(1)), size: ONE };
  const middle = { x: emu(colStart(2) - colStart(1)), size: TWO };
  return docxPackage([
    ...header({
      id: 'docx-107',
      title: 'Breaks clearing pictures',
      verify: [
        'Verify: in A-C the second sentence starts below the picture;',
        'in D and F it starts on the next line beside it; in E it',
        'continues on the same line, right of the picture.',
      ],
    }),
    ...item(DOCX.rowLine(2), 'A. clear="all", picture in column 1', left,
      'Beside the picture.', 'all', 'Below the picture.'),
    ...item(DOCX.rowLine(2) + 7, 'B. clear="left", picture in column 1', left,
      'Beside the picture.', 'left', 'Below the picture.'),
    ...item(DOCX.rowLine(2) + 14, 'C. clear="right", picture in column 4', right,
      'Beside the picture.', 'right', 'Below the picture.'),
    ...item(DOCX.rowLine(2) + 21, 'D. clear="right", picture in column 1: nothing on the right', left,
      'Beside the picture.', 'right', 'Next line, beside it.', 2),
    ...item(DOCX.rowLine(2) + 28, 'E. clear="left", picture in columns 2-3: nothing on the left', middle,
      'Left of it.', 'left', 'Right of it.', 1),
    ...item(DOCX.rowLine(2) + 35, 'F. No clear, picture in column 1', left,
      'Beside the picture.', null, 'Next line, beside it.', 2),
  ], {
    ns: [R_NS, WP_NS, A_NS, PIC_NS],
    parts: { 'word/media/image1.png': png.bytes },
    rels: [['rId3', 'image', 'media/image1.png']],
    defaults: { png: 'image/png' },
  });
}
