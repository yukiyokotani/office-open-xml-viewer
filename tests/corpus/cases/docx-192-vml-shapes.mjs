import { COLOR, DOCX, OUTLINED_INSET } from '../lib/grid.mjs';
import { A_NS, PIC_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header, run } from '../lib/docx.mjs';
import { ORIENT_PNG, VML_NS, picGraphic } from '../lib/wml.mjs';

// VML shapes (ECMA-376 Part 4 §19.1) in the forms Word writes for older files.
//   A. Paths of §19.1.2.14: one qx or qy with several points turns from axis
//      to axis (brace, smiley, can); one wr with two sets of values is one
//      outline (curved arrow).
//   B. A rotation in 1/65536 degree (fd); adj lists that state some values and
//      keep the others of the shape type; a color of three digits
//      (MS-OI29500 §2.1.1893).
//   C. Shapes without mso-position-*-relative stand on the text column and the
//      paragraph. Their z-index and the relativeHeight of a DrawingML picture
//      count alike; behind the text it is relativeHeight less 0x1E000000.
const { LINE, colStart, emu, lineTop, rowLine, span } = DOCX;
const pt = (twips) => twips / 20;
const BEHIND = 0x1E000000;
// Word counts up from 0x0F000000 in steps of 1024. Each object has its own
// number: where numbers repeat in front of and behind the text, Word may stack
// the VML shapes above the pictures whatever they say.
const order = (step) => 0x0F000000 + step * 1024;
const ACCENT_SHORT = '#1bd';

const formulas = (...list) => `<v:formulas>${list.map((eqn) => `<v:f eqn="${eqn}"/>`).join('')}</v:formulas>`;
const shapeType = (spt, { adj, path, filled = true, eqns = [] }) => `<v:shapetype id="_x0000_t${spt}" coordsize="21600,21600" o:spt="${spt}"`
  + ` adj="${adj}" path="${path}"${filled ? '' : ' filled="f"'}>${eqns.length ? formulas(...eqns) : ''}</v:shapetype>`;
const TYPES = {
  brace: shapeType(88, {
    adj: '1800,10800', filled: false, path: 'm,qx10800@0l10800@2qy21600@11,10800@3l10800@1qy,21600e',
    eqns: ['val #0', 'sum 21600 0 #0', 'sum #1 0 #0', 'sum #1 #0 0', 'prod #0 9598 32768', 'sum 21600 0 @4', 'sum 21600 0 #1',
      'min #1 @6', 'prod @7 1 2', 'prod #0 2 1', 'sum 21600 0 @9', 'val #1'],
  }),
  smiley: shapeType(96, {
    adj: '17520',
    path: 'm10800,qx,10800,10800,21600,21600,10800,10800,xem7340,6445qx6215,7570,7340,8695,8465,7570,7340,6445xnfe'
      + 'm14260,6445qx13135,7570,14260,8695,15385,7570,14260,6445xnfem4960@0c8853@3,12747@3,16640@0nfe',
    eqns: ['sum 33030 0 #0', 'prod #0 4 3', 'prod @0 1 3', 'sum @1 0 @2'],
  }),
  curvedArrow: shapeType(105, {
    adj: '12960,19440,14400',
    path: 'wr,0@3@23,0@22@4,0@15,0@1@23@7,0@13@2l@14@2@8@22@12@2at,0@3@23@11@2@17@26@15,0@1@23@17@26@15@22xewr,0@3@23@4,0@17@26nfe',
    eqns: ['val #0', 'val #1', 'val #2', 'sum #0 width #1', 'prod @3 1 2', 'sum #1 #1 width', 'sum @5 #1 #0', 'prod @6 1 2',
      'mid width #0', 'sum height 0 #2', 'ellipse @9 height @4', 'sum @4 @10 0', 'sum @11 #1 width', 'sum @7 @10 0',
      'sum @12 width #0', 'sum @5 0 #0', 'prod @15 1 2', 'mid @4 @7', 'sum #0 #1 width', 'prod @18 1 2', 'sum @17 0 @19',
      'val width', 'val height', 'prod height 2 1', 'sum @17 0 @4', 'ellipse @24 @4 height', 'sum height 0 @25'],
  }),
  can: shapeType(22, {
    adj: '5400', path: 'm10800,qx0@1l0@2qy10800,21600,21600@2l21600@1qy10800,xem0@1qy10800@0,21600@1nfe',
    eqns: ['val #0', 'prod #0 1 2', 'sum height 0 @1'],
  }),
  arrow: shapeType(13, {
    adj: '16200,5400', path: 'm@0,l@0@1,0@1,0@2@0@2@0,21600,21600,10800xe',
    eqns: ['val #0', 'val #1', 'sum height 0 #1'],
  }),
  arc: shapeType(19, {
    adj: '-5898240,,,21600,21600', filled: false,
    path: 'wr-21600,,21600,43200,,,21600,21600nfewr-21600,,21600,43200,,,21600,21600l,21600nsxe',
    eqns: ['val #2', 'val #3', 'val #4'],
  }),
};

let count = 0;
/** An absolute shape that names no frame of its position, as older files do. */
const vml = ({ type = '', spt, x, y = 0, w, h, z, rotation, attrs = '', content = '' }) => `<w:r><w:pict>${type}<v:shape id="shape${++count}"`
  + `${spt ? ` type="#_x0000_t${spt}"` : ''} style="position:absolute;margin-left:${pt(x)}pt;margin-top:${pt(y)}pt;`
  + `width:${pt(w)}pt;height:${pt(h)}pt;${rotation ? `rotation:${rotation};` : ''}z-index:${z}"${attrs}>${content}</v:shape></w:pict></w:r>`;
const picture = ({ id, x, w, h, z, behind }) => '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
  + `relativeHeight="${z}" behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>`
  + `<wp:positionH relativeFrom="column"><wp:posOffset>${emu(x)}</wp:posOffset></wp:positionH>`
  + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
  + `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>`
  + `<wp:docPr id="${id}" name="Picture ${id}"/><wp:cNvGraphicFramePr/>${picGraphic({ id, rId: 'rId3', cx: emu(w), cy: emu(h) })}</wp:anchor></w:drawing></w:r>`;

const FIELD = span(1, 1);
const HALF = span(1, 2);
const HEIGHT = 6 * LINE;
const labels = (row, texts) => ({
  kind: 'p', style: 'caption', bold: true, at: rowLine(row), after: 1, lines: [texts.join('\t')], tabs: [2, 3, 4].map((c) => ['left', colStart(c)]),
});
const anchor = (row, runs) => ({ kind: 'p', at: rowLine(row) + 2, height: 1, runs });

// Its pointer ends in the lower left corner of the box.
const CALLOUT_PATH = 'm,l21600,r,14400l10800,14400,3600,21600,3600,14400,,14400xe';
const INSET = `${OUTLINED_INSET / 12700}pt`;
const calloutText = `<v:textbox inset="${INSET},${INSET},${INSET},0"><w:txbxContent>`
  + `<w:p>${run('This callout lies')}</w:p><w:p>${run('over the picture.')}</w:p></w:txbxContent></v:textbox>`;

const parts = () => {
  count = 0;
  return docxPackage([
    ...header({
      id: 'docx-192',
      title: 'VML shapes',
      verify: [
        'Verify: A the outlines are whole; B the arrow points down',
        'to the right, the arc is 3/8 of a circle; C the callout is',
        'visible, and the picture cuts only the lower band.',
      ],
    }),
    labels(2, ['A. Right brace', 'Smiley', 'Curved arrow', 'Can']),
    anchor(2, [
      vml({ type: TYPES.brace, spt: 88, x: colStart(1), w: LINE, h: HEIGHT, z: order(11) }),
      vml({ type: TYPES.smiley, spt: 96, x: colStart(2), w: HEIGHT, h: HEIGHT, z: order(12) }),
      vml({ type: TYPES.curvedArrow, spt: 105, x: colStart(3), w: FIELD, h: HEIGHT, z: order(13) }),
      vml({ type: TYPES.can, spt: 22, x: colStart(4), w: HEIGHT, h: HEIGHT, z: order(14) }),
    ]),
    labels(3, ['B. rotation 30.5°, as fd', 'adj without a value', `Fill ${ACCENT_SHORT}`, `Line ${ACCENT_SHORT}`]),
    anchor(3, [
      vml({
        type: TYPES.arrow, spt: 13, x: colStart(1), y: 2 * LINE, w: FIELD, h: 2 * LINE, z: order(15), rotation: `${30.5 * 65536}fd`, attrs: ' adj="14400"',
      }),
      // 45 degrees below the axis: 2949120 / 65536.
      vml({
        type: TYPES.arc, spt: 19, x: colStart(2), w: 3 * LINE, h: Math.round((3 * LINE * 36873) / 21600), z: order(16),
        attrs: ' coordsize="21600,36873" adj=",2949120" path="wr-21600,,21600,43200,,,15273,36873nfewr-21600,,21600,43200,,,15273,36873l,21600nsxe"',
      }),
      vml({ x: colStart(3), w: FIELD, h: HEIGHT, z: order(17), attrs: ` coordsize="21600,21600" path="m,l21600,r,21600l,21600xe" fillcolor="${ACCENT_SHORT}"` }),
      vml({ x: colStart(4), w: FIELD, h: HEIGHT, z: order(18), attrs: ` coordsize="21600,21600" path="m,l21600,r,21600l,21600xe" strokecolor="${ACCENT_SHORT}" strokeweight="3pt"` }),
    ]),
    labels(4, ['C. In front of the text', '', 'Behind the text', '']),
    {
      kind: 'p', at: rowLine(4) + 2, height: 7, cols: [3, 4],
      runs: [
        vml({
          x: colStart(1) + 2 * LINE, y: LINE, w: FIELD, h: 6 * LINE, z: order(19), attrs: ` coordsize="21600,21600" path="${CALLOUT_PATH}"`, content: calloutText,
        }),
        picture({ id: 1, x: colStart(1), w: HALF, h: 7 * LINE, z: order(10) }),
        vml({
          x: colStart(3), y: lineTop(2), w: HALF, h: LINE, z: order(3) - BEHIND,
          attrs: ` coordsize="21600,21600" path="m,l21600,r,21600l,21600xe" fillcolor="#${COLOR.accent}" stroked="f"`,
        }),
        vml({
          x: colStart(3), y: lineTop(6), w: HALF, h: LINE, z: order(1) - BEHIND,
          attrs: ` coordsize="21600,21600" path="m,l21600,r,21600l,21600xe" fillcolor="#${COLOR.accent}" stroked="f"`,
        }),
        picture({ id: 2, x: colStart(4), w: FIELD, h: 7 * LINE, z: order(2), behind: true }),
        run('Text above both bands.'), '<w:r><w:br/></w:r>',
        run('Band over the picture'), ...Array(4).fill('<w:r><w:br/></w:r>'),
        run('Band under the picture'),
      ],
    },
  ], {
    ns: [R_NS, WP_NS, A_NS, PIC_NS, ...VML_NS],
    parts: { 'word/media/image1.png': ORIENT_PNG },
    defaults: { png: 'image/png' },
    rels: [['rId3', 'image', 'media/image1.png']],
  });
};

export default {
  id: 'docx-192',
  slug: 'vml-shapes',
  format: 'docx',
  title: 'VML shapes',
  covers: [
    'word/document.xml|w:pict>v:shapetype',
    'word/document.xml|v:shapetype>v:formulas',
    'word/document.xml|v:formulas>v:f',
    'word/document.xml|w:pict>v:shape',
    'word/document.xml|v:shape@adj',
    'word/document.xml|v:shape@path',
    'word/document.xml|v:shape>v:textbox',
    'word/document.xml|wp:anchor@behindDoc',
    'word/document.xml|wp:anchor@relativeHeight',
  ],
  parts,
};
