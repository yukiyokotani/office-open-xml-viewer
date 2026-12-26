import { COLOR, PPTX } from '../lib/grid.mjs';
import { png } from '../lib/png.mjs';
import { NO_LINE, field, header, line, pptxPackage, textBox, xfrm } from '../lib/pptx.mjs';

// Rows 2 and 3: a:stretch/a:fillRect moves the edges of a picture against the
// box of the shape it fills, inward by positive and outward by negative
// percentages (ECMA-376 §20.1.8.30); the shape clips the picture.
// Row 4: the outline of a picture. That of a flat p:pic lies outside the
// picture, that of a p:pic with a bevel or of a shape filled with a picture is
// centred on its edge.
const PT = 12700;
const LINE_PT = PPTX.LINE / PT;
const BOX = field(1, 2, 2, 2);
const W = Math.round(BOX.cx / PT);
const H = Math.round(BOX.cy / PT);
// A checkerboard of 12 px squares inside a 4 px ink frame.
const PICTURE = png(W, H, [COLOR.paper, COLOR.accent, COLOR.ink], [
  ...Array.from({ length: Math.ceil(W / LINE_PT) * Math.ceil(H / LINE_PT) }, (_, i) => [
    (i % Math.ceil(W / LINE_PT)) * LINE_PT, Math.floor(i / Math.ceil(W / LINE_PT)) * LINE_PT, i])
    .filter(([x, y]) => (x + y) / LINE_PT % 2 === 0)
    .map(([x, y]) => [x, y, Math.min(LINE_PT, W - x), Math.min(LINE_PT, H - y), 1]),
  [0, 0, W, 4, 2], [0, H - 4, W, 4, 2], [0, 0, 4, H, 2], [W - 4, 0, 4, H, 2],
]);

const edges = (name, values) => `<a:${name}${Object.entries(values).map(([edge, value]) => ` ${edge}="${value}"`).join('')}/>`;
const blip = (rect, crop) => `<a:blip r:embed="rId2"/>${crop ? edges('srcRect', crop) : ''}<a:stretch>${edges('fillRect', rect)}</a:stretch>`;
const geometry = (prst) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`;
// The picture starts below the two lines of its label.
const below = (box) => ({ ...box, y: box.y + 2 * PPTX.LINE, cy: box.cy - 2 * PPTX.LINE });
const label = (id, box, texts) => textBox(id, texts[0], { ...box, cy: 2 * PPTX.LINE },
  texts.map((text, i) => ({ style: 'caption', bold: i === 0, text })));
const filled = (id, box, prst, fill, ln) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Picture fill ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
  + `<p:spPr>${xfrm(box)}${geometry(prst)}<a:blipFill rotWithShape="1">${fill}</a:blipFill>${ln}</p:spPr></p:sp>`;
const picture = (id, box, prst, ln, more = '') => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}" descr="Checkerboard"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>`
  + `<p:blipFill>${blip({})}</p:blipFill><p:spPr>${xfrm(box)}${geometry(prst)}${ln}${more}</p:spPr></p:pic>`;

const FILLS = [
  ['No inset', 'fillRect', 'rect', {}],
  ['Inset 25 % left', 'l="25000"', 'rect', { l: 25000 }],
  ['Inset 25 % all', 'l, t, r, b="25000"', 'rect', { l: 25000, t: 25000, r: 25000, b: 25000 }],
  ['Beyond the shape', 'l, r="-25000"', 'rect', { l: -25000, r: -25000 }],
  ['Moved right', 'l="25000" r="-25000"', 'rect', { l: 25000, r: -25000 }],
  ['Ellipse', 't, b="-25000"', 'ellipse', { t: -25000, b: -25000 }],
];
const CROPPED = [
  ['Cropped', 'srcRect l="50000"', 'rect', {}, { l: 50000 }],
  ['Cropped, inset', 'l="50000"; l="25000"', 'rect', { l: 25000 }, { l: 50000 }],
  ['Cropped, beyond', 'l="50000"; r="-25000"', 'rect', { r: -25000 }, { l: 50000 }],
];
const OUTLINE = line(PPTX.LINE / 2);
const DOTS = OUTLINE.replace('>', ' cap="rnd">').replace('</a:ln>', '<a:prstDash val="sysDot"/></a:ln>');
const BEVEL = '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
  + `<a:sp3d><a:bevelT w="${2 * PT}" h="${2 * PT}"/></a:sp3d>`;
const OUTLINES = [
  ['Flat p:pic', 'outside', (id, box) => picture(id, box, 'rect', OUTLINE)],
  ['Flat, triangle', 'outside, mitred', (id, box) => picture(id, box, 'triangle', OUTLINE)],
  ['Flat, roundRect', 'outside', (id, box) => picture(id, box, 'roundRect', OUTLINE)],
  ['Flat, ellipse', 'outside, round dots', (id, box) => picture(id, box, 'ellipse', DOTS)],
  ['p:pic with a bevel', 'centred on the edge', (id, box) => picture(id, box, 'rect', OUTLINE, BEVEL)],
  ['p:sp, picture fill', 'centred on the edge', (id, box) => filled(id, box, 'rect', blip({}), OUTLINE)],
];
// One line of room above and below for the outline.
const inner = (box) => ({ ...box, y: box.y + PPTX.LINE, cy: box.cy - 2 * PPTX.LINE });

const fills = (first, row, cases) => cases.flatMap(([title, value, prst, rect, crop], i) => {
  const box = field(1 + 2 * i, 2 + 2 * i, row, row);
  return [label(first + 2 * i, box, [title, value]), filled(first + 2 * i + 1, below(box), prst, blip(rect, crop), NO_LINE)];
});

export default {
  id: 'pptx-039',
  slug: 'picture-stretch-outline',
  format: 'pptx',
  title: 'Picture stretch and outline',
  covers: [
    'ppt/slides/slide1.xml|a:stretch>a:fillRect',
    'ppt/slides/slide1.xml|a:fillRect@l',
    'ppt/slides/slide1.xml|a:fillRect@t',
    'ppt/slides/slide1.xml|a:blipFill>a:srcRect',
    'ppt/slides/slide1.xml|p:pic>p:spPr',
    'ppt/slides/slide1.xml|p:spPr>a:sp3d',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-039',
      title: 'Picture stretch and outline',
      verify: [
        'Verify: rows 2 and 3 show the framed picture from edge to edge of the rectangle that a:fillRect leaves of the shape, cut at',
        'the shape. Row 4: the first four outlines leave the picture whole; the last two cover 3 pt of it on every side.',
      ],
    }),
    ...fills(3, 2, FILLS),
    ...fills(15, 3, CROPPED),
    textBox(21, 'Caption', field(7, 12, 3, 3), [
      { style: 'caption', text: `Picture: ${W} × ${H} px, squares of ${LINE_PT} px in a frame of 4 px.` },
      { style: 'caption', text: 'Row 2: a:stretch with the a:fillRect edges named; none is 0.' },
      { style: 'caption', text: 'Row 3: a:srcRect keeps the right half; the second value is the a:fillRect edge.' },
      { style: 'caption', text: 'Row 4: outlines of 6 pt.' },
    ]),
    ...OUTLINES.flatMap(([title, where, draw], i) => {
      const box = field(1 + 2 * i, 2 + 2 * i, 4, 4);
      return [label(22 + 2 * i, box, [title, where]), draw(23 + 2 * i, inner(below(box)))];
    }),
  ], {
    parts: { 'ppt/media/image1.png': PICTURE },
    rels: [['rId2', 'image', '../media/image1.png']],
    defaults: { png: 'image/png' },
  }),
};
