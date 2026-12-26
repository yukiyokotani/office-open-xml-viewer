import { COLOR, FONT, LANG, PPTX } from '../lib/grid.mjs';
import { NO_LINE, field, header, pptxPackage, shape, solid, textBox, xfrm } from '../lib/pptx.mjs';

// Two-stop gradients along each a:path (ECMA-376 §20.1.8.46), gradients on
// lines and their arrowheads (§20.1.8.33 inside a:ln), and the letter spacing
// (a:rPr@spc) that follows the last glyph of an aligned line.
const { LINE } = PPTX;
const NO_FILL = '<a:noFill/>';
const stop = (pos, rgb) => `<a:gs pos="${pos}"><a:srgbClr val="${rgb}"/></a:gs>`;
const gradient = (from, to, shade) => `<a:gradFill rotWithShape="1"><a:gsLst>${stop(0, from)}${stop(100000, to)}</a:gsLst>${shade}</a:gradFill>`;
const path = (kind, l = 50000, t = l, r = l, b = l) => `<a:path path="${kind}"><a:fillToRect l="${l}" t="${t}" r="${r}" b="${b}"/></a:path>`;
const LINEAR = '<a:lin ang="0" scaled="0"/>';
const gradientLine = (ends = '') => `<a:ln w="${LINE}" cap="flat">${gradient(COLOR.ink, COLOR.accent, LINEAR)}<a:prstDash val="solid"/><a:miter lim="800000"/>${ends}</a:ln>`;
const TAIL = '<a:tailEnd type="triangle" w="med" len="med"/>';

const column = (i, row) => field(1 + 3 * i, 3 + 3 * i, row, row);
// The drawing keeps the first six lines of a field, its caption the last two.
const drawing = (i, row) => ({ ...column(i, row), cy: 6 * LINE });
const caption = (id, i, row, lines) => {
  const f = column(i, row);
  return textBox(id, `Caption ${id}`, { ...f, y: f.y + 7 * LINE, cy: 2 * LINE },
    lines.map((text, j) => ({ style: 'caption', bold: j === 0, text })));
};

const PATHS = [
  ['rect', path('rect'), ['a:path rect', 'fillToRect at the centre']],
  ['rect', path('shape'), ['a:path shape', 'fillToRect at the centre']],
  ['rect', path('rect', 100000, 100000, 0, 0), ['a:path rect', 'fillToRect at the right bottom corner']],
  ['ellipse', path('circle'), ['a:path circle', 'fillToRect at the centre, on an ellipse']],
];

const connector = (id, name, box, prst, ln) => (
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>`
  + `<p:spPr>${xfrm(box)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${ln}</p:spPr></p:cxnSp>`);
const inset = (i) => ({ ...drawing(i, 3), y: drawing(i, 3).y + LINE, cy: 4 * LINE });
const straight = (i) => ({ ...drawing(i, 3), y: drawing(i, 3).y + 3 * LINE, cy: 0 });

const spaced = (id, name, i, algn) => {
  const para = (spc, text) => `<a:p><a:pPr algn="${algn}"><a:lnSpc><a:spcPts val="${PPTX.TYPE.caption.leading}"/></a:lnSpc></a:pPr>`
    + `<a:r><a:rPr lang="${LANG.latin}" sz="1000" spc="${spc}"><a:latin typeface="${FONT.latin}"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>`
    + `<p:spPr>${xfrm(drawing(i, 4))}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${solid(COLOR.accent)}${NO_LINE}</p:spPr>`
    + '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
    + `${para(0, 'spc 0')}${para(600, 'spc 6 pt')}${para(1200, '12 pt')}${para(600, 'spaced words that wrap')}</p:txBody></p:sp>`;
};

export default {
  id: 'pptx-033',
  slug: 'gradient-lines-paths',
  format: 'pptx',
  title: 'Gradient paths and lines',
  covers: [
    'ppt/slides/slide1.xml|a:path@path=rect',
    'ppt/slides/slide1.xml|a:path@path=shape',
    'ppt/slides/slide1.xml|a:ln>a:gradFill',
    'ppt/slides/slide1.xml|a:ln>a:tailEnd',
    'ppt/slides/slide1.xml|a:rPr@spc',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-033',
      title: 'Gradient paths and lines',
      verify: [
        'Verify: rect and shape draw the same four-sided pyramid; every line runs from black to cyan and its arrowhead is cyan.',
        'Row 4: the space after a letter also follows the last one, so spaced lines end 6 and 12 pt before the right edge.',
      ],
    }),
    ...PATHS.flatMap(([prst, shade, lines], i) => [
      shape(3 + 2 * i, `Path ${i + 1}`, drawing(i, 2), prst, gradient(COLOR.paper, COLOR.ink, shade), NO_LINE),
      caption(4 + 2 * i, i, 2, lines),
    ]),
    connector(11, 'Line', straight(0), 'line', gradientLine()),
    caption(12, 0, 3, ['Line, 12 pt', 'black to cyan, a:lin ang 0']),
    connector(13, 'Arrow', straight(1), 'straightConnector1', gradientLine(TAIL)),
    caption(14, 1, 3, ['Line with a tail end', 'triangle, medium']),
    connector(15, 'Bent connector', inset(2), 'bentConnector3', gradientLine(TAIL)),
    caption(16, 2, 3, ['Bent connector', 'triangle, medium']),
    shape(17, 'Outline', inset(3), 'rect', NO_FILL, gradientLine()),
    caption(18, 3, 3, ['Outline, 12 pt', 'spans the stroke, not the shape box']),
    ...[['l', 'Left'], ['ctr', 'Centred'], ['r', 'Flush right'], ['just', 'Justified']].flatMap(([algn, name], i) => [
      spaced(19 + 2 * i, name, i, algn),
      caption(20 + 2 * i, i, 4, [`algn ${algn}`, 'spc 0, 6, 12 and 6 pt']),
    ]),
  ]),
};
