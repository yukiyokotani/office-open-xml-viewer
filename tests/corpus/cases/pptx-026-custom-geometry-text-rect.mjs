import { COLOR, OUTLINED_INSET, PPTX } from '../lib/grid.mjs';
import { field, header, line, paragraph, pptxPackage, solid, textBox, xfrm } from '../lib/pptx.mjs';

// ECMA-376 §20.1.9.22: a:custGeom/a:rect is the text rectangle of a custom
// geometry. Its l/t/r/b are guide names or literals in the shape's coordinate
// space, resolved against the same guides as the paths. Each card's paths are
// in the shape's own coordinates (path w/h = the shape extent), so the cyan
// path can name the very guides of a:rect and paint the text rectangle; the
// second path is the outline. The text is inset by OUTLINED_INSET within the
// text rectangle.
const PT = 12700;
const INSET = OUTLINED_INSET;
const insetBodyPr = `<a:bodyPr wrap="square" lIns="${INSET}" tIns="${INSET}" rIns="${INSET}" bIns="${INSET}" anchor="t"><a:noAutofit/></a:bodyPr>`;

const pt = (x, y) => `<a:pt x="${x}" y="${y}"/>`;
const rectPath = (box, [l, t, r, b], paint) => `<a:path w="${box.cx}" h="${box.cy}"${paint}>`
  + `<a:moveTo>${pt(l, t)}</a:moveTo><a:lnTo>${pt(r, t)}</a:lnTo><a:lnTo>${pt(r, b)}</a:lnTo><a:lnTo>${pt(l, b)}</a:lnTo><a:close/></a:path>`;

const card = (id, name, box, { av = '', gd = '', rect }, label) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
  + `<p:spPr>${xfrm(box)}<a:custGeom><a:avLst>${av}</a:avLst><a:gdLst>${gd}</a:gdLst><a:ahLst/><a:cxnLst/>`
  + `<a:rect l="${rect[0]}" t="${rect[1]}" r="${rect[2]}" b="${rect[3]}"/>`
  + `<a:pathLst>${rectPath(box, rect, ' stroke="0"')}${rectPath(box, ['l', 't', 'r', 'b'], ' fill="none"')}</a:pathLst></a:custGeom>`
  + `${solid(COLOR.accent)}${line(PT)}</p:spPr>`
  + `<p:txBody>${insetBodyPr}<a:lstStyle/>${paragraph({ style: 'text', bold: true, text: label })}</p:txBody></p:sp>`;

const box = (c1) => field(c1, c1 + 2, 2, 3);
const CARDS = [
  ['Built-in guides', { rect: ['hc', 'vc', 'r', 'b'] }, [
    'A  a:rect l="hc" t="vc" r="r" b="b"',
    'Built-in guides: the lower-right quarter.',
  ]],
  ['Shape guides', {
    av: '<a:gd name="adj" fmla="val 50000"/>',
    gd: '<a:gd name="x1" fmla="*/ w 1 3"/><a:gd name="y1" fmla="*/ h adj 100000"/>',
    rect: ['x1', 't', 'r', 'y1'],
  }, [
    'B  a:rect l="x1" t="t" r="r" b="y1"',
    'x1 = w / 3 (a:gdLst), y1 = h × adj with',
    'adj = 50 % (a:avLst): the upper right',
    'two thirds of the top half.',
  ]],
  ['Literal coordinates', { rect: [0, 0, 2 * PPTX.STEP, box(7).cy] }, [
    'C  a:rect l="0" t="0"',
    `r="${2 * PPTX.STEP}" b="${box(7).cy}": literals in EMU,`,
    'the left two columns with their gutters.',
  ]],
  ['Whole frame', { rect: ['l', 't', 'r', 'b'] }, [
    'D  a:rect l="l" t="t" r="r" b="b"',
    'Control: the whole frame, as',
    'PowerPoint writes it by default.',
  ]],
];

export default {
  id: 'pptx-026',
  slug: 'custom-geometry-text-rect',
  format: 'pptx',
  title: 'Custom geometry text rectangle',
  covers: [
    'ppt/slides/slide1.xml|a:custGeom>a:rect',
    'ppt/slides/slide1.xml|a:rect@l',
    'ppt/slides/slide1.xml|a:rect@t',
    'ppt/slides/slide1.xml|a:rect@r',
    'ppt/slides/slide1.xml|a:rect@b',
    'ppt/slides/slide1.xml|a:custGeom>a:avLst',
    'ppt/slides/slide1.xml|a:custGeom>a:gdLst',
    'ppt/slides/slide1.xml|a:gdLst>a:gd',
    'ppt/slides/slide1.xml|a:path@stroke',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-026',
      title: 'Custom geometry text rectangle',
      verify: [
        'Verify: each card\'s letter sits in the top-left corner of its cyan area, inset 12 pt; the cyan area is',
        'the card\'s a:rect, painted by a path that names the same guides. D is the whole-frame control.',
      ],
    }),
    ...CARDS.flatMap(([name, geometry, lines], i) => {
      const c1 = 1 + 3 * i;
      return [
        card(3 + 2 * i, name, box(c1), geometry, String.fromCharCode(65 + i)),
        textBox(4 + 2 * i, `Caption ${i + 1}`, field(c1, c1 + 2, 4, 4), lines.map((text, j) => ({ style: 'caption', bold: j === 0, text }))),
      ];
    }),
  ]),
};
