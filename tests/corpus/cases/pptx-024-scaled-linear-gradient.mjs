import { COLOR, PPTX } from '../lib/grid.mjs';
import { NO_LINE, field, header, pptxPackage, shape, textBox } from '../lib/pptx.mjs';

// a:lin ang 2700000 (45 degrees). With scaled="1" the angle is scaled with the
// shape: tan(effective) = (width / height) * tan(45 deg), so a 4:3 shape
// renders at atan(4/3) = 53.13 degrees; with scaled="0" it stays at 45 degrees
// whatever the aspect. Square shapes show no difference, so every shape here
// is wide: 4:1 (3657600 x 914400, 288 x 72 pt) and 4:3 (3657600 x 2743200,
// 288 x 216 pt). Black at the start, cyan at the end.
const gradient = (scaled) => `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="${COLOR.ink}"/></a:gs>`
  + `<a:gs pos="100000"><a:srgbClr val="${COLOR.accent}"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="${scaled}"/></a:gradFill>`;
const W = PPTX.w(1, 4); // 288 pt
const WIDE = { cx: W, cy: 6 * PPTX.LINE }; // 4:1
const FOUR_THREE = { cx: W, cy: 18 * PPTX.LINE }; // 4:3
const deg = (rad) => ((rad * 180) / Math.PI).toFixed(2);
const scaledDeg = (w, h) => deg(Math.atan((w / h) * Math.tan(Math.PI / 4)));
const wide = scaledDeg(WIDE.cx, WIDE.cy);
const fourThree = scaledDeg(FOUR_THREE.cx, FOUR_THREE.cy);

const at = (c1, y, size) => ({ x: PPTX.x(c1), y, ...size });
const cap = (id, name, box, lines) => textBox(id, name, box, lines.map((text, i) => ({ style: 'caption', bold: i === 0, text })));
const below = (c1, y) => ({ x: PPTX.x(c1), y: y + 7 * PPTX.LINE, cx: W, cy: 2 * PPTX.LINE });
const row2 = PPTX.y(2);
const row3 = PPTX.y(3);

export default {
  id: 'pptx-024',
  slug: 'scaled-linear-gradient',
  format: 'pptx',
  title: 'Scaled linear gradients',
  covers: [
    'ppt/slides/slide1.xml|p:spPr>a:gradFill',
    'ppt/slides/slide1.xml|a:gradFill>a:lin',
    'ppt/slides/slide1.xml|a:lin@ang',
    'ppt/slides/slide1.xml|a:lin@scaled',
    'ppt/slides/slide1.xml|a:gradFill@rotWithShape',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-024',
      title: 'Scaled linear gradients',
      verify: [
        'Verify: with scaled 1 the gradient lines of a wide shape tilt steeper than 45 degrees, as each caption states;',
        'with scaled 0 the same fill stays at 45 degrees. Black is at the start of the gradient, cyan at the end.',
      ],
    }),
    shape(3, 'Wide scaled', at(1, row2, WIDE), 'rect', gradient(1), NO_LINE),
    shape(4, 'Wide unscaled', at(5, row2, WIDE), 'rect', gradient(0), NO_LINE),
    cap(5, 'Caption wide scaled', below(1, row2), [
      'A  4:1, 288 x 72 pt, scaled 1',
      `Effective angle ${wide} degrees: atan(4 x tan 45).`,
    ]),
    cap(6, 'Caption wide unscaled', below(5, row2), [
      'B  4:1, 288 x 72 pt, scaled 0',
      'Effective angle 45.00 degrees.',
    ]),
    cap(7, 'Caption rule', field(9, 12, 2, 2), [
      'a:lin ang 2700000 (45 degrees)',
      'scaled 1: tan(effective) = width / height x tan(ang).',
      'scaled 0: the angle is used as written.',
      'A and B share the fill and the size and differ only in scaled.',
    ]),
    shape(8, 'Four to three scaled', at(1, row3, FOUR_THREE), 'rect', gradient(1), NO_LINE),
    shape(9, 'Four to three unscaled', at(5, row3, FOUR_THREE), 'rect', gradient(0), NO_LINE),
    cap(10, 'Caption 4:3', field(9, 12, 3, 3), [
      'C  4:3, 288 x 216 pt, scaled 1',
      `Effective angle ${fourThree} degrees: atan(4/3).`,
      'D  4:3, 288 x 216 pt, scaled 0',
      'Effective angle 45.00 degrees.',
      'C is the left shape, D the right one.',
    ]),
  ]),
};
