import { COLOR, PPTX } from '../lib/grid.mjs';
import { NO_LINE, field, header, line, pptxPackage, solid, textBox, xfrm } from '../lib/pptx.mjs';

// An inner shadow (ECMA-376 §20.1.8.40) is cast by the fill of a shape. It is
// equally dark at the same distance from the geometry under every outline, and
// the outline is painted over it, unshaded.
const PT = 12700;
const OUTLINES = [['No outline', 0], ['Outline 3 pt', 3], ['Outline 12 pt', 12]];
const DIRECTIONS = [['from the top left', 2700000], ['from all sides', undefined]];
const shadow = (dir) => `<a:effectLst><a:innerShdw blurRad="${PPTX.LINE}"${dir === undefined ? '' : ` dist="${PPTX.LINE / 2}" dir="${dir}"`}>`
  + `<a:srgbClr val="${COLOR.ink}"><a:alpha val="50000"/></a:srgbClr></a:innerShdw></a:effectLst>`;

const shape = (id, box, prst, width, dir) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${prst} ${width} pt"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
  + `<p:spPr>${xfrm(box)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${solid(COLOR.paper)}`
  + `${width ? line(width * PT, COLOR.accent) : NO_LINE}${shadow(dir)}</p:spPr></p:sp>`;

export default {
  id: 'pptx-041',
  slug: 'inner-shadow-outline',
  format: 'pptx',
  title: 'Inner shadow under an outline',
  covers: [
    'ppt/slides/slide1.xml|a:effectLst>a:innerShdw',
    'ppt/slides/slide1.xml|a:innerShdw@blurRad',
    'ppt/slides/slide1.xml|a:innerShdw@dist',
    'ppt/slides/slide1.xml|a:srgbClr>a:alpha',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-041',
      title: 'Inner shadow under an outline',
      verify: [
        'Verify: along a row the shadow keeps its strength and its reach; a thicker outline only covers more of it.',
        'The outlines are plain cyan, without shade.',
      ],
    }),
    ...DIRECTIONS.flatMap(([, dir], r) => ['rect', 'ellipse'].flatMap((prst, half) => OUTLINES.map(([, width], i) => {
      const at = field(1 + 2 * (3 * half + i), 2 + 2 * (3 * half + i), 2 + r, 2 + r);
      return shape(3 + r * 6 + half * 3 + i, { ...at, y: at.y + PPTX.LINE, cy: at.cy - 2 * PPTX.LINE },
        prst, width, dir);
    }))),
    textBox(15, 'Caption', field(1, 12, 4, 4), [
      { style: 'caption', text: `Columns, twice: ${OUTLINES.map(([name]) => name).join('; ')}. Black at 50 %, blurRad ${PPTX.LINE} EMU.` },
      ...DIRECTIONS.map(([name, dir], r) => ({
        style: 'caption', text: `Row ${2 + r}: ${name}, ${dir === undefined ? 'dist and dir omitted' : `dist ${PPTX.LINE / 2} EMU, dir ${dir}`}.`,
      })),
    ]),
  ]),
};
