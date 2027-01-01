import { COLOR, PPTX } from '../lib/grid.mjs';
import { NO_LINE, field, header, paragraph, pptxPackage, solid, textBox, xfrm } from '../lib/pptx.mjs';

// Where the text of a shape starts: the text rectangle of a preset
// (ECMA-376 §20.1.9.22), the insets of a turned body, which stay on the sides
// of the shape (§21.1.2.1.1), and the left margin a hanging first line tabs to.
const PRESETS = ['round2SameRect', 'parallelogram', 'homePlate', 'rightArrow', 'flowChartDecision', 'hexagon'];
const ADJUST = { round2SameRect: '<a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val 0"/>' };
const VERTS = ['horz', 'vert', 'eaVert', 'vert270'];
// Left, top, right and bottom insets of one to four baselines.
const INSETS = [1, 2, 3, 4].map((lines) => lines * PPTX.LINE);

const framed = (id, name, box, prst, body, texts) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
  + `<p:spPr>${xfrm(box)}<a:prstGeom prst="${prst}"><a:avLst>${ADJUST[prst] ?? ''}</a:avLst></a:prstGeom>${solid(COLOR.accent)}${NO_LINE}</p:spPr>`
  + `<p:txBody><a:bodyPr ${body} anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>`
  + `${texts.map((text) => paragraph({ style: 'caption', text })).join('')}</p:txBody></p:sp>`;

const hanging = (text) => ({
  xml: `<a:p><a:pPr marL="${PPTX.STEP}" indent="-${PPTX.STEP}"><a:lnSpc><a:spcPts val="${PPTX.TYPE.text.leading}"/></a:lnSpc><a:buNone/></a:pPr>`
    + `<a:r><a:rPr lang="en-GB" sz="${PPTX.TYPE.text.sz}"/><a:t>${text}</a:t></a:r></a:p>`,
});

export default {
  id: 'pptx-029',
  slug: 'text-frames',
  format: 'pptx',
  title: 'Text frames of shapes',
  insets: true,
  covers: [
    ...PRESETS.slice(1).map((prst) => `ppt/slides/slide1.xml|a:prstGeom@prst=${prst}`),
    'ppt/slides/slide1.xml|a:bodyPr@vert=vert',
    'ppt/slides/slide1.xml|a:bodyPr@vert=eaVert',
    'ppt/slides/slide1.xml|a:bodyPr@lIns',
    'ppt/slides/slide1.xml|a:bodyPr@bIns',
    'ppt/slides/slide1.xml|a:pPr@indent',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-029',
      title: 'Text frames of shapes',
      verify: [
        'Verify: row 2 text starts at the top left of each text rectangle, inside the shape. Row 3 text keeps 12, 24, 36 and',
        '48 pt from the left, top, right and bottom sides of the shape, however it is turned. Row 4 tabs reach column 2.',
      ],
    }),
    ...PRESETS.map((prst, i) => framed(3 + i, prst, field(1 + 2 * i, 2 + 2 * i, 2, 2), prst,
      'wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"', [prst.replace('flowChart', ''), 'line 2'])),
    ...VERTS.map((vert, i) => framed(9 + i, `Insets ${vert}`, field(1 + 3 * i, 3 + 3 * i, 3, 3), 'rect',
      `vert="${vert}" wrap="square" ${['lIns', 'tIns', 'rIns', 'bIns'].map((side, k) => `${side}="${INSETS[k]}"`).join(' ')}`,
      [vert, '2nd'])),
    textBox(13, 'Hanging tabs', field(1, 6, 4, 4), [
      hanging('A\tmarL and indent of one module,'),
      hanging('B\tno bullet and no tab stop:'),
      hanging('C\tthe tab ends at marL.'),
    ]),
    textBox(14, 'Caption', field(7, 12, 4, 4), [
      { style: 'caption', text: 'Row 2: zero insets; round2SameRect has adj1 50 %, the others their default adjustments.' },
      { style: 'caption', text: `Row 3: lIns ${INSETS[0]}, tIns ${INSETS[1]}, rIns ${INSETS[2]}, bIns ${INSETS[3]} EMU, anchor t.` },
      { style: 'caption', text: `Row 4: marL ${PPTX.STEP}, indent -${PPTX.STEP} EMU; the default tab grid is 1 in.` },
    ]),
  ]),
};
