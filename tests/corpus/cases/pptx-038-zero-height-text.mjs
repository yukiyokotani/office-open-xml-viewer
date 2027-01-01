import { PPTX } from '../lib/grid.mjs';
import { field, header, line, paragraph, pptxPackage, textBox, xfrm } from '../lib/pptx.mjs';

// A shape whose a:ext has cy="0" and text keeps that height: its outline is a
// rule, and the text hangs from the point the crossed insets leave, is centred
// on it or stands on it (a:bodyPr@anchor, ECMA-376 §21.1.2.1.1). a:spAutoFit
// changes nothing.
const ANCHORS = [['t', 'hangs from'], ['ctr', 'centred on'], ['b', 'stands on']];
const TOP = 3 * PPTX.LINE;
const BOTTOM = PPTX.LINE;
const RULE = 12700;

const flat = (id, column, row, anchor, texts, { insets, fit }) => {
  const at = field(column, column + 1, row, row);
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${anchor}${insets ? ', insets' : ''}, ${fit}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
    + `<p:spPr>${xfrm({ ...at, y: at.y + 4 * PPTX.LINE, cy: 0 })}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>${line(RULE)}</p:spPr>`
    + `<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="${insets ? TOP : 0}" rIns="0" bIns="${insets ? BOTTOM : 0}" anchor="${anchor}"><a:${fit}/></a:bodyPr><a:lstStyle/>`
    + `${texts.map((text) => paragraph({ style: 'caption', text })).join('')}</p:txBody></p:sp>`;
};

const row = (first, r, fit) => [false, true].flatMap((insets, half) => ANCHORS.map(([anchor, how], i) => (
  flat(first + half * 3 + i, 1 + 2 * (half * 3 + i), r, anchor,
    [`anchor ${anchor}`, insets ? `${how} 12 pt below` : `${how} the rule`], { insets, fit })
)));

export default {
  id: 'pptx-038',
  slug: 'zero-height-text',
  format: 'pptx',
  title: 'Text in a box of no height',
  insets: true,
  covers: [
    'ppt/slides/slide1.xml|a:ext@cy',
    'ppt/slides/slide1.xml|a:bodyPr@anchor=ctr',
    'ppt/slides/slide1.xml|a:bodyPr@anchor=b',
    'ppt/slides/slide1.xml|a:bodyPr>a:spAutoFit',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-038',
      title: 'Text in a box of no height',
      verify: [
        'Verify: every shape is a rule. The first three texts of a row hang from it, are centred on it and stand on it;',
        'the other three do so 12 pt below it. Row 3 looks the same as row 2.',
      ],
    }),
    ...row(3, 2, 'noAutofit'),
    ...row(9, 3, 'spAutoFit'),
    textBox(15, 'Caption', field(1, 6, 4, 4), [
      { style: 'caption', text: 'All shapes: prstGeom rect, a:ext cy="0", 1 pt outline, two lines of 10/12 pt.' },
      { style: 'caption', text: `Columns 7 to 12: tIns ${TOP}, bIns ${BOTTOM} EMU; they cross ${(TOP - BOTTOM) / 2} EMU below the rule.` },
      { style: 'caption', text: 'Row 2: a:noAutofit. Row 3: a:spAutoFit.' },
    ]),
  ]),
};
