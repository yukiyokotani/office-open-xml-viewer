import { COLOR, DOCX } from '../lib/grid.mjs';
import { A_NS } from '../lib/drawing.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';
import { anchor } from '../lib/wml.mjs';

// The outline of a text box (ECMA-376 §20.1.2.2.24) and its text. The
// specification does not say whether the insets of wps:bodyPr start at the
// edge of the shape or inside its outline. Word starts them inside, half the
// outline width from the edge, and does so whether or not the outline is
// painted. The outline is two baselines wide, so the text moves by one
// baseline down and by the same length to the right.
//   A. A painted outline.
//   B. The same width with a:noFill.
//   C. The same width without a fill element.
//   D. a:noFill without a width: the text starts at the edge.
const { emu, LINE, colStart, span, lineTop, rowLine } = DOCX;
const OUTLINE = emu(2 * LINE);
const W = emu(span(3, 4));
const H = emu(5 * LINE);
const BOXES = [
  { name: 'A. Outline painted', ln: `<a:ln w="${OUTLINE}"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln>` },
  { name: 'B. Outline with a:noFill', ln: `<a:ln w="${OUTLINE}"><a:noFill/></a:ln>` },
  { name: 'C. Outline without a fill', ln: `<a:ln w="${OUTLINE}"/>` },
  { name: 'D. No outline', ln: '<a:ln><a:noFill/></a:ln>' },
];
const box = ({ name, ln }, index) => anchor({
  id: index + 1,
  h: { from: 'margin', offset: emu(colStart(3)) },
  v: { from: 'margin', offset: emu(lineTop(rowLine(index + 2) + 1)) },
  cx: W, cy: H,
  graphic: '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>'
    + `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${W}" cy="${H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
    + `<a:solidFill><a:srgbClr val="${COLOR.accent}"/></a:solidFill>${ln}</wps:spPr>`
    + `<wps:txbx><w:txbxContent><w:p>${run(name)}</w:p><w:p>${run('Second line')}</w:p></w:txbxContent></wps:txbx>`
    + '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>'
    + '</wps:wsp></a:graphicData></a:graphic>',
}).replace(/^<w:r>(.*)<\/w:r>$/su, '<w:r><mc:AlternateContent><mc:Choice Requires="wps">$1</mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>')
  .replace('name="Picture', 'name="Text box');

export default {
  id: 'docx-161',
  slug: 'unpainted-outline-inset',
  format: 'docx',
  title: 'Text box with an outline that is not painted',
  covers: [
    'word/document.xml|a:ln@w',
    'word/document.xml|a:ln>a:noFill',
    'word/document.xml|a:ln>a:solidFill',
    'word/document.xml|wps:wsp>wps:txbx',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-161',
      title: 'Unpainted outline',
      verify: [
        'Verify: the text of A, B and C starts at the same distance',
        'from the edges of its box, that of D in the corner.',
      ],
    }),
    {
      kind: 'p', at: rowLine(2), cols: [1, 2], height: 4,
      runs: [...BOXES.map(box), run('The boxes A to D have the same size and no'), '<w:r><w:br/></w:r>',
        run('insets. The outline of A, B and C is 24 pt wide,'), '<w:r><w:br/></w:r>',
        run('half of it inside the box, and painted in A only.')],
    },
  ], {
    ns: [
      A_NS,
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
    ],
  }),
};
