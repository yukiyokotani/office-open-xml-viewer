import { COLOR, DOCX, OUTLINED_INSET } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS, wpsShape } from '../lib/drawing.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Text boxes whose body is not wrapped: wps:bodyPr wrap="none" (ECMA-376
// §21.1.2.1.1, ST_TextWrappingType §20.1.10.84: words spill out of the
// bounding rectangle). Every box is one grid column wide in column 2 with a
// 1 pt outline and one-gutter side insets; each paragraph is one line longer
// than the box.
//   A. wrap="none", noAutofit: left, centred and right paragraphs.
//   B. wrap="none", spAutoFit: the same three paragraphs.
//   C. wrap="square", noAutofit: the same paragraphs wrap inside the box.
//   D. wrap="none", vert="vert": one line turned 90° clockwise, longer than
//      the box is tall.
const { LINE, colStart, span, emu } = DOCX;
let nextId = 1;
const line = (n) => n * LINE;
const ln = `<a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln>`;
const r = (text) => `<w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const p = (jc, text) => `<w:p>${jc ? `<w:pPr><w:jc w:val="${jc}"/></w:pPr>` : ''}${r(text)}</w:p>`;
const LINES = p('', 'Left: this line runs on past the right edge.')
  + p('center', 'Centred: this line runs past both edges.')
  + p('right', 'Right: this line runs on past the left edge.');

function box({ cx, cy, text, bodyWrap, autofit, vert = 'horz', insets }) {
  return wpsShape({
    id: nextId++, x: emu(colStart(2)), y: 0, cx: emu(cx), cy: emu(cy), outline: ln, text,
    insets, bodyWrap, autofit, vert,
  });
}
const SIDE = [OUTLINED_INSET, 0, OUTLINED_INSET, 0];
const COL = span(1, 1);

// Anchor paragraphs: one per block, holding its box, followed by empty lines
// that reserve the block's height.
const block = (shape, lines) => [
  { kind: 'p', lines: [''], runs: [shape], height: 1 },
  ...(lines > 1 ? [{ kind: 'p', lines: Array(lines - 1).fill(''), height: lines - 1 }] : []),
];
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, ...extra });

const parts = () => {
  nextId = 1;
  return docxPackage([
    ...header({
      id: 'docx-105',
      title: 'Text box without wrapping',
      verify: [
        'Verify: A, B and D keep each paragraph on one line;',
        'A, B lines start, centre and end on the inset box;',
        'C wraps the same lines inside its box.',
      ],
    }),
    caption('A. wrap="none", noAutofit', { at: DOCX.rowLine(2), before: 0 }),
    ...block(box({ cx: COL, cy: line(3), text: LINES, bodyWrap: 'none', autofit: '<a:noAutofit/>', insets: SIDE }), 3),
    caption('B. wrap="none", spAutoFit'),
    ...block(box({ cx: COL, cy: line(3), text: LINES, bodyWrap: 'none', autofit: '<a:spAutoFit/>', insets: SIDE }), 3),
    caption('C. wrap="square", noAutofit'),
    ...block(box({ cx: COL, cy: line(9), text: LINES, bodyWrap: 'square', autofit: '<a:noAutofit/>', insets: SIDE }), 9),
    caption('D. wrap="none", vert="vert", spAutoFit'),
    ...block(box({
      cx: line(3), cy: line(6), text: p('', 'Turned: this line runs on past the bottom.'),
      bodyWrap: 'none', autofit: '<a:spAutoFit/>', vert: 'vert', insets: SIDE,
    }), 16),
  ], { ns: [A_NS, WP_NS, WPS_NS, MC_NS] });
};

export default {
  id: 'docx-105',
  slug: 'text-box-no-wrap',
  format: 'docx',
  title: 'Text box without wrapping',
  covers: [
    'word/document.xml|wps:bodyPr@wrap=none',
    'word/document.xml|wps:bodyPr@wrap=square',
    'word/document.xml|wps:bodyPr>a:spAutoFit',
    'word/document.xml|wps:bodyPr>a:noAutofit',
    'word/document.xml|wps:bodyPr@vert=vert',
    'word/document.xml|w:pPr>w:jc',
  ],
  parts,
};
