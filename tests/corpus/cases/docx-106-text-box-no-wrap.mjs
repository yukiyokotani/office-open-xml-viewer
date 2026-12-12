import { COLOR, DOCX, OUTLINED_INSET } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS, wpsShape } from '../lib/drawing.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Text boxes whose body is not wrapped: wps:bodyPr wrap="none" (ECMA-376
// §21.1.2.1.1, ST_TextWrappingType §20.1.10.85: words spill out of the
// bounding rectangle; [MS-OI29500] §2.1.1347: Word lets the text flow to the
// width of the anchor's parent container and draws the box around it). Every
// box has a 1 pt outline and one-gutter side insets; each paragraph is one
// line longer than the box.
//   A. wrap="none", noAutofit: left, centred and right paragraphs in one
//      column; horzOverflow and vertOverflow are absent (overflow).
//   B. wrap="none", spAutoFit: the same three paragraphs.
//   C. wrap="square", noAutofit: the same paragraphs wrap inside the box.
//   D. wrap="none", vert="vert", spAutoFit: one line turned 90° clockwise,
//      longer than the box is tall.
//   E. wrap="none", noAutofit, horzOverflow="clip": the same paragraphs.
//   F. wrap="none", spAutoFit: a paragraph longer than the page column.
const { LINE, colStart, span, emu } = DOCX;
let nextId = 1;
const line = (n) => n * LINE;
const ln = `<a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln>`;
const r = (text) => `<w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const p = (jc, text) => `<w:p>${jc ? `<w:pPr><w:jc w:val="${jc}"/></w:pPr>` : ''}${r(text)}</w:p>`;
const LINES = p('', 'Left: this line runs on past the right edge.')
  + p('center', 'Centred: this line runs past both edges.')
  + p('right', 'Right: this line runs on past the left edge.');
const LONG = p('', 'Column: this one paragraph is longer than the page column, so Word breaks it at the column width '
  + 'and the box takes the width of the column.');

function box({ x = colStart(2), cx, cy, text, bodyWrap, autofit, vert = 'horz', bodyAttrs = '' }) {
  return wpsShape({
    id: nextId++, x: emu(x), y: 0, cx: emu(cx), cy: emu(cy), outline: ln, text,
    insets: [OUTLINED_INSET, 0, OUTLINED_INSET, 0], bodyWrap, autofit, vert, bodyAttrs,
  });
}
const COL = span(1, 1);
const FIXED = '<a:noAutofit/>';
const FIT = '<a:spAutoFit/>';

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
      id: 'docx-106',
      title: 'Text box without wrapping',
      verify: [
        'Verify: A, B, D, E keep each paragraph on one line;',
        'A spills past its box, E is cut at its insets; C wraps;',
        'F breaks at the column; B, D, F boxes hold their text.',
      ],
    }),
    caption('A. wrap="none", noAutofit', { at: DOCX.rowLine(2), before: 0 }),
    ...block(box({ cx: COL, cy: line(3), text: LINES, bodyWrap: 'none', autofit: FIXED }), 3),
    caption('B. wrap="none", spAutoFit'),
    ...block(box({ cx: COL, cy: line(3), text: LINES, bodyWrap: 'none', autofit: FIT }), 3),
    caption('C. wrap="square", noAutofit'),
    ...block(box({ cx: COL, cy: line(9), text: LINES, bodyWrap: 'square', autofit: FIXED }), 9),
    caption('D. wrap="none", vert="vert", spAutoFit'),
    ...block(box({
      cx: line(3), cy: line(6), text: p('', 'Turned: runs past the bottom.'),
      bodyWrap: 'none', autofit: FIT, vert: 'vert',
    }), 13),
    caption('E. wrap="none", noAutofit, horzOverflow="clip"'),
    ...block(box({ cx: COL, cy: line(3), text: LINES, bodyWrap: 'none', autofit: FIXED, bodyAttrs: 'horzOverflow="clip"' }), 3),
    caption('F. wrap="none", spAutoFit, longer than the column'),
    ...block(box({ x: 0, cx: COL, cy: line(1), text: LONG, bodyWrap: 'none', autofit: FIT }), 3),
  ], { ns: [A_NS, WP_NS, WPS_NS, MC_NS] });
};

export default {
  id: 'docx-106',
  slug: 'text-box-no-wrap',
  format: 'docx',
  title: 'Text box without wrapping',
  covers: [
    'word/document.xml|wps:bodyPr@wrap=none',
    'word/document.xml|wps:bodyPr@wrap=square',
    'word/document.xml|wps:bodyPr@horzOverflow=clip',
    'word/document.xml|wps:bodyPr>a:spAutoFit',
    'word/document.xml|wps:bodyPr>a:noAutofit',
    'word/document.xml|wps:bodyPr@vert=vert',
    'word/document.xml|w:pPr>w:jc',
  ],
  parts,
};
