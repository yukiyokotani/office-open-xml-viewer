import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// A closing mark that stands past the end of the line after a number or a
// Latin word (w:overflowPunct, on by default). Word keeps the word on the line
// when it fits without its mark.
//   A. Justified numbers, each with a 、, in fields of two and three columns.
//   B. Justified Latin words with 、 and 。.
//   C. The text of A with w:overflowPunct off: the number moves down with its
//      mark.
const run = (text) => `<w:r><w:rPr><w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}" w:hint="eastAsia"/>`
  + `<w:lang w:eastAsia="ja-JP"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const field = (text, cols, hang = true) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr>${hang ? '' : '<w:overflowPunct w:val="0"/>'}<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(cols)}"/><w:jc w:val="both"/></w:pPr>${run(text)}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

const NUMBERS = Array.from({ length: 40 }, (_, i) => `${(i * 37 + 12) % 1000}、`).join('');
const WORDS = ['oak', 'elm', 'pine', 'ash', 'birch', 'rowan', 'alder', 'hazel', 'willow', 'cedar', 'larch', 'maple']
  .map((word, i) => `${word}${i % 4 === 3 ? '。' : '、'}`).join('').repeat(3);

export default {
  id: 'docx-154',
  slug: 'hanging-mark-after-number',
  format: 'docx',
  title: 'Marks past the line end',
  covers: [
    'word/document.xml|w:pPr>w:overflowPunct',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-154',
      title: 'Marks past the line end',
      verify: [
        'Verify: in A and B a mark may stand just past the right edge',
        'of its field, never at the start of a line; in C every mark',
        'stays inside the edge.',
      ],
    }),
    { ...caption('A. Numbers', 0), at: DOCX.rowLine(2) },
    field(NUMBERS, 2),
    field(NUMBERS, 3),
    caption('B. Latin words'),
    field(WORDS, 2),
    field(WORDS, 3),
    caption('C. Numbers, no hanging marks'),
    field(NUMBERS, 2, false),
    field(NUMBERS, 3, false),
  ]),
};
