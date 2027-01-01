import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Where a line may end inside a run of symbols or letters. Word divides a character that takes the East Asian font of its
// run like an ideograph: a symbol or a Greek letter only with w:hint="eastAsia"
// and only in Japanese and Chinese text, an ideograph beyond U+FFFF always.
//   A. A run of circles after a word: with the hint, without it, with it in
//      Korean text.
//   B. The same with Greek letters.
//   C. Ideographs beyond U+FFFF without the hint.
const run = (text, { hint = false, lang = 'ja-JP' } = {}) => `<w:r><w:rPr><w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"${hint ? ' w:hint="eastAsia"' : ''}/>`
  + `<w:lang w:eastAsia="${lang}"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const field = (runs) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/></w:pPr>${runs}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

const HINT = { hint: true };
const KOREAN = { hint: true, lang: 'ko-KR' };
const word = run('Units ');
const CIRCLES = '○'.repeat(24);
const GREEK = 'αβγδεζηθικλμνξοπρστυφχψω'.repeat(2);

export default {
  id: 'docx-153',
  slug: 'east-asian-line-units',
  format: 'docx',
  title: 'Line ends in East Asian text',
  covers: [
    'word/document.xml|w:rFonts@w:hint=eastAsia',
    'word/document.xml|w:lang@w:eastAsia',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-153',
      title: 'Line ends in East Asian text',
      verify: [
        'Verify: in A and B the first run starts beside Units and',
        'continues below, the second and third start a new line; C',
        'fills its lines.',
      ],
    }),
    { ...caption('A. Circles: hint; no hint; hint in Korean text', 0), at: DOCX.rowLine(2) },
    field(word + run(CIRCLES, HINT)),
    field(word + run(CIRCLES)),
    field(word + run(CIRCLES, KOREAN)),
    caption('B. Greek letters: hint; no hint; hint in Korean text'),
    field(word + run(GREEK, HINT)),
    field(word + run(GREEK)),
    field(word + run(GREEK, KOREAN)),
    caption('C. Ideographs beyond U+FFFF, no hint'),
    field(word + run('\u{20bb7}'.repeat(24))),
  ]),
};
