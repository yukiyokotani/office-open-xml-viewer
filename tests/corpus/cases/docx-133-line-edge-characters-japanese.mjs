import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Characters that may not begin or end a line (w:kinsoku, ECMA-376
// §17.3.1.16, on by default). The specification leaves the default sets to
// the application. Word keeps one table per East Asian language and takes the
// language from the document defaults (w:rPrDefault, w:lang@w:eastAsia), as
// measured for #2669:
//   docx-133  ja-JP, docx-134  zh-CN: the table holds between characters and
//             across spaces, with different members;
//   docx-135  ko-KR: text without a space is one word, which breaks where the
//             line is full; the table holds across spaces.
// The body is the same in all three and carries no run language. All rows are
// set in grid columns 1-2, 25.2 em wide.
//   A. Twenty-five full-width characters fill the line; the twenty-sixth is
//      the mark. When it may not begin a line, the character before it moves
//      down with it and the first line holds twenty-four.
//   B. An opening bracket is the twenty-fifth character: may it end a line?
//   C. Seven groups of H, a space and a mark with a word that does not fit.
//      When the mark may not begin a line although a space precedes it, the
//      seventh group moves down with it. The last two rows are controls: a
//      character of no table, and a paragraph with w:kinsoku off.
// The PDFs of these files are the check: the rule was measured with controls
// in other fonts.

const HAN = '用紙の寸法は幅と高さの順に書き単位はすべてミリとす'; // 25 characters
if ([...HAN].length !== 25) throw new Error('the lead of A must be 25 characters');
const A_MARKS = [
  ['。', 'ideographic full stop'], ['・', 'katakana middle dot'], ['ー', 'prolonged sound mark'],
  ['っ', 'small kana'], ['…', 'ellipsis'], ['℃', 'degree Celsius'],
];
const C_MARKS = [')', '.5', '%', '/'];

const JA = `<w:rFonts w:hint="eastAsia" w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/>`;
const LATIN = `<w:rFonts w:ascii="${FONT.latin}" w:hAnsi="${FONT.latin}"/>`;
const row = (face, text, pPr = '') => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr>${pPr}<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/></w:pPr>`
    + `<w:r><w:rPr>${face}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });
const LEAD = 'HHHH '.repeat(7);
const OFF = '<w:kinsoku w:val="0"/>';

/** The specimen with `language` as the document default East Asian language. */
export function lineEdgeCharacters({ id, slug, title, language, verify }) {
  return {
    id,
    slug,
    format: 'docx',
    title,
    covers: [
      `word/styles.xml|w:lang@w:eastAsia`,
      'word/document.xml|w:pPr>w:kinsoku',
      'word/document.xml|w:rFonts@w:hint=eastAsia',
    ],
    parts: () => docxPackage([
      ...header({ id, title, verify }),
      { ...caption(`A. Character 26: ${A_MARKS.map(([c]) => c).join(' ')}`, 0), at: DOCX.rowLine(2) },
      ...A_MARKS.map(([mark]) => row(JA, `${HAN}${mark}次の行の文`)),
      row(JA, `${HAN}。次の行の文`, OFF),
      caption('The last row of A sets the full stop with w:kinsoku off'),
      caption('B. Character 25 is an opening bracket'),
      row(JA, `${[...HAN].slice(0, 24).join('')}「次の行の文」`),
      caption('C. After a space: ) . % ( / and ) with w:kinsoku off'),
      ...C_MARKS.slice(0, 3).map((mark) => row(LATIN, `${LEAD}${mark}HHHH`)),
      row(LATIN, `${LEAD}( HHHH)`),
      row(LATIN, `${LEAD}${C_MARKS[3]}HHHH`),
      row(LATIN, `${LEAD})HHHH`, OFF),
    ], { docLang: { eastAsia: language } }),
  };
}

export default lineEdgeCharacters({
  id: 'docx-133',
  slug: 'line-edge-characters-japanese',
  title: 'Line edges, ja-JP',
  language: 'ja-JP',
  verify: [
    'Verify (ja-JP): in A 。 ・ ℃ take the character before',
    'them down; ー っ … and the last row start a line. In B',
    '「 starts line 2. In C rows 1-4 start line 2 with a',
    'word or (, rows 5 and 6 with the mark.',
  ],
});
