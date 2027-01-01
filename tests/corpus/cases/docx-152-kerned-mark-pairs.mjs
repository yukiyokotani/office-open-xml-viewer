import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Adjoining full-width marks under font kerning (w:kern). Word sets the first
// of two marks at half its cell when kerning applies to the runs of both, and
// leaves them alone otherwise. The document asks for no punctuation
// compression, so kerning is the only cause.
//   A. The same sentence with kerning, without it, and with a threshold above
//      the font size.
//   B. A pair divided between two runs: both kerned, only the first, only the
//      second.
//   C. Pairs that close and pairs that do not, one line each.
//   D. Five kerned pairs in the language of each line.
//   E. The sentence in a two-column-wide field: it wraps naturally, and the
//      kerned paragraph holds more characters on a line.
const run = (text, { kern = 0, lang } = {}) => `<w:r><w:rPr><w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}" w:hint="eastAsia"/>`
  + `${kern ? `<w:kern w:val="${kern}"/>` : ''}${lang ? `<w:lang w:eastAsia="${lang}"/>` : ''}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const line = (runs) => ({ kind: 'raw', height: 1, xml: `<w:p>${runs}</w:p>` });
const field = (runs) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/></w:pPr>${runs}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

const ON = { kern: 2 };
const SENTENCE = '「規格」、「寸法」、「用紙」の三語を（順に）「並べる。」';

export default {
  id: 'docx-152',
  slug: 'kerned-mark-pairs',
  format: 'docx',
  title: 'Kerned punctuation pairs',
  covers: [
    'word/document.xml|w:rPr>w:kern',
    'word/document.xml|w:rPr>w:lang',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-152',
      title: 'Kerned punctuation pairs',
      verify: [
        'Verify: two marks close up only if both are kerned;',
        'no glyph touches its neighbour; the kerned paragraph in E',
        'fits more characters on its lines.',
      ],
    }),
    { ...caption('A. Kerned; not kerned; kerned from 24 pt', 0), at: DOCX.rowLine(2) },
    line(run(SENTENCE, ON)),
    line(run(SENTENCE)),
    line(run(SENTENCE, { kern: 48 })),
    caption('B. One pair in two runs: both kerned, the first, the second'),
    line(run('ここで文が終わる。', ON) + run('」と続く。', ON)),
    line(run('ここで文が終わる。', ON) + run('」と続く。')),
    line(run('ここで文が終わる。') + run('」と続く。', ON)),
    caption('C. Kerned pairs that close, then pairs that keep their cells'),
    line(run('甲。」乙、」丙」、丁」「戊）（己・「庚：「辛」・壬、・癸', ON)),
    line(run('甲「」乙「、丙・・丁・」戊！」己？」庚」…辛ー「壬「・癸', ON)),
    caption('D. Kerned: ja-JP, zh-CN, zh-TW, en-US, ko-KR'),
    ...['ja-JP', 'zh-CN', 'zh-TW', 'en-US', 'ko-KR'].map((lang) => line(run('一。」二、」三」、四」「五）（六', { kern: 2, lang }))),
    caption('E. Kerned, then not kerned, natural wrap'),
    field(run(SENTENCE.repeat(3), ON)),
    field(run(SENTENCE.repeat(3))),
  ]),
};
