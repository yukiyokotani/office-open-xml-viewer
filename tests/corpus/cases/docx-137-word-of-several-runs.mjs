import { COLOR, DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// A word cut into several runs (w:r, ECMA-376 §17.3.2). A boundary between two
// runs is no line-break opportunity, whether it changes only the colour
// (#2679) or the weight, and a word of several runs that is wider than its
// line breaks between letters at the line edge as one of a single run does
// (#2664). All rows are set in grid columns 1-2, 25.2 em wide; H advances
// 741/1000 em in the regular face.
//   A. Six groups, then a nine-letter word that does not fit: one run; a
//      colour change, an underline and a bold run after its fourth letter.
//   B. Two groups, then a word of 36 letters: one run; three runs, the
//      second in the accent colour; three runs, the second bold.
//   C. A run of 34 letters fills the line to 0.01 pt; five bold letters
//      follow it in the same word.
const LEAD = 'HHHH '.repeat(6);
const FACE = `<w:rFonts w:ascii="${FONT.latin}" w:hAnsi="${FONT.latin}"/>`;
const BOLD = '<w:b/>';
const ACCENT = `<w:color w:val="${COLOR.accent}"/>`;
const UNDERLINE = '<w:u w:val="single"/>';
const h = (count) => 'H'.repeat(count);
const r = (text, rPr = '') => `<w:r><w:rPr>${FACE}${rPr}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const row = (...runs) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/></w:pPr>${runs.join('')}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });
const split = (rPr, label) => row(r(`${LEAD}${h(4)}`), r(h(5), rPr), r(` ${label}`));
const long = (rPr, label) => row(r(`HHHH HHHH ${h(12)}`), r(h(12), rPr), r(`${h(12)} ${label}`));

export default {
  id: 'docx-137',
  slug: 'word-of-several-runs',
  format: 'docx',
  title: 'A word of several runs',
  covers: [
    'word/document.xml|w:rPr>w:color',
    'word/document.xml|w:rPr>w:b',
    'word/document.xml|w:rPr>w:u',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-137',
      title: 'A word of several runs',
      verify: [
        'Verify: in A every nine-letter word starts line 2',
        'whole. In B rows 1 and 2 break at the same letters.',
        'No letter passes the right edge of column 2.',
      ],
    }),
    { ...caption('A. One run; colour, underline, bold after four letters', 0), at: DOCX.rowLine(2) },
    row(r(`${LEAD}${h(9)} 1111`)),
    split(ACCENT, '2222'),
    split(UNDERLINE, '3333'),
    split(BOLD, '4444'),
    caption('B. 36 letters: one run; middle third in colour; in bold'),
    row(r(`HHHH HHHH ${h(36)} 1111`)),
    long(ACCENT, '2222'),
    long(BOLD, '3333'),
    caption('C. A run that fills the line, then bold letters'),
    row(r(h(34)), r(h(5), BOLD), r(' 1111')),
  ]),
};
