import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';

// How a justified line shares out the space it has to fill, in compatibility
// mode 15. Word widens the word spaces first, by up to half of their width,
// then the gaps between Japanese and Latin text up to twice their width, and
// gives the rest to every space, gap and boundary beside a Japanese character
// alike. Each line ends with a manual break (w:br), so that every renderer
// fills the same line; the word after it stays at its natural width.
//   A. w:jc both, mixed text: 4.5 pt to fill, which the spaces take alone;
//      9.6 pt, which the spaces and gaps take; 34.2 pt, which everything
//      shares.
//   B. w:jc both with one kind of opening: Japanese characters, word spaces,
//      ideographic spaces.
//   C. w:jc distribute, where the only line of a paragraph is filled as well
//      and the letters of a word take part in the last step: the third text
//      of A, and words.
const IND = `<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/>`;
const BR = '<w:r><w:br/></w:r>';
const line = (jc, text, rest) => ({
  kind: 'raw',
  height: rest ? 2 : 1,
  xml: `<w:p><w:pPr>${IND}<w:jc w:val="${jc}"/></w:pPr>${run(text)}${rest ? BR + run(rest) : ''}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

const WIDE = 'A4判は 210 mm、A5判は 148 mm の幅である';

export default {
  id: 'docx-158',
  slug: 'justified-line-filling',
  format: 'docx',
  title: 'Filling a justified line',
  covers: [
    'word/document.xml|w:pPr>w:jc',
    'word/document.xml|w:jc@w:val=both',
    'word/document.xml|w:jc@w:val=distribute',
    'word/document.xml|w:r>w:br',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-158',
      title: 'Filling a justified line',
      verify: [
        'Verify: full lines end at one edge. In A only word spaces',
        'widen in the first paragraph, gaps beside Latin text too',
        'in the second, and every character moves in the third.',
      ],
    }),
    { ...caption('A. Justified, mixed text', 0), at: DOCX.rowLine(2) },
    line('both', 'A4判は 210 mm、A5判は 148 mm、A6判は 105 mm', '余り 4.5 pt'),
    line('both', 'A4判は 210 mm、A5判は 148 mm、A8判は 52 mm', '余り 9.6 pt'),
    line('both', WIDE, '余り 34.2 pt'),
    caption('B. Justified, one kind of opening'),
    line('both', '余白は行の終わりまで文字の間に等しく分ける', '余り 37.8 pt'),
    line('both', 'A4 is 210 mm wide and 297 mm high, A5 is half', 'of it: 27.8 pt'),
    line('both', '字間　語間　行間　段間　余白　版面　紙面', '余り 46.8 pt'),
    caption('C. Distributed: mixed text, words'),
    line('distribute', WIDE),
    line('distribute', 'A4 is 210 mm wide and 297 mm high'),
  ]),
};
