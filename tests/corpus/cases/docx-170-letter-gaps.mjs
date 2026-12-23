import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';

// The automatic gap between East Asian text and letters (ECMA-376 §17.3.1.2
// autoSpaceDE) beside letters that are not plain Latin. The hint moves some
// of them to the East Asian font (§17.3.2.26), and with it they lose the gap.
//   A. The gap on. Every row has four letters and three kana, so a line with
//      the gap is longer by six gaps. Without the hint all six rows have it;
//      with the hint only the row of é, which stays in the Latin font.
//   B. The same rows with the gap off.
const { colStart } = DOCX;
const HINT = '<w:rFonts w:hint="eastAsia"/>';
const LETTERS = [
  ['α', 'Greek alpha'],
  ['μ', 'Greek mu'],
  ['Я', 'Cyrillic ya'],
  ['é', 'Latin e acute'],
  ['ª', 'Feminine ordinal'],
  ['ℓ', 'Script small l'],
];
const TABS = [['left', colStart(2)], ['left', colStart(3)]];
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], tabs: TABS, before: 1, after: 1 });
const rows = (pPrMid) => LETTERS.map(([letter, name]) => {
  const text = Array(4).fill(letter).join('と');
  return {
    kind: 'p', tabs: TABS, pPrMid, height: 1,
    runs: [run(`${name}\t`), run(text), run('\t'), run(text, HINT)],
  };
});

export default {
  id: 'docx-170',
  slug: 'letter-gaps',
  format: 'docx',
  title: 'Gaps beside letters',
  covers: [
    'word/document.xml|w:rFonts@w:hint=eastAsia',
    'word/document.xml|w:pPr>w:autoSpaceDE',
    'word/document.xml|w:autoSpaceDE@w:val',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-170',
      title: 'Gaps beside letters',
      verify: [
        'Verify: in A the letters without the hint stand apart from the',
        'kana. With the hint only é does. In B none does, and both',
        'columns of a row are set solid.',
      ],
    }),
    caption('A. Gap on\tWithout the hint\tWith the hint'),
    ...rows(),
    caption('B. Gap off\tWithout the hint\tWith the hint'),
    ...rows('<w:autoSpaceDE w:val="0"/>'),
  ]),
};
