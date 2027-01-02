import { LANG, PPTX } from '../lib/grid.mjs';
import { field, header, pptxPackage, textBox } from '../lib/pptx.mjs';
import { attrs } from '../lib/xml.mjs';

// A run names a face that no computer has; what stands in for it can only be
// chosen from the data beside the name (ECMA-376 §21.1.2.3.7 a:latin):
// pitchFamily (low digit 1 = fixed pitch, high digit 3 = modern) and panose
// (fourth digit 9 = monospaced). Each block sets ten narrow and ten wide
// letters, digits and Greek letters, each closed by a bar: the bars stand in
// one column only where the substitute is monospaced.
const FACE = 'Corpus Absent';
const MONO = '020B0609020204030204';
const LINES = ['iiiiiiiiii|', 'MMMMMMMMMM|', '0123456789|', 'αβγδεζηθικ|'];

const BLOCKS = [
  ['1  pitchFamily 49', 'Fixed pitch, modern: bars in one column.', { pitchFamily: 49 }],
  ['2  panose only', 'Proportion 9, monospaced: bars in one column.', { panose: MONO }],
  ['3  pitchFamily 34, panose as in 2', 'Variable pitch, swiss: bars apart.', { panose: MONO, pitchFamily: 34 }],
  ['4  No data', 'Nothing says fixed pitch: bars apart.', {}],
];

const sample = (text, data) => ({ xml: `<a:p><a:pPr><a:lnSpc><a:spcPts val="${PPTX.TYPE.text.leading}"/></a:lnSpc></a:pPr>`
  + `<a:r><a:rPr lang="${LANG.latin}" sz="${PPTX.TYPE.text.sz}"><a:latin${attrs({ typeface: FACE, ...data })}/></a:rPr><a:t>${text}</a:t></a:r></a:p>` });

const block = ([title, expect, data], i) => {
  const column = 1 + 6 * (i % 2);
  const row = 2 + Math.floor(i / 2);
  return [
    textBox(3 + 2 * i, `Label ${i + 1}`, field(column, column + 2, row, row), [
      { style: 'caption', bold: true, text: title },
      { style: 'caption', text: expect },
    ]),
    textBox(4 + 2 * i, `Sample ${i + 1}`, field(column + 3, column + 5, row, row), LINES.map((text) => sample(text, data))),
  ];
};

export default {
  id: 'pptx-042',
  slug: 'fixed-pitch-data',
  format: 'pptx',
  title: 'An absent face of fixed pitch',
  covers: [
    'ppt/slides/slide1.xml|a:latin@pitchFamily',
    'ppt/slides/slide1.xml|a:latin@panose',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-042',
      title: 'An absent face of fixed pitch',
      verify: [
        `Verify: the samples name "${FACE}", which is not installed. In blocks 1 and 2 the bars at the line ends stand in one`,
        'column; in blocks 3 and 4 they do not.',
      ],
    }),
    ...BLOCKS.flatMap(block),
  ]),
};
