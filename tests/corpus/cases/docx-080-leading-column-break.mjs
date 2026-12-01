import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';

// A paragraph that starts with a column break, at the end of a two-column
// continuous section (issue #2416). The paragraph is
//   <w:p><w:r><w:br w:type="column"/></w:r><w:r><w:t>...</w:t></w:r></w:p>
// Its first line, which holds only the break, stays in column 1 below five
// lines of text; its text continues in column 2 for two lines. Column 1
// (six lines) is the deeper column, so the one-column text after the
// continuous section break starts below it, on the same page.
//   A. Single (auto) line spacing, where an empty line is as tall as the
//      font's line height (not 12 pt).
//   B. Control: the same with exact 12 pt line spacing (the corpus default).
const COLS2 = { num: 2, space: DOCX.gutterAfter(2) };
const cap = (text) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, after: 1 });

const variant = (label, lineAuto) => [
  cap(`${label}. ${lineAuto ? 'Single (auto)' : 'Exact 12 pt'} line spacing; two columns, then one column again.`),
  { kind: 'section', type: 'continuous', cols: COLS2 },
  {
    kind: 'p', lineAuto,
    lines: [
      `${label}, column 1, line 1 of 5.`, `${label}, column 1, line 2 of 5.`, `${label}, column 1, line 3 of 5.`,
      `${label}, column 1, line 4 of 5.`, `${label}, column 1, line 5 of 5.`,
    ],
  },
  {
    kind: 'p', lineAuto, columnBreakBefore: true,
    lines: [`${label}, column 2: this paragraph starts with a column`, 'break; line 6 of column 1 holds only the break.'],
  },
  { kind: 'section', type: 'continuous' },
  {
    kind: 'p', lineAuto,
    lines: [`${label}, one column: this paragraph starts below line 6 of column 1, the deeper column.`],
  },
];

export default {
  id: 'docx-080',
  slug: 'leading-column-break',
  format: 'docx',
  title: 'Leading column break',
  covers: [
    'word/document.xml|w:br@w:type=column',
    'word/document.xml|w:type@w:val=continuous',
    'word/document.xml|w:cols@w:num',
    'word/document.xml|w:spacing@w:lineRule=auto',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-080',
      title: 'Leading column break',
      verify: [
        'Verify: in A and B column 1 is six lines deep, line 6',
        'empty; the one-column paragraph after each starts below',
        'it, all on page 1.',
      ],
    }),
    ...variant('A', true),
    ...variant('B', false),
  ]),
};
