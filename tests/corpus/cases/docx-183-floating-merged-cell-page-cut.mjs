import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { pageCase } from './docx-163-merged-cell-page-cut.mjs';

// The tables of docx-163 as floating tables (w:tblpPr, ECMA-376 §17.4.57),
// anchored to the paragraph after them. Rows stay beside the merged cell as in
// a table in the text:
//   A. six lines left, four rows of one line: all rows stay.
//   B. three lines left: row 4 starts the next page.
//   C. as A, with w:cantSplit, which Word ignores here (compatibility mode 15).
//   D. five lines left, rows of two lines: row 3 is cut between its lines.
//   E. six lines left, rows of at least two lines (w:trHeight): both stay.
//   F. as A, with a third column merged down the first two rows only.
const { LINE } = DOCX;
const tblpPr = `<w:tblpPr w:leftFromText="${LINE}" w:rightFromText="${LINE}" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="1" w:tblpY="1"/>`;
const floating = (title, left, options) => pageCase(title, left, { ...options, tblpPr });

export default {
  id: 'docx-183',
  slug: 'floating-merged-cell-page-cut',
  format: 'docx',
  title: 'Floating tables, merged cells at the page end',
  covers: [
    'word/document.xml|w:tblPr>w:tblpPr',
    'word/document.xml|w:tcPr>w:vMerge',
    'word/document.xml|w:trPr>w:cantSplit',
    'word/document.xml|w:trHeight@w:hRule=atLeast',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-183',
      title: 'Merged cells, floating',
      verify: [
        'Verify: rows stay beside the merged cell while they',
        'fit the page, as in the same tables in the text;',
        'the merged lines count on over the page end.',
      ],
    }),
    ...floating('A. Six lines left, four rows of one line', 6, { rows: [1, 1, 1, 1], merged: 12 }),
    ...floating('B. Three lines left, four rows of one line', 3, { rows: [1, 1, 1, 1], merged: 12 }),
    ...floating('C. As A, rows that are not cut', 6, { rows: [1, 1, 1, 1], merged: 12, trPr: '<w:cantSplit/>' }),
    ...floating('D. Five lines left, four rows of two lines', 5, { rows: [2, 2, 2, 2], merged: 12 }),
    ...floating('E. Six lines left, two rows of at least two lines', 6, { rows: [1, 1], merged: 10, trPr: `<w:trHeight w:val="${2 * LINE}" w:hRule="atLeast"/>` }),
    ...floating('F. As A, a second cell merged down two rows', 6, { rows: [1, 1, 1, 1], merged: 12, second: { rows: 2, lines: 6 } }),
  ]),
};
