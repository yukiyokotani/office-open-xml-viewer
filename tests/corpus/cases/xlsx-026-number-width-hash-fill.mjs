import { XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT } = XLSX;

// A number, date or time whose text is wider than its cell shows "#" across
// the cell, and a General number takes a shorter form first (ECMA-376
// §18.8.30). The width is the column's (§18.3.1.13 col@width), measured in
// the cell's own font; a text and a shrink-to-fit cell never show "#" for
// width, but a value that is no date (a negative serial) shows it anyway.
// [label, value, style]
const ROWS = [
  ['0: six digits', 123456, { numFmt: '0' }],
  ['0.00: seven characters', 1234.5, { numFmt: '0.00' }],
  ['"No. "0: the literal counts', 123, { numFmt: '"No. "0' }],
  ['yyyy-mm-dd: a date', 45000, { numFmt: 'yyyy-mm-dd' }],
  ['General: a shorter form, then #', 123456.78, {}],
  ['General, 8 pt: more digits fit', 123456.78, { font: 'caption' }],
  ['0, left aligned', 123456, { numFmt: '0', align: { horizontal: 'left' } }],
  ['0, centered', 123456, { numFmt: '0', align: { horizontal: 'center' } }],
  ['0, shrink to fit: never #', 123456, { numFmt: '0', align: { shrinkToFit: 1 } }],
  // A negative serial is no date: # across the cell at any width, also where
  // the cell shrinks to fit and takes no width test.
  ['yyyy-mm-dd -1, shrink to fit: #', -1, { numFmt: 'yyyy-mm-dd', align: { shrinkToFit: 1 } }],
  ['text: never #', '123456', { align: { horizontal: 'right' } }],
];
// A font larger than the normal font has wider digits: fewer fit.
const LARGE = ['0, 24 pt: six digits do not fit 12', 123456, { numFmt: '0', font: 'title' }];

export default {
  id: 'xlsx-026',
  slug: 'number-width-hash-fill',
  format: 'xlsx',
  title: 'Numbers wider than their cell',
  covers: [
    'xl/styles.xml|x:numFmt@formatCode',
    'xl/styles.xml|x:alignment@shrinkToFit',
    'xl/worksheets/sheet1.xml|x:col@width',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-026',
      title: 'Numbers wider than their cell',
      verify: 'Verify: a number shows whole, as a shorter General form, or as # marks in its cell; only the text is cut.',
      // Columns D and F are gutters between the number columns.
      cols: [['A', MARGIN_COL], ['B', 3 * MODULE], ['C', MODULE], ['D', MARGIN_COL], ['E', MODULE / 2],
        ['F', MARGIN_COL], ['G', MARGIN_COL]],
      gridLines: true,
    });
    const head = FIRST_ROW;
    s.set(`B${head}`, 'Format and value', { font: 'captionBold' });
    s.set(`C${head}`, '12 wide', { font: 'captionBold', align: { horizontal: 'right' } });
    s.set(`E${head}`, '6 wide', { font: 'captionBold', align: { horizontal: 'right' } });
    s.set(`G${head}`, '2', { font: 'captionBold', align: { horizontal: 'right' } });
    let r = head;
    for (const [label, value, style] of ROWS) {
      r += 1;
      s.set(`B${r}`, label);
      for (const col of ['C', 'E', 'G']) s.set(`${col}${r}`, value, style);
    }
    r += 1;
    s.set(`B${r}`, LARGE[0]).height(r, 3 * ROW_PT);
    for (const col of ['C', 'E', 'G']) s.set(`${col}${r}`, LARGE[1], LARGE[2]);
    return s.build();
  },
};
