import { XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT } = XLSX;

// A line feed breaks a line only under wrapText (ECMA-376 §18.8.1): without
// it Excel shows the value on one line, the line feed taking no room. A
// number does not wrap at the cell edge; the line feed of its format code
// breaks it under wrapText.
const TEXT = 'top\nbottom';
const USD = '"USD"\n0';
const TOP = { vertical: 'top' };
const WRAP = { vertical: 'top', wrapText: 1 };

// Label, value, style, row height in baselines.
const ROWS = [
  ['text, no wrap: topbottom', TEXT, {}, 1],
  ['text, no wrap, row 36 pt: topbottom', TEXT, { align: TOP }, 3],
  ['rich text, no wrap: topbottom', { rich: [['top\n', { b: true }], ['bottom']] }, {}, 1],
  ['text, wrapText, row 36 pt: two lines', TEXT, { align: WRAP }, 3],
  ['number "USD"<LF>0, no wrap: USD12345', 12345, { numFmt: USD, align: { horizontal: 'left' } }, 1],
  ['number "USD"<LF>0, wrapText, row 36 pt: two lines', 12345, { numFmt: USD, align: { ...WRAP, horizontal: 'left' } }, 3],
  // A number does not grow its row; a row of one line shows the first.
  ['number "USD"<LF>0, wrapText, row 12 pt: USD', 12345, { numFmt: USD, align: { wrapText: 1, horizontal: 'left' } }, 1],
];
// A General number too wide for its column is shortened, not wrapped.
const NARROW = ['General number in column D, wrapText: one line, shortened', 1234.56789012, { align: WRAP }, 3];

export default {
  id: 'xlsx-025',
  slug: 'line-feed-wrap',
  format: 'xlsx',
  title: 'Line feeds and Wrap Text',
  covers: [
    'xl/styles.xml|x:alignment@wrapText',
    'xl/styles.xml|x:numFmt@formatCode',
    'xl/sharedStrings.xml|x:si>x:r',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-025',
      title: 'Line feeds and Wrap Text',
      verify: 'Verify: each sample shows what its label says, in the cell outlined by the gridlines.',
      cols: [['A', MARGIN_COL], ['B', 5 * MODULE], ['C', MODULE], ['D', MODULE / 2]],
      gridLines: true,
    });
    let r = FIRST_ROW;
    s.set(`B${r}`, 'Value, wrapText and row height: what shows', { font: 'captionBold' });
    for (const [label, value, style, lines] of ROWS) {
      r += 1;
      s.set(`B${r}`, label).set(`C${r}`, value, style);
      s.height(r, lines * ROW_PT);
    }
    r += 1;
    s.set(`B${r}`, NARROW[0]).set(`D${r}`, NARROW[1], NARROW[2]).height(r, NARROW[3] * ROW_PT);
    return s.build();
  },
};
