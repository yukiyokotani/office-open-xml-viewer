import { XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT } = XLSX;

// Stacked text (ECMA-376 §18.8.1, textRotation 255) starts a column at each
// line feed, right to left, under Wrap Text or a justified alignment, and
// keeps one column with an empty place for the line feed otherwise. The lower
// half holds the `_xHHHH_` escapes of ST_Xstring (§22.9.2.19): a carriage
// return, which Excel writes before a line feed and does not show, a letter,
// an escaped underscore that leaves the rest as text, and a number format.
const TEXT = 'KILO\nWATT\nh';
const STACKED = [
  ['Wrap Text', TEXT, { vertical: 'top', wrapText: 1 }],
  ['No wrap', TEXT, { vertical: 'top' }],
  ['Left, middle', TEXT, { horizontal: 'left', vertical: 'center', wrapText: 1 }],
  ['Right, bottom', TEXT, { horizontal: 'right', vertical: 'bottom', wrapText: 1 }],
  ['Justified', TEXT, { horizontal: 'justify', vertical: 'top' }],
  ['Tall', 'KILOWATT AMPEREHOUR', { vertical: 'top', wrapText: 1 }],
  ['Rich text', { rich: [['KILO\n', { b: 1 }], ['WATT\nh']] }, { vertical: 'top', wrapText: 1 }],
];
const ESCAPES = [
  ['Return and line feed', 'metre_x005F_x000D_', 'metre_x000D_\nsecond', { align: { vertical: 'top', wrapText: 1 } }],
  ['Letter', 'Angstr_x005F_x00F6_m', 'Angstr_x00F6_m'],
  ['Escaped underscore', '_x005F_x005F_x005F_x00F6_', '_x005F_x00F6_'],
  ['Capital X, no escape', '_X00F6_', '_X00F6_'],
  ['Number format', '0"_x005F_x0020_mm"', 25, { numFmt: '0"_x0020_mm"', align: { horizontal: 'left' } }],
];

export default {
  id: 'xlsx-032',
  slug: 'stacked-lines-escapes',
  format: 'xlsx',
  title: 'Stacked lines and escaped characters',
  covers: [
    'xl/styles.xml|x:alignment@textRotation',
    'xl/styles.xml|x:alignment@wrapText',
    'xl/styles.xml|x:numFmt@formatCode',
    'xl/sharedStrings.xml|x:si>x:t',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-032',
      title: 'Stacked lines and escapes',
      verify: 'Verify: each stacked line is a column, right to left, except without wrap; of the escapes, only the escaped underscore and the capital X stay visible.',
      cols: [['A', MARGIN_COL], ...STACKED.map((_, i) => [String.fromCharCode(66 + i), MODULE])],
    });
    const head = FIRST_ROW;
    STACKED.forEach(([label, value, align], i) => {
      const col = String.fromCharCode(66 + i);
      s.set(`${col}${head}`, label, { font: 'captionBold' });
      s.set(`${col}${head + 1}`, value, {
        align: { ...align, textRotation: 255 },
        border: { left: 'thin', right: 'thin', top: 'thin', bottom: 'thin' },
      });
    });
    s.height(head + 1, 14 * ROW_PT);
    const top = head + 3;
    s.set(`B${top}`, 'Escape', { font: 'captionBold' });
    s.set(`D${top}`, 'In the file', { font: 'captionBold' });
    s.set(`F${top}`, 'Shown', { font: 'captionBold' });
    ESCAPES.forEach(([label, stored, value, style], i) => {
      const r = top + 1 + i;
      s.set(`B${r}`, label, { align: { vertical: 'top' } });
      s.set(`D${r}`, stored, { align: { vertical: 'top' } });
      s.set(`F${r}`, value, style ?? { align: { vertical: 'top' } });
    });
    s.height(top + 1, 3 * ROW_PT);
    return s.build();
  },
};
