import { XLSX } from '../lib/grid.mjs';
import { BUILTIN_NUMFMT, sheet } from '../lib/xlsx.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;

// ECMA-376 §18.8.30: the General format shows a number in the form that fits
// the available cell width, dropping rounded decimals and then taking
// exponential format. Excel does the same for a General section with literal
// text, which stays around every form, and for a number under the text
// format `@`, which has no numeric section of its own. A value below one
// ends in its rounded integer. Where not even the shortest form fits with
// its literals (`25 mm`), "#" fills the cell.
// [quantity, value, number format: built-in id, format code, or null for General]
const ROWS = [
  ['Inches per metre', 39.37007874, null],
  ['Metres per mile', 1609.344, null],
  ['Speed of light, m/s', 299792458, null],
  ['Metres per point', 0.000352777778, null],
  ['Millimetres per inch', 25.4, 'General" mm"'],
  ['Kilometres per mile', 1.609344, '"km "General'],
  ['Absolute zero, °C', -273.15, '"T "General'],
  ['EMU per metre', 36000000, '@'],
  ['Twips per metre', 56692.91339, 49],
];

export default {
  id: 'xlsx-024',
  slug: 'general-column-width',
  format: 'xlsx',
  title: 'General numbers and column width',
  covers: [
    'xl/styles.xml|x:numFmt@formatCode',
    'xl/styles.xml|x:xf@numFmtId',
    'xl/worksheets/sheet1.xml|x:col@width',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-024',
      title: 'General numbers and column width',
      verify: 'Verify: F shows the number of D in a shorter General form that fits, literals kept; # where none fits (mm).',
      // Column E is a gutter between the two flush-right number columns.
      cols: [['A', MARGIN_COL], ['B', 2 * MODULE], ['C', 1.5 * MODULE], ['D', MODULE], ['E', MARGIN_COL], ['F', MODULE / 2]],
    });
    const head = FIRST_ROW;
    s.set(`B${head}`, 'Quantity', { font: 'captionBold' });
    s.set(`C${head}`, 'Format code', { font: 'captionBold' });
    s.set(`D${head}`, '12 wide', { font: 'captionBold', align: { horizontal: 'right' } });
    s.set(`F${head}`, '6 wide', { font: 'captionBold', align: { horizontal: 'right' } });
    ROWS.forEach(([label, value, numFmt], i) => {
      const r = head + 1 + i;
      const code = numFmt === null ? 'General'
        : typeof numFmt === 'number' ? `${BUILTIN_NUMFMT[numFmt]}  (built-in ${numFmt})` : numFmt;
      const style = numFmt === null ? {} : { numFmt };
      s.set(`B${r}`, label);
      s.set(`C${r}`, code);
      s.set(`D${r}`, value, style);
      s.set(`F${r}`, value, style);
    });
    return s.build();
  },
};
