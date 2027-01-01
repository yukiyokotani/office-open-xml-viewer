import { COLOR, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const first = FIRST_ROW + 1;

// Label, date serial (1900 system), number.
const ROWS = [
  ['alpha', 45322, 50], // 2024-01-31
  ['beta', 45350, 120], // 2024-02-28
  ['Alpha', 45351, 299], // 2024-02-29
  ['   ', 45366, 300], // 2024-03-15
  ['gamma', 45382, 410], // 2024-03-31
  ['delta', 45397, 100], // 2024-04-15
];
const last = first + ROWS.length - 1;

export default {
  id: 'xlsx-021',
  slug: 'conditional-formatting-formulas',
  format: 'xlsx',
  title: 'Conditional formatting formulas',
  covers: [
    'xl/worksheets/sheet1.xml|x:cfRule@type=expression',
    'xl/worksheets/sheet1.xml|x:cfRule>x:formula',
    'xl/worksheets/sheet1.xml|x:cfRule@priority',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-021',
      title: 'Conditional formatting formulas',
      verify: 'Verify: alpha and Alpha bold; the blank label cyan; month-end dates cyan; 100 to 299 white on cyan.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MODULE], ['E', MARGIN_COL], ['F', 4 * MODULE]],
    });
    s.set(`B${FIRST_ROW}`, 'Label', { font: 'captionBold' });
    s.set(`C${FIRST_ROW}`, 'Date', { font: 'captionBold', align: { horizontal: 'right' } });
    s.set(`D${FIRST_ROW}`, 'Number', { font: 'captionBold', align: { horizontal: 'right' } });
    s.set(`F${FIRST_ROW}`, 'Rule', { font: 'captionBold' });
    ROWS.forEach(([label, date, n], i) => {
      s.set(`B${first + i}`, label).set(`C${first + i}`, date, { numFmt: 14 }).set(`D${first + i}`, n);
    });
    const range = `$B$${first}:$B$${last}`;
    const rules = [
      [`B${first}:B${last}`, `COUNTIF(${range},$B${first})>1`, 'bold'],
      [`B${first}:B${last}`, `LEN(TRIM($B${first}))=0`, 'fill'],
      [`C${first}:C${last}`, `$C${first}=EOMONTH($C${first},0)`, 'accent'],
      [`D${first}:D${last}`, `AND($D${first}>=100,$D${first}<300)`, 'filled'],
    ];
    const dxf = {
      bold: s.styles.dxf('<font><b/></font>'),
      fill: s.styles.dxf(`<fill><patternFill><bgColor rgb="FF${COLOR.accent}"/></patternFill></fill>`),
      accent: s.styles.dxf(`<font><color rgb="FF${COLOR.accent}"/></font>`),
      filled: s.styles.dxf(`<font><color rgb="FF${COLOR.paper}"/></font><fill><patternFill><bgColor rgb="FF${COLOR.accent}"/></patternFill></fill>`),
    };
    rules.forEach(([sqref, formula, style], i) => {
      s.set(`F${first + i}`, `${sqref[0]}: ${formula}`);
      s.conditional(`<conditionalFormatting sqref="${sqref}"><cfRule type="expression" dxfId="${dxf[style]}" priority="${i + 1}"><formula>${esc(formula)}</formula></cfRule></conditionalFormatting>`);
    });
    return s.build();
  },
};
