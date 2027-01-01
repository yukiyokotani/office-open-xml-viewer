import { COLOR, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const first = FIRST_ROW + 1;

// Item, group, number. The number of row 5 is the text "20".
const ROWS = [
  ['pear', 'north', 10],
  ['peach', 'south', 40],
  ['plum', 'north', 30],
  ['PEAR', 'south', 5],
  ['p*r', 'east', '20'],
  ['apple', 'south', 25],
];
const last = first + ROWS.length - 1;
const col = (c) => `$${c}$${first}:$${c}$${last}`;

// Conditional formatting formulas with criteria functions (ECMA-376
// §18.17.7; the _xlfn. names of MAXIFS and IFS are those Excel writes).
// Criteria ignore case, read * and ? as wildcards and ~ as their escape; a
// comparison with a number ignores text; a text never equals a number outside
// them. The item "p*r" of row 5 is itself a criterion of R1 and finds "pear".
// Every rule formats one column of its own; `rows` lists the rows it hits.
const RULES = [
  { name: 'COUNTIFS', formula: `COUNTIFS(${col('B')},$B${first},${col('D')},"<=10")>0`, rows: [1, 4, 5] },
  { name: 'SUMIFS', formula: `SUMIFS(${col('D')},${col('C')},$C${first})>50`, rows: [2, 4, 6] },
  { name: 'MAXIFS', formula: `$D${first}=_xlfn.MAXIFS(${col('D')},${col('C')},$C${first})`, rows: [2, 3] },
  { name: 'IFS', formula: `_xlfn.IFS($C${first}="north",$D${first}=30,$C${first}="south",$D${first}<20)`, rows: [3, 4] },
  { name: 'Wildcard', formula: `OR(COUNTIF($B${first},"p?a*")=1,COUNTIF($B${first},"p~*r")=1)`, rows: [1, 2, 4, 5] },
  { name: 'Type', formula: `$D${first}=20`, rows: [] },
];
const COLS = ['E', 'F', 'G', 'H', 'I', 'J'];

export default {
  id: 'xlsx-031',
  slug: 'conditional-formatting-criteria',
  format: 'xlsx',
  title: 'Conditional formatting criteria functions',
  covers: [
    'xl/worksheets/sheet1.xml|x:cfRule@type=expression',
    'xl/worksheets/sheet1.xml|x:cfRule>x:formula',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-031',
      title: 'Conditional formatting criteria',
      verify: 'Verify: in the columns E to J exactly the cells that read "yes" are cyan.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MODULE], ...COLS.map((c) => [c, MODULE / 2])],
    });
    const right = { align: { horizontal: 'right' } };
    const center = { align: { horizontal: 'center' } };
    s.set(`B${FIRST_ROW}`, 'Item', { font: 'captionBold' });
    s.set(`C${FIRST_ROW}`, 'Group', { font: 'captionBold' });
    s.set(`D${FIRST_ROW}`, 'Number', { font: 'captionBold', ...right });
    ROWS.forEach(([item, group, n], i) => {
      s.set(`B${first + i}`, item).set(`C${first + i}`, group).set(`D${first + i}`, n, right);
    });
    const dxfId = s.styles.dxf(`<fill><patternFill><bgColor rgb="FF${COLOR.accent}"/></patternFill></fill>`);
    RULES.forEach(({ name, formula, rows }, i) => {
      const c = COLS[i];
      s.set(`${c}${FIRST_ROW}`, `R${i + 1}`, { font: 'captionBold', ...center });
      ROWS.forEach((_, k) => s.set(`${c}${first + k}`, rows.includes(k + 1) ? 'yes' : 'no', center));
      s.set(`B${last + 2 + i}`, `R${i + 1}, ${name}: ${formula}`, { font: 'caption' });
      s.conditional(`<conditionalFormatting sqref="${c}${first}:${c}${last}"><cfRule type="expression" dxfId="${dxfId}" priority="${i + 1}"><formula>${esc(formula)}</formula></cfRule></conditionalFormatting>`);
    });
    return s.build();
  },
};
