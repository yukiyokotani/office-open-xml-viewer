import { COLOR, XLSX } from '../lib/grid.mjs';
import { MAIN, sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const first = FIRST_ROW + 1;

// Item, date serial (1900 system), quantity.
const ROWS = [
  ['apple', 45322, 5], // 2024-01-31
  ['pear', 45350, 12], // 2024-02-28
  ['plum', 45366, 30], // 2024-03-15
  ['lemon', 45382, 8], // 2024-03-31
  ['melon', 45397, 21], // 2024-04-15
];
const last = first + ROWS.length - 1;
const FORMAT = `<font><b/><color rgb="FF${COLOR.paper}"/></font><fill><patternFill patternType="solid"><bgColor rgb="FF${COLOR.accent}"/></patternFill></fill>`;

// Excel writes a rule that names another sheet into the extension list, with
// its own differential format, unless a defined name does it.
const STANDARD = [
  ['B', 'COUNTIF(Wanted,$B#)>0'],
  ['C', 'TEXT($C#,"yyyy-mm")="2024-03"'],
  ['D', '$D#=MAX(Quantities)'],
];
const EXTENDED = [
  ['E', 'expression', "COUNTIF('Price list'!$B$2:$B$4,$E#)>0"],
  ['F', 'cellIs', "'Price list'!$C$3", ' operator="greaterThan"'],
];
const STANDARD_SHEET = [
  ['G', 'INDIRECT("D"&ROW())>20'],
];

export default {
  id: 'xlsx-044',
  slug: 'conditional-formatting-references',
  format: 'xlsx',
  title: 'Rules with other sheets and names',
  covers: [
    'xl/worksheets/sheet1.xml|x14:cfRule@type=expression',
    'xl/worksheets/sheet1.xml|x14:cfRule@type=cellIs',
    'xl/worksheets/sheet1.xml|x14:cfRule>x14:dxf',
    'xl/worksheets/sheet1.xml|x:cfRule@type=expression',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-044',
      title: 'Rules with other sheets and names',
      verify: 'Verify: filled are pear and melon; both dates in March; 30; pear and melon; 12, 30 and 21; plum and melon.',
      cols: [['A', MARGIN_COL], ...'BCDEFG'.split('').map((col) => [col, MODULE]), ['H', MARGIN_COL], ['I', 4 * MODULE]],
    });
    ['Item', 'Date', 'Quantity'].forEach((name, i) => s.set(`${'BCD'[i]}${FIRST_ROW}`, name, { font: 'captionBold' }));
    ['Item 2', 'Quantity 2', 'Item 3', null, 'Rule'].forEach((name, i) => { if (name) s.set(`${'EFGHI'[i]}${FIRST_ROW}`, name, { font: 'captionBold' }); });
    ROWS.forEach(([item, date, n], i) => {
      const r = first + i;
      s.set(`B${r}`, item).set(`C${r}`, date, { numFmt: 14 }).set(`D${r}`, n).set(`E${r}`, item).set(`F${r}`, n).set(`G${r}`, item);
    });
    const list = s.addSheet({ name: 'Price list', cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE]] });
    [['pear', 5], ['melon', 10], ['grape', 20]].forEach(([item, price], i) => list.set(`B${i + 2}`, item).set(`C${i + 2}`, price));
    s.definedName('Quantities', 'Stock[Quantity]');
    s.definedName('Wanted', "'Price list'!$B$2:$B$4");
    s.attach({
      parts: {
        'xl/tables/table1.xml': `${XML_DECL}<table ${MAIN} id="1" name="Stock" displayName="Stock" ref="B${FIRST_ROW}:D${last}" totalsRowShown="0">`
          + '<tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Date"/><tableColumn id="3" name="Quantity"/></tableColumns></table>',
      },
      sheetRels: [['rIdTable1', 'table', '../tables/table1.xml']],
      overrides: { 'xl/tables/table1.xml': 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml' },
    });
    const dxf = s.styles.dxf(FORMAT);
    const at = (formula) => esc(formula.replaceAll('#', String(first)));
    const range = (col) => `${col}${first}:${col}${last}`;
    let priority = 0;
    for (const [col, formula] of [...STANDARD, ...STANDARD_SHEET]) {
      s.conditional(`<conditionalFormatting sqref="${range(col)}"><cfRule type="expression" dxfId="${dxf}" priority="${++priority}"><formula>${at(formula)}</formula></cfRule></conditionalFormatting>`);
    }
    const extension = EXTENDED.map(([col, type, formula, attributes = ''], i) => (
      `<x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="${type}" priority="${++priority}"${attributes} id="{0000000${i + 1}-0000-4000-8000-000000000044}">`
      + `<xm:f>${at(formula)}</xm:f><x14:dxf>${FORMAT}</x14:dxf></x14:cfRule><xm:sqref>${range(col)}</xm:sqref></x14:conditionalFormatting>`)).join('');
    s.after(`<tableParts count="1"><tablePart r:id="rIdTable1"/></tableParts><extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>${extension}</x14:conditionalFormattings></ext></extLst>`);
    [...STANDARD, ...EXTENDED.map(([col, , formula, attributes]) => [col, (attributes ? '> ' : '') + formula]), ...STANDARD_SHEET]
      .forEach(([col, formula], i) => s.set(`I${first + i}`, `${col}: ${formula.replaceAll('#', String(first))}`));
    return s.build();
  },
};
