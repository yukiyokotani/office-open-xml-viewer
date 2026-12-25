import { COLOR, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const COLS = ['C', 'D', 'E', 'F', 'G', 'H'];
// ST_IconSetType (ECMA-376 Part 1, §18.18.42), without NoIcons.
const SETS = [
  '3Arrows', '3ArrowsGray', '4Arrows', '4ArrowsGray', '5Arrows', '5ArrowsGray',
  '3TrafficLights1', '3TrafficLights2', '4TrafficLights', '4RedToBlack', '3Signs', '3Flags',
  '3Symbols', '3Symbols2', '4Rating', '5Rating', '5Quarters',
];
const LEVELS = 5;
const icons = (set, extra = '') => `<iconSet iconSet="${set}"${extra}>${Array.from({ length: Number(set[0]) }, (_, i) => (
  `<cfvo type="${i ? 'num' : 'percent'}" val="${i ? i + 1 : 0}"/>`)).join('')}</iconSet>`;

export default {
  id: 'xlsx-033',
  slug: 'conditional-icons-hidden-values',
  format: 'xlsx',
  title: 'Conditional formats: icon sets, hidden values, removed borders',
  covers: [
    'xl/worksheets/sheet1.xml|x:cfRule@type=iconSet',
    'xl/worksheets/sheet1.xml|x:iconSet@iconSet',
    'xl/worksheets/sheet1.xml|x:iconSet@showValue',
    'xl/worksheets/sheet1.xml|x:iconSet@reverse',
    'xl/worksheets/sheet1.xml|x:dataBar@showValue',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-033',
      title: 'Icon sets and hidden values',
      verify: 'Verify: the icon of each set in each row; no number in the first five columns "Without value"; no border at the numbers over 3.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ...COLS.map((c) => [c, MODULE])],
    });
    const right = { align: { horizontal: 'right' } };
    let priority = 0;
    const rule = (ref, type, content, attrs = '') => s.conditional(`<conditionalFormatting sqref="${ref}">`
      + `<cfRule type="${type}"${attrs} priority="${++priority}">${content}</cfRule></conditionalFormatting>`);
    /** The numbers 1 to 5 below a caption; returns their range. */
    const column = (c, row, caption, style) => {
      s.set(`${c}${row}`, caption, { font: 'caption', ...right });
      for (let i = 1; i <= LEVELS; i += 1) s.set(`${c}${row + i}`, i, style);
      return `${c}${row + 1}:${c}${row + LEVELS}`;
    };
    const block = (index) => FIRST_ROW + index * (LEVELS + 2);
    SETS.forEach((set, i) => {
      const row = block(Math.floor(i / COLS.length));
      rule(column(COLS[i % COLS.length], row, set, right), 'iconSet', icons(set));
    });
    s.set(`B${block(0)}`, 'Icon sets', { font: 'captionBold' });

    const row = block(3);
    s.set(`B${row}`, 'Without value', { font: 'captionBold' });
    ['left', 'center', 'right'].forEach((horizontal, i) => {
      rule(column(COLS[i], row, horizontal, { align: { horizontal } }), 'iconSet', icons('5Arrows', ' showValue="0"'));
    });
    rule(column(COLS[3], row, 'reverse', right), 'iconSet', icons('3TrafficLights1', ' showValue="0" reverse="1"'));
    rule(column(COLS[4], row, 'bar', right), 'dataBar', `<dataBar showValue="0"><cfvo type="num" val="0"/><cfvo type="num" val="${LEVELS}"/><color rgb="FF${COLOR.accent}"/></dataBar>`);

    const box = { left: 'thin', right: 'thin', top: 'thin', bottom: 'thin' };
    const none = Object.keys(box).map((edge) => `<${edge}/>`).join('');
    const dxfId = s.styles.dxf(`<border>${none}</border>`);
    const ref = column(COLS[5], row, 'borders', { ...right, border: box });
    rule(ref, 'cellIs', '<formula>3</formula>', ` operator="greaterThan" dxfId="${dxfId}"`);
    return s.build();
  },
};
