import { COLOR, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const color = (tag, rgb) => `<x14:${tag} rgb="FF${rgb}"/>`;
const NEGATIVE = color('negativeFillColor', COLOR.ink);
const AXIS = color('axisColor', COLOR.ink);
const BORDERS = color('borderColor', COLOR.ink) + NEGATIVE + color('negativeBorderColor', COLOR.accent) + AXIS;

// One rule for each column of four values, with the bounds and lengths Excel writes.
const MIXED = [-10, -5, 5, 20];
const POSITIVE = [2, 5, 10, 20];
const GROUPS = [
  [
    ['Positive', POSITIVE, 'gradient="0"', NEGATIVE + AXIS],
    ['Negative', [-20, -10, -5, -2], 'gradient="0"', NEGATIVE + AXIS],
    ['Mixed', MIXED, 'gradient="0"', NEGATIVE + AXIS],
    ['All zero', [0, 0, 0, 0], 'gradient="0"', NEGATIVE + AXIS],
  ],
  [
    ['Axis middle', MIXED, 'gradient="0" axisPosition="middle"', NEGATIVE + AXIS],
    ['No axis', MIXED, 'gradient="0" axisPosition="none"', NEGATIVE],
    ['Right to left', MIXED, 'gradient="0" direction="rightToLeft"', NEGATIVE + AXIS],
    ['-5 to 10', MIXED, 'gradient="0"', NEGATIVE + AXIS, [-5, 10]],
  ],
  [
    ['Gradient', MIXED, '', NEGATIVE + AXIS],
    ['Same colour', MIXED, 'negativeBarColorSameAsPositive="1"', AXIS],
    ['Border', MIXED, 'gradient="0" border="1" negativeBarBorderColorSameAsPositive="0"', BORDERS],
    ['10 to 90 %', MIXED, 'gradient="0"', NEGATIVE + AXIS, undefined, [10, 90]],
  ],
];
const COLUMNS = ['C', 'E', 'G', 'I'];
const GROUP_ROWS = 6;

export default {
  id: 'xlsx-042',
  slug: 'data-bar-axis',
  format: 'xlsx',
  title: 'Data bars with an axis',
  covers: [
    'xl/worksheets/sheet1.xml|x14:cfRule>x14:dataBar',
    'xl/worksheets/sheet1.xml|x14:cfvo@type=autoMin',
    'xl/worksheets/sheet1.xml|x14:cfvo@type=autoMax',
    'xl/worksheets/sheet1.xml|x14:dataBar@axisPosition=middle',
    'xl/worksheets/sheet1.xml|x14:dataBar@axisPosition=none',
    'xl/worksheets/sheet1.xml|x14:dataBar@direction=rightToLeft',
    'xl/worksheets/sheet1.xml|x14:dataBar@border',
    'xl/worksheets/sheet1.xml|x14:dataBar@gradient',
    'xl/worksheets/sheet1.xml|x14:dataBar>x14:negativeFillColor',
    'xl/worksheets/sheet1.xml|x14:dataBar>x14:negativeBorderColor',
    'xl/worksheets/sheet1.xml|x14:dataBar>x14:axisColor',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-042',
      title: 'Data bars with an axis',
      verify: 'Verify: negative bars are black and leave a dashed axis at zero; each caption names what differs.',
      cols: [['A', MARGIN_COL], ['B', MODULE / 2], ['C', MODULE], ['D', MARGIN_COL], ['E', MODULE], ['F', MARGIN_COL], ['G', MODULE], ['H', MARGIN_COL], ['I', MODULE]],
    });
    let extension = '';
    GROUPS.forEach((group, g) => {
      const top = FIRST_ROW + g * GROUP_ROWS;
      group.forEach(([caption, values, attributes, colors, bounds, [min, max] = [0, 100]], i) => {
        const col = COLUMNS[i];
        const n = g * group.length + i + 1;
        const id = `{${String(n).padStart(8, '0')}-0000-4000-8000-000000000042}`;
        const range = `${col}${top + 1}:${col}${top + values.length}`;
        s.set(`${col}${top}`, caption, { font: 'captionBold' });
        values.forEach((v, k) => {
          s.set(`${col}${top + 1 + k}`, v);
          if (i === 0) s.set(`B${top + 1 + k}`, `Row ${k + 1}`, { font: 'caption' });
        });
        const lengths = `minLength="${min}" maxLength="${max}"`;
        const cfvo = (bound, plain) => (bound === undefined ? `<cfvo type="${plain}"/>` : `<cfvo type="num" val="${bound}"/>`);
        const cfvo14 = (bound, auto) => (bound === undefined ? `<x14:cfvo type="${auto}"/>` : `<x14:cfvo type="num"><xm:f>${bound}</xm:f></x14:cfvo>`);
        s.conditional(`<conditionalFormatting sqref="${range}"><cfRule type="dataBar" priority="${n}">`
          + `<dataBar ${lengths} showValue="0">${cfvo(bounds?.[0], 'min')}${cfvo(bounds?.[1], 'max')}<color rgb="FF${COLOR.accent}"/></dataBar>`
          + `<extLst><ext xmlns:x14="${X14}" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${id}</x14:id></ext></extLst></cfRule></conditionalFormatting>`);
        extension += `<x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="dataBar" id="${id}">`
          + `<x14:dataBar ${lengths} showValue="0"${attributes && ` ${attributes}`}>${cfvo14(bounds?.[0], 'autoMin')}${cfvo14(bounds?.[1], 'autoMax')}${colors}</x14:dataBar></x14:cfRule>`
          + `<xm:sqref>${range}</xm:sqref></x14:conditionalFormatting>`;
      });
    });
    s.set(`B${FIRST_ROW + GROUPS.length * GROUP_ROWS}`, 'Rows 1 to 4: -10, -5, 5, 20; Positive 2, 5, 10, 20; Negative -20, -10, -5, -2.', { font: 'caption' });
    s.after(`<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>${extension}</x14:conditionalFormattings></ext></extLst>`);
    return s.build();
  },
};
