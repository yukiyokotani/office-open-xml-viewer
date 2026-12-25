import { CHART_CT } from '../lib/chart.mjs';
import { themePart } from '../lib/draw-theme.mjs';
import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT, TYPE } = XLSX;
const ID = 'xlsx-037';
const COLS = [['A', MARGIN_COL], ...['B', 'C', 'D', 'E', 'F', 'G', 'H'].map((c) => [c, MODULE])];
const right = { align: { horizontal: 'right' } };
const fill = (rgb) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
const line = (w, rgb) => `<a:ln w="${w}">${rgb ? fill(rgb) : ''}</a:ln>`;
const HAIR = 3175;
const BOLD_RULE = 38100;

// The writer's version decides what an omitted CT_Boolean of a chart means: from
// 14 on, and in a file without a version, Office takes it as on (the default of
// its `val`); below 14 it is off. Below 14 the same charts would keep their axes,
// their black negative bar and labels of the value alone.
const APP = `${XML_DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">`
  + '<Application>Microsoft Excel</Application><AppVersion>16.0300</AppVersion></Properties>';

// ── Charts ──────────────────────────────────────────────────────────────────
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
const data = (vals) => `<c:cat><c:strLit>${pts(['a', 'b', 'c'])}</c:strLit></c:cat>`
  + `<c:val><c:numLit><c:formatCode>General</c:formatCode>${pts(vals)}</c:numLit></c:val>`;
const text = (tag) => `<c:${tag}><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${TYPE.caption * 100}"><a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr>`
  + `${tag === 'rich' ? `<a:r><a:rPr lang="${LANG.latin}"/><a:t>Title</a:t></a:r>` : `<a:endParaRPr lang="${LANG.latin}"/>`}</a:p></c:${tag}>`;
const OFF = '<c:delete val="0"/>';
const VARY_OFF = '<c:varyColors val="0"/>';
const INVERT_OFF = '<c:invertIfNegative val="0"/>';
const paint = (content) => `<c:spPr>${content}</c:spPr>`;
const bars = (ser, vary = VARY_OFF) => `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${vary}`
  + `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>s</c:v></c:tx>${ser}</c:ser><c:gapWidth val="50"/><c:axId val="1"/><c:axId val="2"/></c:barChart>`;
// Nine level lines, the first at 1. Neither the series nor the chart type states a marker.
const lines = (width) => `<c:lineChart><c:grouping val="standard"/>${VARY_OFF}`
  + Array.from({ length: 9 }, (_, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${paint(line(width))}${data([i + 1, i + 1, i + 1])}<c:smooth val="0"/></c:ser>`).join('')
  + '<c:axId val="1"/><c:axId val="2"/></c:lineChart>';
const BLACK = paint(fill(COLOR.ink));
const VALUES = [3, 5, 4];

const SWITCHES = [
  { caption: 'invertIfNegative: white bar, black line', plot: bars(BLACK + data([3, -5, 4])), min: -6, max: 6, unit: 3 },
  { caption: 'Labels, only showVal: key, series, category too', plot: bars(BLACK + INVERT_OFF + '<c:dLbls><c:showVal val="1"/></c:dLbls>' + data(VALUES)) },
  { caption: 'overlay: title and legend over the plot', head: `<c:title><c:tx>${text('rich')}</c:tx></c:title><c:autoTitleDeleted val="0"/>`,
    tail: '<c:legend><c:legendPos val="r"/></c:legend>', plot: bars(paint(fill(COLOR.accent)) + INVERT_OFF + data(VALUES)) },
  { caption: 'varyColors: one colour for each bar', plot: bars(INVERT_OFF + data(VALUES), '') },
];
const AXES = [
  { caption: 'delete omitted: gridlines only', plot: bars(BLACK + INVERT_OFF + data(VALUES)), catDelete: '', valDelete: '' },
  { caption: 'Value axis deleted: gridlines stay', plot: bars(BLACK + INVERT_OFF + data(VALUES)), valDelete: '<c:delete val="1"/>' },
  { caption: 'Nine markers, lines of 0.25 pt', plot: lines(HAIR), max: 10, unit: 5 },
  { caption: 'Nine markers, lines of 3 pt', plot: lines(BOLD_RULE), max: 10, unit: 5 },
];

function chartPart({ plot, head = '<c:autoTitleDeleted val="1"/>', tail = '', catDelete = OFF, valDelete = OFF, min = 0, max = 6, unit = 3 }) {
  const axis = (scale, deleted, pos, grid = '') => `<c:scaling><c:orientation val="minMax"/>${scale}</c:scaling>${deleted}<c:axPos val="${pos}"/>${grid}`
    + `<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>${paint(line(HAIR, COLOR.ink))}`;
  return XML_DECL + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
    + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + `<c:roundedCorners val="0"/><c:chart>${head}<c:plotArea><c:layout/>${plot}`
    + `<c:catAx><c:axId val="1"/>${axis('', catDelete, 'b')}<c:crossAx val="2"/><c:crosses val="autoZero"/>`
    + '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
    + `<c:valAx><c:axId val="2"/>${axis(`<c:max val="${max}"/><c:min val="${min}"/>`, valDelete, 'l', `<c:majorGridlines>${paint(line(HAIR, COLOR.ink))}</c:majorGridlines>`)}`
    + `<c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween val="between"/><c:majorUnit val="${unit}"/></c:valAx>`
    + `</c:plotArea>${tail}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`
    + `${paint(fill(COLOR.paper) + line(HAIR, COLOR.ink))}${text('txPr')}</c:chartSpace>`;
}

// Two charts per row, three modules wide and 11 rows high under a caption row.
const ROWS_PER_CHART = 13;
const at = (i) => ({ col: i % 2 ? 4 : 1, row: FIRST_ROW + Math.floor(i / 2) * ROWS_PER_CHART });
const corner = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const drawing = (charts) => XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + charts.map((_, i) => {
    const { col, row } = at(i); // the caption's row, one-based, so the frame starts under it
    return `<xdr:twoCellAnchor editAs="oneCell">${corner('from', col, row)}${corner('to', col + 3, row + ROWS_PER_CHART - 2)}`
      + `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
      + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
      + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
      + '<xdr:clientData/></xdr:twoCellAnchor>';
  }).join('') + '</xdr:wsDr>';

// ── Cells ───────────────────────────────────────────────────────────────────
function cells(s) {
  let priority = 0;
  const rule = (ref, type, content, attrs = '') => s.conditional(`<conditionalFormatting sqref="${ref}">`
    + `<cfRule type="${type}"${attrs} priority="${++priority}">${content}</cfRule></conditionalFormatting>`);
  const head = (row, name, captions) => {
    s.set(`B${row}`, name, { font: 'captionBold' });
    captions.forEach((caption, i) => s.set(`${'CDEFG'[i]}${row}`, caption, { font: 'caption', ...right }));
  };

  let row = FIRST_ROW;
  head(row, 'Icon sets', ['top', 'centre', 'bottom', '24 pt', 'no value']);
  s.height(row + 1, 3 * ROW_PT);
  const icon = (c, attrs = '') => rule(`${c}${row + 1}`, 'iconSet', `<iconSet iconSet="3Arrows"${attrs}><cfvo type="percent" val="0"/>`
    + '<cfvo type="num" val="2"/><cfvo type="num" val="3"/></iconSet>');
  [['C', 1, 'top'], ['D', 2, 'center'], ['E', 3]].forEach(([c, v, vertical]) => {
    s.set(`${c}${row + 1}`, v, { align: { horizontal: 'right', ...(vertical ? { vertical } : {}) } });
    icon(c);
  });
  s.set(`F${row + 1}`, 3, { font: 'title', ...right });
  icon('F');
  s.set(`G${row + 1}`, 3, right);
  icon('G', ' showValue="0"');

  row += 3;
  head(row, 'Data bars', ['none given', '0 to 100 %', '20 to 60 %']);
  ['', ' minLength="0" maxLength="100"', ' minLength="20" maxLength="60"'].forEach((lengths, i) => {
    const c = 'CDE'[i];
    [0, 50, 100].forEach((v, k) => s.set(`${c}${row + 1 + k}`, v, right));
    rule(`${c}${row + 1}:${c}${row + 3}`, 'dataBar', `<dataBar${lengths}><cfvo type="num" val="0"/><cfvo type="num" val="100"/><color rgb="FF${COLOR.accent}"/></dataBar>`);
  });

  // The numbers 1 to 9 in boxes; the rule holds for the 5 in the middle.
  row += 5;
  const edges = ['left', 'right', 'top', 'bottom'];
  const box = Object.fromEntries(edges.map((edge) => [edge, 'thin']));
  const clear = s.styles.dxf(`<border>${edges.map((edge) => `<${edge}/>`).join('')}</border>`);
  const give = s.styles.dxf(`<border>${edges.map((edge) => `<${edge} style="thin"><color rgb="FF${COLOR.accent}"/></${edge}>`).join('')}</border>`);
  const equal = (ref, value, dxfId) => rule(ref, 'cellIs', `<formula>${value}</formula>`, ` operator="equal" dxfId="${dxfId}"`);
  [['Borders', 'no edge at the 5', clear], [null, 'cyan edges at the 5', give]].forEach(([name, caption, dxfId]) => {
    if (name) s.set(`B${row}`, name, { font: 'captionBold' });
    s.set(`F${row + 1}`, caption, { font: 'caption' });
    for (let i = 0; i < 9; i += 1) s.set(`${'CDE'[i % 3]}${row + Math.floor(i / 3)}`, i + 1, { ...right, border: box });
    equal(`C${row}:E${row + 2}`, 5, dxfId);
    row += 4;
  });
  s.set(`G${row}`, '5 cleared, 6 cyan', { font: 'caption' });
  [4, 5, 6, 7].forEach((v, i) => s.set(`${'CDEF'[i]}${row}`, v, { ...right, border: box }));
  equal(`C${row}:F${row}`, 5, clear);
  equal(`C${row}:F${row}`, 6, give);

  row += 2;
  const formats = ['0.', '0.##', '#,##0.#', '0.##E+00'];
  head(row, 'Decimal point', formats);
  [1, 1.25, 1000].forEach((v, k) => formats.forEach((numFmt, i) => s.set(`${'CDEF'[i]}${row + 1 + k}`, v, { numFmt, ...right })));

  // No row but the title and the icons has a height, and the default of 12 pt
  // is marked as custom.
  row += 5;
  const rule12 = { border: { top: 'thin', bottom: 'thin' } };
  s.set(`B${row}`, 'Rows without a height', { font: 'captionBold' });
  [
    ['Ag', { font: 'title', ...rule12 }, 'fits text of 24 pt'],
    ['first line\nsecond line', { align: { wrapText: 1 }, ...rule12 }, 'fits two lines'],
    [null, { font: 'title', ...rule12 }, 'fits the font of an empty cell, 24 pt'],
  ].forEach(([value, style, caption], i) => {
    s.set(`B${row + 1 + i}`, value, style).set(`C${row + 1 + i}`, caption, { font: 'caption' });
  });
}

export default {
  id: ID,
  slug: 'omitted-chart-switches',
  format: 'xlsx',
  title: 'Conditional formats, row heights and charts with omitted switches',
  covers: [
    'docProps/app.xml|ep:Properties>ep:AppVersion',
    'xl/worksheets/sheet1.xml|x:iconSet@showValue',
    'xl/worksheets/sheet1.xml|x:dataBar@minLength',
    'xl/worksheets/sheet1.xml|x:dataBar@maxLength',
    'xl/styles.xml|x:dxf>x:border',
    'xl/worksheets/sheet1.xml|x:sheetFormatPr@customHeight',
    'xl/charts/chart2.xml|c:dLbls>c:showVal',
    'xl/charts/chart3.xml|c:chart>c:legend',
    'xl/charts/chart5.xml|c:valAx>c:majorGridlines',
    'xl/charts/chart6.xml|c:delete@val',
    'xl/charts/chart7.xml|c:lineChart>c:ser',
  ],
  parts() {
    const s = sheet({
      id: ID,
      title: 'Cells',
      verify: 'Verify: icons as large as the text; bars of the stated lengths; the point in "1."; rows as high as their text.',
      cols: COLS,
    }).theme(themePart());
    cells(s);
    const parts = { 'docProps/app.xml': APP };
    const overrides = { 'docProps/app.xml': 'application/vnd.openxmlformats-officedocument.extended-properties+xml' };
    let chart = 0;
    [
      ['Switches', 'Verify: each chart omits the switch that its caption names, and Excel takes it as on.', SWITCHES],
      ['Axes and markers', 'Verify: no labels at a deleted axis; markers in turn, larger on the bold lines.', AXES],
    ].forEach(([name, verify, charts], k) => {
      const n = k + 2;
      const api = s.addSheet({ name, cols: COLS }).set('B2', `${ID}, sheet ${n}`, { font: 'captionBold' })
        .set('B3', name, { font: 'title' }).height(3, XLSX.TITLE_ROW_PT).set('B4', verify, { font: 'caption' });
      const rels = charts.map((spec, i) => {
        chart += 1;
        const { col, row } = at(i);
        api.set(`${'ABCDE'[col]}${row}`, spec.caption, { font: 'caption' });
        parts[`xl/charts/chart${chart}.xml`] = chartPart(spec);
        overrides[`xl/charts/chart${chart}.xml`] = CHART_CT;
        return [`rId${i + 1}`, 'chart', `../charts/chart${chart}.xml`];
      });
      api.after('<drawing r:id="rId1"/>').rels([['rId1', 'drawing', `../drawings/drawing${k + 1}.xml`]]);
      parts[`xl/drawings/drawing${k + 1}.xml`] = drawing(charts);
      parts[`xl/drawings/_rels/drawing${k + 1}.xml.rels`] = relationships(rels);
      overrides[`xl/drawings/drawing${k + 1}.xml`] = 'application/vnd.openxmlformats-officedocument.drawing+xml';
    });
    s.attach({ parts, overrides });
    return {
      ...s.build(),
      '_rels/.rels': relationships([['rId1', 'officeDocument', 'xl/workbook.xml'], ['rId2', 'extended-properties', 'docProps/app.xml']]),
    };
  },
};
