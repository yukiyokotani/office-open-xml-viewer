import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { CHART_CT } from '../lib/chart.mjs';
import { A_SERIES } from '../lib/iso216.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const SHEET = 'xlsx-027';
const N = 7;
// Bars: area in cm2 (A0 is 1 m2 and every size halves it). Line: how many
// sheets of each size one A0 sheet yields (2 to the power of the number).
const ROWS = A_SERIES.slice(0, N).map(([name]) => {
  const n = Number(name.slice(1));
  return [name, 10000 / 2 ** n, 2 ** n];
});
const first = FIRST_ROW + 1;
const last = first + N - 1;
const ref = (col) => `'${SHEET}'!$${col}$${first}:$${col}$${last}`;

const ink = `<a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`;
const cyan = `<a:solidFill><a:srgbClr val="${COLOR.accent}"/></a:solidFill>`;
const SZ = XLSX.TYPE.caption * 100;
const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${SZ}">${ink}<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr><a:endParaRPr lang="${LANG.latin}"/></a:p></c:txPr>`;
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
const cat = `<c:cat><c:strRef><c:f>${ref('B')}</c:f><c:strCache>${pts(ROWS.map(([n]) => n))}</c:strCache></c:strRef></c:cat>`;
const val = (col, values) => `<c:val><c:numRef><c:f>${ref(col)}</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(values)}</c:numCache></c:numRef></c:val>`;
const serName = (cellRef, text) => `<c:tx><c:strRef><c:f>'${SHEET}'!${cellRef}</c:f><c:strCache>${pts([text])}</c:strCache></c:strRef></c:tx>`;
const title = (text, rot) => `<c:title><c:tx><c:rich><a:bodyPr${rot ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${SZ}" b="0">${ink}<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr>`
  + `<a:r><a:rPr lang="${LANG.latin}" sz="${SZ}" b="0">${ink}<a:latin typeface="${FONT.latin}"/></a:rPr><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
const RULE = `<c:spPr><a:ln w="6350">${ink}</a:ln></c:spPr>`;

// Three axes. Axis 10 is the one category axis; both groups name it.
// Axis 100 (bars) and axis 200 (line) are value axes that both keep
// axPos="l"; axis 200 crosses the category axis at its maximum
// (crosses="max"), which puts it at the right.
const CAT_AX = '<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>'
  + `${title('A series')}<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${RULE}${txPr}`
  + '<c:crossAx val="100"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>';
const valAx = (id, crosses, max, unit, text, grid) => `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/><c:max val="${max}"/><c:min val="0"/></c:scaling>`
  + `<c:delete val="0"/><c:axPos val="l"/>${grid ? `<c:majorGridlines><c:spPr><a:ln w="3175">${ink}</a:ln></c:spPr></c:majorGridlines>` : ''}${title(text, true)}`
  + `<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${RULE}${txPr}`
  + `<c:crossAx val="10"/><c:crosses val="${crosses}"/><c:crossBetween val="between"/><c:majorUnit val="${unit}"/></c:valAx>`;

const CHART = XML_DECL + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
  + '<c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>'
  + '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
  + `<c:ser><c:idx val="0"/><c:order val="0"/>${serName(`$C$${FIRST_ROW}`, 'Area cm2')}`
  + `<c:spPr>${ink}</c:spPr><c:invertIfNegative val="0"/>${cat}${val('C', ROWS.map(([, area]) => area))}</c:ser>`
  + '<c:gapWidth val="50"/><c:axId val="10"/><c:axId val="100"/></c:barChart>'
  + '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
  + `<c:ser><c:idx val="1"/><c:order val="1"/>${serName(`$D$${FIRST_ROW}`, 'Sheets per A0')}`
  + `<c:spPr><a:ln w="19050" cap="rnd">${cyan}<a:round/></a:ln></c:spPr>`
  + `<c:marker><c:symbol val="diamond"/><c:size val="7"/><c:spPr>${cyan}<a:ln w="6350">${ink}</a:ln></c:spPr></c:marker>`
  + `${cat}${val('D', ROWS.map(([, , count]) => count))}<c:smooth val="0"/></c:ser>`
  + '<c:marker val="1"/><c:axId val="10"/><c:axId val="200"/></c:lineChart>'
  + CAT_AX
  + valAx(100, 'autoZero', 10000, 2500, 'Area cm2 (bars)', true)
  + valAx(200, 'max', 64, 16, 'Sheets per A0 (line)', false)
  + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>'
  + `<c:legend><c:legendPos val="b"/><c:overlay val="0"/>${txPr}</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`
  + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>';

const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + `<xdr:twoCellAnchor editAs="oneCell">${cell('from', 5, FIRST_ROW - 1)}${cell('to', 10, FIRST_ROW + 27)}`
  + '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
  + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
  + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`
  + '<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';

export default {
  id: 'xlsx-027',
  slug: 'shared-category-secondary-value',
  format: 'xlsx',
  title: 'Shared category axis, secondary value axis',
  covers: [
    'xl/charts/chart1.xml|c:plotArea>c:barChart',
    'xl/charts/chart1.xml|c:plotArea>c:lineChart',
    'xl/charts/chart1.xml|c:barChart>c:axId',
    'xl/charts/chart1.xml|c:lineChart>c:axId',
    'xl/charts/chart1.xml|c:plotArea>c:catAx',
    'xl/charts/chart1.xml|c:plotArea>c:valAx',
    'xl/charts/chart1.xml|c:valAx>c:axPos',
    'xl/charts/chart1.xml|c:axPos@val=l',
    'xl/charts/chart1.xml|c:valAx>c:crosses',
    'xl/charts/chart1.xml|c:crosses@val=max',
    'xl/charts/chart1.xml|c:crosses@val=autoZero',
  ],
  parts() {
    const s = sheet({
      id: SHEET,
      title: 'Shared category axis, secondary value axis',
      verify: 'Verify: bars on the left axis, the line on the right axis; both on one bottom axis.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MODULE], ['E', MARGIN_COL], ['F', MODULE], ['G', MODULE], ['H', MODULE], ['I', MODULE], ['J', MODULE]],
    });
    s.set(`B${FIRST_ROW}`, 'A series', { font: 'captionBold' });
    s.set(`C${FIRST_ROW}`, 'Area cm2', { font: 'captionBold', align: { horizontal: 'right' } });
    s.set(`D${FIRST_ROW}`, 'Sheets per A0', { font: 'captionBold', align: { horizontal: 'right' } });
    ROWS.forEach(([name, area, count], i) => s.set(`B${first + i}`, name).set(`C${first + i}`, area).set(`D${first + i}`, count));
    const notes = [
      'One category axis (B) for both groups.',
      'Left axis: area in cm2, 0 to 10000 (bars).',
      'Right axis: sheets per A0, 0 to 64 (line).',
      'Both value axes are written axPos l;',
      'the line axis crosses at max (right).',
    ];
    notes.forEach((text, i) => s.set(`B${last + 3 + i}`, text, { font: 'caption' }));
    s.after('<drawing r:id="rId1"/>');
    s.attach({
      parts: {
        'xl/drawings/drawing1.xml': DRAWING,
        'xl/drawings/_rels/drawing1.xml.rels': relationships([['rId1', 'chart', '../charts/chart1.xml']]),
        'xl/charts/chart1.xml': CHART,
      },
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      overrides: { 'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml', 'xl/charts/chart1.xml': CHART_CT },
    });
    return s.build();
  },
};
