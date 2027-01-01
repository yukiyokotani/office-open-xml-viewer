import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { CHART_CT } from '../lib/chart.mjs';
import { A_SERIES, B_SERIES } from '../lib/iso216.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const SHEET = 'xlsx-020';
const N = 7;
// Columns: bars from the A series (area in cm2: A0 is 1 m2 and every size
// halves it), the line from the B series (height in mm).
const BARS = A_SERIES.slice(0, N).map(([name]) => [name, 10000 / 2 ** Number(name.slice(1))]);
const LINE = B_SERIES.slice(0, N).map(([name, , height]) => [name, height]);
const first = FIRST_ROW + 1;
const last = first + N - 1;
const ref = (col) => `'${SHEET}'!$${col}$${first}:$${col}$${last}`;

const ink = `<a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`;
const cyan = `<a:solidFill><a:srgbClr val="${COLOR.accent}"/></a:solidFill>`;
const SZ = XLSX.TYPE.caption * 100;
const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${SZ}">${ink}<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr><a:endParaRPr lang="${LANG.latin}"/></a:p></c:txPr>`;
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
const cat = (col, names) => `<c:cat><c:strRef><c:f>${ref(col)}</c:f><c:strCache>${pts(names)}</c:strCache></c:strRef></c:cat>`;
const val = (col, values) => `<c:val><c:numRef><c:f>${ref(col)}</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(values)}</c:numCache></c:numRef></c:val>`;
const serName = (cellRef, text) => `<c:tx><c:strRef><c:f>'${SHEET}'!${cellRef}</c:f><c:strCache>${pts([text])}</c:strCache></c:strRef></c:tx>`;
const title = (text, rot) => `<c:title><c:tx><c:rich><a:bodyPr${rot ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${SZ}" b="0">${ink}<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr>`
  + `<a:r><a:rPr lang="${LANG.latin}" sz="${SZ}" b="0">${ink}<a:latin typeface="${FONT.latin}"/></a:rPr><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
const RULE = `<c:spPr><a:ln w="6350">${ink}</a:ln></c:spPr>`;

// Axis ids: 1 category and 2 value (primary, bars), 3 category and 4 value
// (secondary, line). The secondary category axis is visible (delete 0) and
// sits at the top, where the secondary value axis crosses at its maximum;
// the secondary value axis sits at the right and has crossBetween midCat.
const catAx = (id, cross, pos, crosses, text) => `<c:catAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>`
  + `${title(text)}<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${RULE}${txPr}`
  + `<c:crossAx val="${cross}"/><c:crosses val="${crosses}"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
const valAx = (id, cross, pos, crosses, max, unit, between, text, grid) => `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/><c:max val="${max}"/><c:min val="0"/></c:scaling>`
  + `<c:delete val="0"/><c:axPos val="${pos}"/>${grid ? `<c:majorGridlines><c:spPr><a:ln w="3175">${ink}</a:ln></c:spPr></c:majorGridlines>` : ''}${title(text, true)}`
  + `<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${RULE}${txPr}`
  + `<c:crossAx val="${cross}"/><c:crosses val="${crosses}"/><c:crossBetween val="${between}"/><c:majorUnit val="${unit}"/></c:valAx>`;

const labels = `<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:dLblPos val="t"/><c:showLegendKey val="0"/><c:showVal val="1"/>`
  + '<c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>';
const CHART = XML_DECL + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
  + '<c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>'
  + '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
  + `<c:ser><c:idx val="0"/><c:order val="0"/>${serName(`$C$${FIRST_ROW}`, 'Area cm2')}`
  + `<c:spPr>${ink}</c:spPr><c:invertIfNegative val="0"/>${cat('B', BARS.map(([n]) => n))}${val('C', BARS.map(([, v]) => v))}</c:ser>`
  + '<c:gapWidth val="50"/><c:axId val="1"/><c:axId val="2"/></c:barChart>'
  + '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
  + `<c:ser><c:idx val="1"/><c:order val="1"/>${serName(`$F$${FIRST_ROW}`, 'Height mm')}`
  + `<c:spPr><a:ln w="19050" cap="rnd">${cyan}<a:round/></a:ln></c:spPr>`
  + `<c:marker><c:symbol val="diamond"/><c:size val="7"/><c:spPr>${cyan}<a:ln w="6350">${ink}</a:ln></c:spPr></c:marker>`
  + `${labels}<c:trendline><c:spPr><a:ln w="12700">${ink}<a:prstDash val="sysDash"/></a:ln></c:spPr><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>`
  + `${cat('E', LINE.map(([n]) => n))}${val('F', LINE.map(([, v]) => v))}<c:smooth val="0"/></c:ser>`
  + '<c:marker val="1"/><c:axId val="3"/><c:axId val="4"/></c:lineChart>'
  + catAx(1, 2, 'b', 'autoZero', 'A series (bars)')
  + valAx(2, 1, 'l', 'autoZero', 10000, 2500, 'between', 'Area cm2 (bars)', true)
  + catAx(3, 4, 't', 'max', 'B series (line)')
  + valAx(4, 3, 'r', 'max', 1600, 400, 'midCat', 'Height mm (line)', false)
  + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>'
  + `<c:legend><c:legendPos val="b"/><c:overlay val="0"/>${txPr}</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`
  + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>';

const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + `<xdr:twoCellAnchor editAs="oneCell">${cell('from', 7, FIRST_ROW - 1)}${cell('to', 12, FIRST_ROW + 27)}`
  + '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
  + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
  + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`
  + '<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';

export default {
  id: 'xlsx-020',
  slug: 'line-secondary-category-axis',
  format: 'xlsx',
  title: 'Line on a secondary category axis',
  covers: [
    'xl/charts/chart1.xml|c:plotArea>c:barChart',
    'xl/charts/chart1.xml|c:plotArea>c:lineChart',
    'xl/charts/chart1.xml|c:plotArea>c:catAx',
    'xl/charts/chart1.xml|c:plotArea>c:valAx',
    'xl/charts/chart1.xml|c:catAx>c:delete',
    'xl/charts/chart1.xml|c:axPos@val=t',
    'xl/charts/chart1.xml|c:axPos@val=r',
    'xl/charts/chart1.xml|c:crosses@val=max',
    'xl/charts/chart1.xml|c:crossBetween@val=midCat',
    'xl/charts/chart1.xml|c:crossBetween@val=between',
    'xl/charts/chart1.xml|c:ser>c:marker',
    'xl/charts/chart1.xml|c:ser>c:dLbls',
    'xl/charts/chart1.xml|c:ser>c:trendline',
    'xl/charts/chart1.xml|c:trendline>c:trendlineType',
    'xl/charts/chart1.xml|c:trendlineType@val=linear',
    'xl/charts/chart1.xml|c:catAx>c:title',
    'xl/charts/chart1.xml|c:valAx>c:title',
  ],
  parts() {
    const s = sheet({
      id: SHEET,
      title: 'Line on a secondary category axis',
      verify: 'Verify: bars on the bottom and left axes; a labelled line with a trendline on the top and right axes.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MARGIN_COL], ['E', MODULE], ['F', MODULE], ['G', MARGIN_COL], ['H', MODULE], ['I', MODULE], ['J', MODULE], ['K', MODULE], ['L', MODULE]],
    });
    s.set(`B${FIRST_ROW}`, 'A series', { font: 'captionBold' });
    s.set(`C${FIRST_ROW}`, 'Area cm2', { font: 'captionBold', align: { horizontal: 'right' } });
    s.set(`E${FIRST_ROW}`, 'B series', { font: 'captionBold' });
    s.set(`F${FIRST_ROW}`, 'Height mm', { font: 'captionBold', align: { horizontal: 'right' } });
    BARS.forEach(([name, area], i) => s.set(`B${first + i}`, name).set(`C${first + i}`, area));
    LINE.forEach(([name, height], i) => s.set(`E${first + i}`, name).set(`F${first + i}`, height));
    const notes = [
      'Bottom axis: A0 to A6 (bars, C).',
      'Left axis: area in cm2, 0 to 10000.',
      'Top axis: B0 to B6 (line, F), a second,',
      'visible category axis (delete 0).',
      'Right axis: height in mm, 0 to 1600,',
      'crossBetween midCat: points on ticks.',
      'Dashed: linear trendline of the line.',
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
