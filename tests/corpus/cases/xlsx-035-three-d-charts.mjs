import { CHART_CT } from '../lib/chart.mjs';
import { DRAWING_CT, fill, line } from '../lib/chartex.mjs';
import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, TYPE } = XLSX;
const ID = 'xlsx-035';
const headRight = { font: 'captionBold', align: { horizontal: 'right' } };
const HEAD = FIRST_ROW;
const DATA = FIRST_ROW + 1;
const CATS = ['Q1', 'Q2', 'Q3', 'Q4'];
const SERIES = [['North', [20, 35, 28, 44]], ['East', [30, 22, 40, 26]], ['South', [12, 18, 24, 30]]];
const FILLS = [COLOR.ink, COLOR.accent, COLOR.ink];

// ── Six charts per sheet, two in a row, each three modules wide and 12 rows high,
// so that a portrait page holds a sheet
const COLS = [['A', MARGIN_COL], ...['B', 'C', 'D', 'E', 'F', 'G'].map((c) => [c, MODULE])];
const ROWS_PER_CHART = 14;
const FIRST_CHART_ROW = DATA + CATS.length + 1;
const LAST = DATA + CATS.length - 1;

// Each chart changes one thing against the first of its kind.
const BOX = [
  { caption: 'Columns, perspective 30, rotation 15 and 20', group: 'bar' },
  { caption: 'Columns, rotation 60', group: 'bar', rotY: 60 },
  { caption: 'Columns, height 50 %, depth 200 %', group: 'bar', height: 50, depth: 200 },
  { caption: 'Columns, floor and walls 10 % thick', group: 'bar', thick: 10 },
  { caption: 'Stacked bars, right-angle axes', group: 'bar', dir: 'bar', grouping: 'stacked', rightAngle: true },
  { caption: 'Pie, rotation 30', group: 'pie', rotX: 30 },
];
const SERIES_AXIS = [
  { caption: 'Columns one behind the other', group: 'bar', grouping: 'standard' },
  { caption: 'Area', group: 'area' },
  { caption: 'Lines, rotation 20', group: 'line' },
  { caption: 'Lines, rotation 340', group: 'line', rotY: 340 },
  { caption: 'Lines, rotation 200', group: 'line', rotY: 200 },
  { caption: 'Surface', group: 'surface' },
];
const SHEETS = [
  { name: ID, title: '3-D charts: box and axes', charts: BOX,
    verify: 'Verify: ticks and labels stand outside the box at its axes; no label is cut.' },
  { name: 'Series axis', title: '3-D charts with a series axis', charts: SERIES_AXIS,
    verify: 'Verify: series names stand at the axis that runs into the depth; Excel leaves out East where it is short.' },
];

const text = (tag) => `<c:${tag}><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${TYPE.caption * 100}">${fill(COLOR.ink)}`
  + `<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr><a:endParaRPr lang="${LANG.latin}"/></a:p></c:${tag}>`;
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
const stroke = `<c:spPr>${line(COLOR.ink, 3175)}</c:spPr>`;

function chart(sheetName, spec) {
  const { group, dir = 'col', rotX = 15, rotY = 20, height, depth = 100, thick = 0, rightAngle = false } = spec;
  const pie = group === 'pie';
  const grouping = spec.grouping ?? (group === 'bar' ? 'clustered' : 'standard');
  const seriesAxis = !pie && grouping === 'standard';
  const ref = (col) => `'${sheetName}'!$${col}$${DATA}:$${col}$${LAST}`;
  // Slices alternate, with a paper line between them.
  const slices = CATS.map((_, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/>`
    + `<c:spPr>${fill(i % 2 ? COLOR.accent : COLOR.ink)}${line(COLOR.paper, 12700)}</c:spPr></c:dPt>`).join('');
  const series = (pie ? SERIES.slice(0, 1) : SERIES).map(([name, values], i) => {
    const col = 'CDE'[i];
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>'${sheetName}'!$${col}$${HEAD}</c:f>`
      + `<c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx>`
      + `${pie ? slices : group === 'surface' ? '' : `<c:spPr>${fill(FILLS[i])}${line(group === 'line' ? FILLS[i] : COLOR.paper, 3175)}</c:spPr>`}`
      + `${group === 'bar' ? '<c:invertIfNegative val="0"/>' : ''}`
      + `<c:cat><c:strRef><c:f>${ref('B')}</c:f><c:strCache>${pts(CATS)}</c:strCache></c:strRef></c:cat>`
      + `<c:val><c:numRef><c:f>${ref(col)}</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(values)}</c:numCache></c:numRef></c:val>`
      + `${group === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
  }).join('');
  const ids = `<c:axId val="10"/><c:axId val="100"/><c:axId val="${seriesAxis ? 1000 : 0}"/>`;
  const head = `<c:grouping val="${grouping}"/><c:varyColors val="0"/>`;
  const plot = {
    bar: `<c:bar3DChart><c:barDir val="${dir}"/>${head}${series}<c:gapWidth val="50"/><c:shape val="box"/>${ids}</c:bar3DChart>`,
    line: `<c:line3DChart>${head}${series}${ids}</c:line3DChart>`,
    area: `<c:area3DChart>${head}${series}${ids}</c:area3DChart>`,
    surface: `<c:surface3DChart><c:wireframe val="0"/>${series}${ids}</c:surface3DChart>`,
    pie: `<c:pie3DChart><c:varyColors val="1"/>${series}</c:pie3DChart>`,
  }[group];
  const axis = (id, pos) => `<c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/>`
    + `${id === 100 ? `<c:max val="${grouping === 'stacked' ? 120 : 50}"/><c:min val="0"/>` : ''}</c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>`
    + `${id === 100 ? `<c:majorGridlines>${stroke}</c:majorGridlines>` : ''}`
    + `${id === 1000 ? '' : '<c:numFmt formatCode="General" sourceLinked="0"/>'}`
    + `<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr>${line(COLOR.ink)}</c:spPr>${text('txPr')}`
    + `<c:crossAx val="${id === 100 ? 10 : 100}"/><c:crosses val="autoZero"/>`;
  const [catPos, valPos] = dir === 'bar' ? ['l', 'b'] : ['b', 'l'];
  const between = group === 'bar' || group === 'line' ? 'between' : 'midCat';
  const axes = pie ? '' : `<c:catAx>${axis(10, catPos)}<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`
    + `<c:valAx>${axis(100, valPos)}<c:crossBetween val="${between}"/><c:majorUnit val="${grouping === 'stacked' ? 40 : 10}"/></c:valAx>`
    + `${seriesAxis ? `<c:serAx>${axis(1000, 'b')}</c:serAx>` : ''}`;
  const surface = (tag) => `<c:${tag}><c:thickness val="${thick}"/><c:spPr>${thick ? fill(COLOR.paper) : '<a:noFill/>'}${line(COLOR.ink, 3175)}</c:spPr></c:${tag}>`;
  return XML_DECL + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
    + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + `<c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:view3D><c:rotX val="${rotX}"/>`
    + `${height ? `<c:hPercent val="${height}"/>` : ''}<c:rotY val="${rotY}"/><c:depthPercent val="${depth}"/>`
    + `<c:rAngAx val="${rightAngle ? 1 : 0}"/>${rightAngle ? '' : '<c:perspective val="30"/>'}</c:view3D>`
    + `${pie ? '' : ['floor', 'sideWall', 'backWall'].map(surface).join('')}<c:plotArea><c:layout/>${plot}${axes}`
    + '</c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
    + `<c:spPr>${fill(COLOR.paper)}${line(COLOR.ink, 3175)}</c:spPr>${text('txPr')}</c:chartSpace>`;
}

const at = (i) => ({ col: i % 2 ? 4 : 1, row: FIRST_CHART_ROW + Math.floor(i / 2) * ROWS_PER_CHART });
const corner = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const drawing = (charts) => XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + charts.map((_, i) => {
    const { col, row } = at(i); // row: the caption's, one-based, so the frame starts under it
    return `<xdr:twoCellAnchor editAs="oneCell">${corner('from', col, row)}${corner('to', col + 3, row + ROWS_PER_CHART - 2)}`
      + `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
      + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
      + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
      + '<xdr:clientData/></xdr:twoCellAnchor>';
  }).join('') + '</xdr:wsDr>';

export default {
  id: ID,
  slug: 'three-d-charts',
  format: 'xlsx',
  title: '3-D charts: box and axes',
  covers: [
    'xl/charts/chart1.xml|c:view3D>c:perspective',
    'xl/charts/chart3.xml|c:view3D>c:hPercent',
    'xl/charts/chart3.xml|c:view3D>c:depthPercent',
    'xl/charts/chart4.xml|c:floor>c:thickness',
    'xl/charts/chart5.xml|c:rAngAx@val',
    'xl/charts/chart6.xml|c:plotArea>c:pie3DChart',
    'xl/charts/chart7.xml|c:plotArea>c:serAx',
    'xl/charts/chart8.xml|c:plotArea>c:area3DChart',
    'xl/charts/chart9.xml|c:plotArea>c:line3DChart',
    'xl/charts/chart12.xml|c:plotArea>c:surface3DChart',
  ],
  parts() {
    const s = sheet({ id: ID, title: SHEETS[0].title, verify: SHEETS[0].verify, cols: COLS });
    const parts = {};
    const overrides = {};
    let count = 0;
    SHEETS.forEach(({ name, title, verify, charts }, k) => {
      const n = k + 1;
      const api = k === 0 ? s : s.addSheet({ name, cols: COLS });
      if (k > 0) {
        api.set('B2', `${ID}, sheet ${n}`, { font: 'captionBold' })
          .set('B3', title, { font: 'title' }).height(3, XLSX.TITLE_ROW_PT)
          .set('B4', verify, { font: 'caption' });
      }
      api.set(`B${HEAD}`, 'Quarter', { font: 'captionBold' });
      CATS.forEach((c, i) => api.set(`B${DATA + i}`, c));
      SERIES.forEach(([label, values], j) => {
        api.set(`${'CDE'[j]}${HEAD}`, label, headRight);
        values.forEach((v, i) => api.set(`${'CDE'[j]}${DATA + i}`, v));
      });
      const rels = charts.map((spec, i) => {
        count += 1;
        const { col, row } = at(i);
        api.set(`${'ABCDEFG'[col]}${row}`, spec.caption, { font: 'caption' });
        parts[`xl/charts/chart${count}.xml`] = chart(name, spec);
        overrides[`xl/charts/chart${count}.xml`] = CHART_CT;
        return [`rId${i + 1}`, 'chart', `../charts/chart${count}.xml`];
      });
      api.after('<drawing r:id="rId1"/>');
      const rel = [['rId1', 'drawing', `../drawings/drawing${n}.xml`]];
      if (k === 0) s.attach({ sheetRels: rel }); else api.rels(rel);
      parts[`xl/drawings/drawing${n}.xml`] = drawing(charts);
      parts[`xl/drawings/_rels/drawing${n}.xml.rels`] = relationships(rels);
      overrides[`xl/drawings/drawing${n}.xml`] = DRAWING_CT;
    });
    s.attach({ parts, overrides });
    return s.build();
  },
};
