import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { CHART_CT } from '../lib/chart.mjs';
import {
  CHARTEX_CT, CHARTEX_REL, DRAWING_CT, axes, chartExDrawing, chartExPart, chartExStyleParts, dim, fill, line, seriesText, spPr, txPr, uniqueId,
} from '../lib/chartex.mjs';
import { A_SERIES } from '../lib/iso216.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

// Category labels from every source a chart can read them from. The data are
// the ISO 216 A series: the sheet of size A(n) has the area 2^-n square
// metres (A0 is 1 m2) and a width and height in metres. The areas are the
// numeric categories: 0.5, 0.25, 0.125, 0.0625 and 0.03125 carry a decimal
// point, which a viewer must draw as the page's decimal separator when the
// label is a number and keep when it is text. Every chart here is drawn in
// en-US, so the labels must read with a `.`.

const { MARGIN_COL, MODULE, FIRST_ROW, TYPE } = XLSX;
const ID = 'xlsx-018';
const HEAD = FIRST_ROW;
const DATA = FIRST_ROW + 1;
const CAP = TYPE.caption;
const head = { font: 'captionBold' };
const headRight = { font: 'captionBold', align: { horizontal: 'right' } };

// Data in B-E, a margin column F, the chart frame over G-K and 18 rows from
// row 6 (the layout of xlsx-017); a sheet with five data columns moves the
// frame one column right.
const colsFor = (n) => [['A', MARGIN_COL], ...'BCDEF'.slice(0, n).split('').map((c) => [c, MODULE]), [String.fromCharCode(66 + n), MARGIN_COL],
  ...[0, 1, 2, 3, 4].map((i) => [String.fromCharCode(67 + n + i), MODULE])];
const frameFor = (n) => ({ from: [n + 2, FIRST_ROW - 1], to: [n + 7, FIRST_ROW - 1 + 18] });

const ROWS = A_SERIES.slice(0, 6).map(([name, w, h], i) => ({ name, area: 2 ** -i, w: w / 1000, h: h / 1000 }));
const LAST = DATA + ROWS.length - 1;
const range = (name, col, first = DATA, last = LAST) => `'${name}'!$${col}$${first}:$${col}$${last}`;
const cellRef = (name, ref) => `'${name}'!$${ref.replace(/(\d+)/, '$$$1')}`;

// ── Classic chart parts ──────────────────────────────────────────────────────

const C_NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const solid = (rgb) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
const RULE = `<c:spPr><a:ln w="6350">${solid(COLOR.ink)}</a:ln></c:spPr>`;
const NO_LINE = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>';
const TEXT = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${CAP * 100}">${solid(COLOR.ink)}<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr>`
  + `<a:endParaRPr lang="${LANG.latin}"/></a:p></c:txPr>`;
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((v, i) => (v === '' ? '' : `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`)).join('')}`;

const numRef = (f, vals, formatCode = 'General') => `<c:numRef><c:f>${esc(f)}</c:f><c:numCache><c:formatCode>${esc(formatCode)}</c:formatCode>${pts(vals)}</c:numCache></c:numRef>`;
const numLit = (vals) => `<c:numLit><c:formatCode>General</c:formatCode>${pts(vals)}</c:numLit>`;
const strRef = (f, vals) => `<c:strRef><c:f>${esc(f)}</c:f>${vals ? `<c:strCache>${pts(vals)}</c:strCache>` : ''}</c:strRef>`;
const multiRef = (f) => `<c:multiLvlStrRef><c:f>${esc(f)}</c:f></c:multiLvlStrRef>`;

const labels = ({ cat = 0, val = 0, pos = '' }) => `<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${TEXT}${pos ? `<c:dLblPos val="${pos}"/>` : ''}`
  + `<c:showLegendKey val="0"/><c:showVal val="${val}"/><c:showCatName val="${cat}"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`;

const look = [
  { sp: solid(COLOR.ink), lineSp: solid(COLOR.ink) },
  { sp: solid(COLOR.accent), lineSp: solid(COLOR.accent) },
  { sp: '<a:noFill/>', lineSp: solid(COLOR.ink) },
];
const seriesName = (name, ref, text) => `<c:tx>${strRef(cellRef(name, ref), [text])}</c:tx>`;

/** i: series index; cat, val: XML of the data sources; kind: bar or line. */
function ser(i, kind, { tx, cat, val, dl = '', extra = '' }) {
  const head2 = `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}`;
  const data = `<c:cat>${cat}</c:cat><c:val>${val}</c:val>`;
  if (kind === 'line') {
    return `${head2}<c:spPr><a:ln w="19050">${look[i].lineSp.replace('solidFill', 'solidFill')}</a:ln></c:spPr>`
      + `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${solid(COLOR.accent)}<a:ln><a:noFill/></a:ln></c:spPr></c:marker>${dl}${extra}${data}<c:smooth val="0"/></c:ser>`;
  }
  return `${head2}<c:spPr>${look[i].sp}<a:ln w="6350">${look[i].lineSp}</a:ln></c:spPr><c:invertIfNegative val="0"/>${dl}${extra}${data}</c:ser>`;
}

const catAx = (id, cross, { pos = 'b', del = 0, crosses = 'autoZero', numFmt = '', lblPos = 'nextTo' } = {}) => `<c:catAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling>`
  + `<c:delete val="${del}"/><c:axPos val="${pos}"/>${numFmt}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="${lblPos}"/>${RULE}${TEXT}`
  + `<c:crossAx val="${cross}"/><c:crosses val="${crosses}"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
const dateAx = (id, cross, { majorUnit, unit = 'days' }) => `<c:dateAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling>`
  + `<c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${RULE}${TEXT}`
  + `<c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:auto val="0"/><c:lblOffset val="100"/><c:baseTimeUnit val="${unit}"/>`
  + `<c:majorUnit val="${majorUnit}"/><c:majorTimeUnit val="${unit}"/></c:dateAx>`;
const valAx = (id, cross, { pos = 'l', crosses = 'autoZero', max, min = 0, majorUnit, grid = false, numFmt = '' }) => `<c:valAx><c:axId val="${id}"/>`
  + `<c:scaling><c:orientation val="minMax"/><c:max val="${max}"/><c:min val="${min}"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>`
  + `${grid ? `<c:majorGridlines><c:spPr><a:ln w="3175">${solid(COLOR.ink)}</a:ln></c:spPr></c:majorGridlines>` : ''}${numFmt}`
  + `<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${NO_LINE}${TEXT}`
  + `<c:crossAx val="${cross}"/><c:crosses val="${crosses}"/><c:crossBetween val="between"/><c:majorUnit val="${majorUnit}"/></c:valAx>`;

const chartSpace = ({ plot, tail = '', legend = '', view3D = '', visibleOnly = 1 }) => `${XML_DECL}<c:chartSpace ${C_NS}><c:roundedCorners val="0"/>`
  + `<c:chart><c:autoTitleDeleted val="1"/>${view3D}<c:plotArea><c:layout/>${plot}${tail}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>`
  + `${legend}<c:plotVisOnly val="${visibleOnly}"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>`;
const legendBottom = `<c:legend><c:legendPos val="b"/><c:overlay val="0"/>${TEXT}</c:legend>`;

const colGroup = (series, ax, gap = 50) => `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:gapWidth val="${gap}"/>`
  + `<c:axId val="${ax[0]}"/><c:axId val="${ax[1]}"/></c:barChart>`;

function classicDrawing(frame) {
  const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  return XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    + `<xdr:twoCellAnchor editAs="oneCell">${cell('from', ...frame.from)}${cell('to', ...frame.to)}`
    + '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
    + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
    + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`
    + '<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';
}

// ── ChartEx helpers ──────────────────────────────────────────────────────────

const dataLabels = (pos, vis, extra = '') => `<cx:dataLabels pos="${pos}">${txPr(CAP)}`
  + `<cx:visibility seriesName="0" categoryName="${vis.c ? 1 : 0}" value="${vis.v ? 1 : 0}"/>${extra}</cx:dataLabels>`;
const exChart = (spec, plot, axesXml) => chartExPart({ data: [[0, spec.data]], titleText: spec.chartTitle, titlePt: TYPE.text, textPt: CAP, plot, axesXml, legend: spec.legend });

// ── Sheets ───────────────────────────────────────────────────────────────────

const areaCol = (s) => ROWS.forEach((r, i) => s.set(`B${DATA + i}`, r.area));
const fillAreaHeight = (s) => {
  s.set(`B${HEAD}`, 'Area m2', headRight).set(`C${HEAD}`, 'Height m', headRight).set(`D${HEAD}`, 'Width m', headRight);
  areaCol(s);
  ROWS.forEach((r, i) => s.set(`C${DATA + i}`, r.h).set(`D${DATA + i}`, r.w));
};
const areas = ROWS.map((r) => r.area);
const heights = ROWS.map((r) => r.h);
const widths = ROWS.map((r) => r.w);

const SHEETS = [
  {
    title: 'Numeric categories',
    verify: 'Verify: categories 1, 0.5, 0.25, 0.125, 0.0625, 0.03125 below (numRef) and above (numLit); trendline equation with a point.',
    fill: fillAreaHeight,
    classic(name) {
      const cat = numRef(range(name, 'B'), areas);
      const trend = `<c:trendline><c:spPr><a:ln w="12700">${solid(COLOR.accent)}</a:ln></c:spPr><c:trendlineType val="linear"/>`
        + `<c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl><c:layout><c:manualLayout><c:x val="0.05"/><c:y val="-0.3"/></c:manualLayout></c:layout>${TEXT}</c:trendlineLbl></c:trendline>`;
      const bars = ser(0, 'bar', { tx: seriesName(name, `C${HEAD}`, 'Height m'), cat, val: numRef(range(name, 'C'), heights), dl: labels({ cat: 1, pos: 'outEnd' }), extra: trend });
      const lines = ser(1, 'bar', { tx: seriesName(name, `D${HEAD}`, 'Width m'), cat: numLit(areas), val: numRef(range(name, 'D'), widths) });
      return chartSpace({
        plot: colGroup(bars, [1, 2])
          + colGroup(lines, [3, 4], 300)
          + catAx(1, 2) + valAx(2, 1, { max: 2, majorUnit: 0.5, grid: true })
          + catAx(3, 4, { pos: 't', lblPos: 'high' }) + valAx(4, 3, { pos: 'r', crosses: 'max', max: 4, majorUnit: 1 }),
        legend: legendBottom,
      });
    },
    covers(n) {
      return [`xl/charts/chart${n}.xml|c:cat>c:numRef`, `xl/charts/chart${n}.xml|c:cat>c:numLit`, `xl/charts/chart${n}.xml|c:ser>c:trendline`,
        `xl/charts/chart${n}.xml|c:dLbls>c:showCatName`, `xl/charts/chart${n}.xml|c:plotArea>c:barChart`, `xl/charts/chart${n}.xml|c:trendline>c:dispEq`];
    },
  },
  {
    name: 'Data table',
    title: 'Data table',
    verify: 'Verify: the categories have no cached text (strRef to numeric cells); the data table header row reads 1, 0.5, 0.25, 0.125, 0.0625, 0.03125.',
    fill: fillAreaHeight,
    classic(name) {
      const bars = ser(0, 'bar', { tx: seriesName(name, `C${HEAD}`, 'Height m'), cat: strRef(range(name, 'B')), val: numRef(range(name, 'C'), heights) });
      const table = `<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="0"/>${RULE}${TEXT}</c:dTable>`;
      return chartSpace({ plot: colGroup(bars, [1, 2]) + catAx(1, 2) + valAx(2, 1, { max: 1.5, majorUnit: 0.5, grid: true }), tail: table });
    },
    covers: (n) => [`xl/charts/chart${n}.xml|c:plotArea>c:dTable`, `xl/charts/chart${n}.xml|c:cat>c:strRef`, `xl/charts/chart${n}.xml|c:strRef>c:f`],
  },
  {
    name: '3-D column',
    title: '3-D column',
    verify: 'Verify: a three-dimensional column chart; the category axis reads 1, 0.5, 0.25, 0.125, 0.0625, 0.03125 and each column carries its category name.',
    fill: fillAreaHeight,
    classic(name) {
      const bars = ser(0, 'bar', { tx: seriesName(name, `C${HEAD}`, 'Height m'), cat: numRef(range(name, 'B'), areas), val: numRef(range(name, 'C'), heights), dl: labels({ cat: 1 }) });
      const plot = `<c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${bars}<c:gapWidth val="50"/><c:shape val="box"/>`
        + '<c:axId val="1"/><c:axId val="2"/><c:axId val="0"/></c:bar3DChart>'
        + catAx(1, 2) + valAx(2, 1, { max: 1.5, majorUnit: 0.5, grid: true });
      return chartSpace({ plot, view3D: '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>' });
    },
    covers: (n) => [`xl/charts/chart${n}.xml|c:plotArea>c:bar3DChart`, `xl/charts/chart${n}.xml|c:chart>c:view3D`],
  },
  {
    name: 'Own and shared lists',
    title: 'Shared and own lists',
    verify: 'Verify: rows 9 and 12 are hidden and left out of the chart; series 1 and 2 label with 1, 0.5, ... (shared range), series 3 with its text 0.841, 0.594, ...',
    cols: 5,
    fill(s) {
      s.set(`B${HEAD}`, 'Area m2', headRight).set(`C${HEAD}`, 'Width text', headRight).set(`D${HEAD}`, 'Height m', headRight)
        .set(`E${HEAD}`, 'Width m', headRight).set(`F${HEAD}`, 'Diagonal m', headRight);
      ROWS.forEach((r, i) => {
        s.set(`B${DATA + i}`, r.area).set(`C${DATA + i}`, String(r.w), { align: { horizontal: 'right' } }).set(`D${DATA + i}`, r.h).set(`E${DATA + i}`, r.w)
          .set(`F${DATA + i}`, Math.round(Math.hypot(r.w, r.h) * 1000) / 1000);
      });
      s.hideRow(DATA + 2).hideRow(DATA + 5);
    },
    classic(name) {
      const diagonals = ROWS.map((r) => Math.round(Math.hypot(r.w, r.h) * 1000) / 1000);
      const shared = range(name, 'B');
      const s0 = ser(0, 'bar', { tx: seriesName(name, `D${HEAD}`, 'Height m'), cat: numRef(shared, areas), val: numRef(range(name, 'D'), heights), dl: labels({ cat: 1, pos: 'outEnd' }) });
      const s1 = ser(1, 'bar', { tx: seriesName(name, `E${HEAD}`, 'Width m'), cat: numRef(shared, areas), val: numRef(range(name, 'E'), widths), dl: labels({ cat: 1, pos: 'outEnd' }) });
      const s2 = ser(2, 'bar', {
        tx: seriesName(name, `F${HEAD}`, 'Diagonal m'), cat: strRef(range(name, 'C'), widths.map(String)), val: numRef(range(name, 'F'), diagonals), dl: labels({ cat: 1, pos: 'outEnd' }),
      });
      return chartSpace({ plot: colGroup(s0 + s1 + s2, [1, 2]) + catAx(1, 2) + valAx(2, 1, { max: 2, majorUnit: 0.5, grid: true }), legend: legendBottom });
    },
    covers: (n) => [`xl/charts/chart${n}.xml|c:cat>c:strRef`, `xl/charts/chart${n}.xml|c:chart>c:plotVisOnly`, `xl/charts/chart${n}.xml|c:strCache>c:pt`,
      'xl/worksheets/sheet4.xml|x:row@hidden'],
  },
  {
    name: 'Empty cells and levels',
    title: 'Empty cells and levels',
    verify: 'Verify: rows 8 and 11 hold a formula returning empty text, so those columns have no label; the other four read 1, 0.25, 0.125, 0.03125 (numeric) and as text on series 2.',
    fill(s) {
      s.set(`B${HEAD}`, 'Area m2', headRight).set(`C${HEAD}`, 'Height m', headRight).set(`D${HEAD}`, 'Width m', headRight);
      ROWS.forEach((r, i) => {
        s.set(`B${DATA + i}`, i === 1 || i === 4 ? { f: '""', v: '' } : r.area, { align: { horizontal: 'right' } })
          .set(`C${DATA + i}`, r.h).set(`D${DATA + i}`, r.w);
      });
    },
    classic(name) {
      const f = range(name, 'B');
      const cached = areas.map((a, i) => (i === 1 || i === 4 ? '' : a));
      const s0 = ser(0, 'bar', { tx: seriesName(name, `C${HEAD}`, 'Height m'), cat: numRef(f, cached), val: numRef(range(name, 'C'), heights), dl: labels({ cat: 1, pos: 'outEnd' }) });
      const s1 = ser(1, 'bar', { tx: seriesName(name, `D${HEAD}`, 'Width m'), cat: multiRef(f), val: numRef(range(name, 'D'), widths), dl: labels({ cat: 1, pos: 'outEnd' }) });
      return chartSpace({ plot: colGroup(s0 + s1, [1, 2]) + catAx(1, 2) + valAx(2, 1, { max: 2, majorUnit: 0.5, grid: true }), legend: legendBottom });
    },
    covers: (n) => [`xl/charts/chart${n}.xml|c:cat>c:multiLvlStrRef`, `xl/charts/chart${n}.xml|c:cat>c:numRef`, `xl/charts/chart${n}.xml|c:numCache>c:ptCount`],
  },
  {
    name: 'Date axis',
    title: 'Date axis',
    verify: 'Verify: a date axis from 36526 to 36528 with a tick every half day, labelled 36526, 36526.5, 36527, 36527.5, 36528; the line rises 0 to 48 hours.',
    fill(s) {
      s.set(`B${HEAD}`, 'Serial day', headRight).set(`C${HEAD}`, 'Hours', headRight);
      [0, 12, 24, 36, 48].forEach((h, i) => s.set(`B${DATA + i}`, 36526 + h / 24).set(`C${DATA + i}`, h));
    },
    classic(name) {
      const serials = [0, 12, 24, 36, 48].map((h) => 36526 + h / 24);
      const l = ser(0, 'line', {
        tx: seriesName(name, `C${HEAD}`, 'Hours'), cat: numRef(range(name, 'B', DATA, DATA + 4), serials), val: numRef(range(name, 'C', DATA, DATA + 4), [0, 12, 24, 36, 48]),
        dl: labels({ val: 1, pos: 't' }),
      });
      return chartSpace({
        plot: `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${l}<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>`
          + dateAx(1, 2, { majorUnit: 0.5 }) + valAx(2, 1, { max: 60, majorUnit: 20, grid: true }),
      });
    },
    covers: (n) => [`xl/charts/chart${n}.xml|c:plotArea>c:dateAx`, `xl/charts/chart${n}.xml|c:dateAx>c:majorUnit`, `xl/charts/chart${n}.xml|c:dateAx>c:baseTimeUnit`],
  },
  {
    name: 'Short dates',
    title: 'Short dates',
    verify: 'Verify: column B shows each 29 February as a short date (2/29/2000 ...); the chart categories repeat them; each column is the ISO weekday number.',
    fill(s) {
      s.set(`B${HEAD}`, 'Leap day', headRight).set(`C${HEAD}`, 'ISO weekday', headRight);
      LEAP.forEach(([serial, weekday], i) => s.set(`B${DATA + i}`, serial, { numFmt: 14 }).set(`C${DATA + i}`, weekday));
    },
    classic(name) {
      const bars = ser(0, 'bar', {
        tx: seriesName(name, `C${HEAD}`, 'ISO weekday'), cat: numRef(range(name, 'B'), LEAP.map(([d]) => d), 'm/d/yyyy'),
        val: numRef(range(name, 'C'), LEAP.map(([, w]) => w)), dl: labels({ cat: 1, pos: 'outEnd' }),
      });
      return chartSpace({
        plot: colGroup(bars, [1, 2]) + catAx(1, 2, { numFmt: '<c:numFmt formatCode="m/d/yyyy" sourceLinked="1"/>' }) + valAx(2, 1, { max: 8, majorUnit: 2, grid: true }),
      });
    },
    covers: (n) => [`xl/charts/chart${n}.xml|c:catAx>c:numFmt`, 'xl/styles.xml|x:xf@numFmtId'],
  },
  // ChartEx: formula-only category dimensions, read from the cells.
  {
    name: 'Pareto',
    title: 'Pareto',
    verify: 'Verify: columns sorted 32, 16, 8, 4, 2, 1 under categories 0.03125, 0.0625, 0.125, 0.25, 0.5, 1; the cyan line climbs to 100 % on the right axis.',
    fill(s) {
      s.set(`B${HEAD}`, 'Area m2', headRight).set(`C${HEAD}`, 'Sheets per A0', headRight);
      ROWS.forEach((r, i) => s.set(`B${DATA + i}`, r.area).set(`C${DATA + i}`, 2 ** i));
    },
    chartex(name) {
      const data = dim('str', 'cat', { f: range(name, 'B') }) + dim('num', 'val', { f: range(name, 'C') });
      const plot = `<cx:series layoutId="clusteredColumn" uniqueId="${uniqueId(1)}">${seriesText(cellRef(name, `C${HEAD}`), 'Sheets per A0')}`
        + `${spPr(fill(COLOR.ink))}${dataLabels('outEnd', { v: true })}<cx:dataId val="0"/><cx:layoutPr><cx:aggregation/></cx:layoutPr><cx:axisId val="1"/></cx:series>`
        + `<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="${uniqueId(2)}">${spPr(line(COLOR.accent, 19050))}<cx:axisId val="2"/></cx:series>`;
      return exChart({ data, chartTitle: 'Sheets per A0 by area' }, plot, axes({
        cat: { gapWidth: 0 }, val: { min: 0, max: 40, majorUnit: 10, gridlines: true }, val2: { min: 0, max: 1, units: 'percentage', numFmt: '0%' },
      }));
    },
    covers: (n) => [`xl/charts/chartEx${n}.xml|cx:series@layoutId=paretoLine`, `xl/charts/chartEx${n}.xml|cx:strDim>cx:f`, `xl/charts/chartEx${n}.xml|cx:layoutPr>cx:aggregation`],
  },
  histogram('Histogram general', 'Histogram, General', 'Verify: edges 2.6, 22.6, 42.6, ... with a decimal point, as [2.6, 22.6], (22.6, 42.6]; counts 6, 1, 1, 0, 0, 1... by 20 cm width.', {
    column: 'Width cm', values: A_SERIES.map(([, w]) => w / 10), format: null, binSize: 20, max: 8, majorUnit: 2,
  }),
  histogram('Histogram grouped', 'Histogram, #,##0.0', 'Verify: edges drawn 37.0, 287.0, 537.0, 787.0, 1,037.0 (mm height), a decimal point and a group comma; open right closed bins.', {
    column: 'Height mm', values: A_SERIES.map(([, , h]) => h), format: '#,##0.0', binSize: 250, max: 8, majorUnit: 2,
  }),
  {
    name: 'Waterfall',
    title: 'Waterfall',
    verify: 'Verify: a first bar of 1, then five falling bars 0.5 to 0.03125 labelled with their category (1, 0.5, 0.25, 0.125, 0.0625, 0.03125) and value.',
    fill(s) {
      s.set(`B${HEAD}`, 'Area m2', headRight).set(`C${HEAD}`, 'Change m2', headRight);
      ROWS.forEach((r, i) => s.set(`B${DATA + i}`, r.area).set(`C${DATA + i}`, i === 0 ? 1 : -r.area));
    },
    chartex(name) {
      const data = dim('str', 'cat', { f: range(name, 'B') }) + dim('num', 'val', { f: range(name, 'C') });
      const plot = `<cx:series layoutId="waterfall" uniqueId="${uniqueId(3)}">${seriesText(cellRef(name, `C${HEAD}`), 'Change m2')}`
        + `${spPr(fill(COLOR.ink))}${dataLabels('outEnd', { c: true, v: true }, '<cx:separator>, </cx:separator>')}<cx:dataId val="0"/></cx:series>`;
      return exChart({ data, chartTitle: 'Cutting A0 in halves', legend: 't' }, plot, axes({ cat: { gapWidth: 0.5 }, val: { min: 0, max: 1.5, majorUnit: 0.5, gridlines: true } }));
    },
    covers: (n) => [`xl/charts/chartEx${n}.xml|cx:series@layoutId=waterfall`, `xl/charts/chartEx${n}.xml|cx:dataLabels>cx:separator`],
  },
  {
    name: 'Funnel',
    title: 'Funnel',
    verify: 'Verify: six bars from 0.841 down to 0.148 m width, each labelled with its category 1, 0.5, 0.25, 0.125, 0.0625, 0.03125 and value.',
    requires: 'cx2',
    fill: (s) => {
      s.set(`B${HEAD}`, 'Area m2', headRight).set(`C${HEAD}`, 'Width m', headRight);
      ROWS.forEach((r, i) => s.set(`B${DATA + i}`, r.area).set(`C${DATA + i}`, r.w));
    },
    chartex(name) {
      const data = dim('str', 'cat', { f: range(name, 'B') }) + dim('num', 'val', { f: range(name, 'C') });
      const plot = `<cx:series layoutId="funnel" uniqueId="${uniqueId(4)}">${seriesText(cellRef(name, `C${HEAD}`), 'Width m')}`
        + `${spPr(fill(COLOR.accent))}${dataLabels('ctr', { c: true, v: true }, '<cx:separator>, </cx:separator>')}<cx:dataId val="0"/></cx:series>`;
      return exChart({ data, chartTitle: 'A widths by area' }, plot, axes({ cat: { gapWidth: 0.25 } }));
    },
    covers: (n) => [`xl/charts/chartEx${n}.xml|cx:series@layoutId=funnel`],
  },
  {
    name: 'Box and whisker',
    title: 'Box and whisker',
    verify: 'Verify: two boxes under the categories 0.5 (A0 to A3 widths) and 1.5 (A4 to A7 widths, mm); the group labels carry a decimal point.',
    fill(s) {
      s.set(`B${HEAD}`, 'Group', headRight).set(`C${HEAD}`, 'Width mm', headRight);
      A_SERIES.slice(0, 8).forEach(([, w], i) => s.set(`B${DATA + i}`, i < 4 ? 0.5 : 1.5).set(`C${DATA + i}`, w));
    },
    chartex(name) {
      const last = DATA + 7;
      const data = dim('str', 'cat', { f: range(name, 'B', DATA, last) }) + dim('num', 'val', { f: range(name, 'C', DATA, last) });
      const plot = `<cx:series layoutId="boxWhisker" uniqueId="${uniqueId(5)}">${seriesText(cellRef(name, `C${HEAD}`), 'Width mm')}`
        + `${spPr(fill(COLOR.paper) + line(COLOR.ink))}<cx:dataId val="0"/>`
        + '<cx:layoutPr><cx:visibility meanLine="1" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="exclusive"/></cx:layoutPr></cx:series>';
      return exChart({ data, chartTitle: 'Widths by group' }, plot, axes({ cat: { gapWidth: 1 }, val: { min: 0, max: 1000, majorUnit: 250, gridlines: true } }));
    },
    covers: (n) => [`xl/charts/chartEx${n}.xml|cx:series@layoutId=boxWhisker`],
  },
  {
    name: 'Region map',
    title: 'Region map',
    verify: 'Verify: a world map with France, Japan and Mexico shaded by calling code (33, 81, 52); region names are looked up by name and stay as written.',
    requires: 'cx4',
    fill(s) {
      s.set(`B${HEAD}`, 'Country', head).set(`C${HEAD}`, 'Calling code', headRight);
      [['France', 33], ['Japan', 81], ['Mexico', 52]].forEach(([k, v], i) => s.set(`B${DATA + i}`, k).set(`C${DATA + i}`, v));
    },
    chartex(name) {
      const data = dim('str', 'cat', { f: range(name, 'B', DATA, DATA + 2) }) + dim('num', 'colorVal', { f: range(name, 'C', DATA, DATA + 2) });
      const plot = `<cx:series layoutId="regionMap" uniqueId="${uniqueId(6)}">${seriesText(cellRef(name, `C${HEAD}`), 'Calling code')}`
        + `${spPr(line(COLOR.ink, 3175))}<cx:valueColors><cx:minColor><a:srgbClr val="${COLOR.paper}"/></cx:minColor>`
        + `<cx:maxColor><a:srgbClr val="${COLOR.accent}"/></cx:maxColor></cx:valueColors>`
        + '<cx:valueColorPositions count="2"><cx:min><cx:extremeValue/></cx:min><cx:max><cx:extremeValue/></cx:max></cx:valueColorPositions>'
        + '<cx:dataId val="0"/><cx:layoutPr><cx:regionLabelLayout val="showAll"/></cx:layoutPr></cx:series>';
      return exChart({ data, chartTitle: 'Calling codes', legend: 'r' }, plot, '');
    },
    covers: (n) => [`xl/charts/chartEx${n}.xml|cx:series@layoutId=regionMap`, `xl/charts/chartEx${n}.xml|cx:regionLabelLayout@val=showAll`],
  },
  {
    name: 'Treemap',
    title: 'Treemap',
    verify: 'Verify: six tiles sized by width in m, each labelled with its single-level category 1, 0.5, 0.25, 0.125, 0.0625, 0.03125 and value.',
    fill: (s) => {
      s.set(`B${HEAD}`, 'Area m2', headRight).set(`C${HEAD}`, 'Width m', headRight);
      ROWS.forEach((r, i) => s.set(`B${DATA + i}`, r.area).set(`C${DATA + i}`, r.w));
    },
    chartex(name) {
      const data = dim('str', 'cat', { f: range(name, 'B') }) + dim('num', 'size', { f: range(name, 'C') });
      const plot = `<cx:series layoutId="treemap" uniqueId="${uniqueId(7)}">${seriesText(cellRef(name, `C${HEAD}`), 'Width m')}`
        + `${spPr(fill(COLOR.accent) + line(COLOR.paper, 12700))}${dataLabels('inEnd', { c: true, v: true }, '<cx:separator>, </cx:separator>')}`
        + '<cx:dataId val="0"/><cx:layoutPr><cx:parentLabelLayout val="banner"/></cx:layoutPr></cx:series>';
      return exChart({ data, chartTitle: 'Widths by area' }, plot, '');
    },
    covers: (n) => [`xl/charts/chartEx${n}.xml|cx:series@layoutId=treemap`, `xl/charts/chartEx${n}.xml|cx:numDim@type=size`],
  },
];

// Leap days 2000-2020: [Excel serial, ISO weekday number].
const LEAP = [[36585, 2], [38046, 7], [39507, 5], [40968, 3], [42429, 1], [43890, 6]];

function histogram(name, title, verify, { column, values, format, binSize, max, majorUnit }) {
  return {
    name,
    title,
    verify,
    fill(s) {
      const style = format ? { numFmt: format } : {};
      s.set(`B${HEAD}`, 'Size', head).set(`C${HEAD}`, column, headRight);
      A_SERIES.forEach(([k], i) => s.set(`B${DATA + i}`, k).set(`C${DATA + i}`, values[i], style));
    },
    chartex(sheetName) {
      const last = DATA + A_SERIES.length - 1;
      const data = dim('num', 'val', { f: range(sheetName, 'C', DATA, last), levels: [values], formatCode: format ?? 'General' });
      const plot = `<cx:series layoutId="clusteredColumn" uniqueId="${uniqueId(8)}">${seriesText(cellRef(sheetName, `C${HEAD}`), column)}`
        + `${spPr(fill(COLOR.ink))}${dataLabels('outEnd', { v: true })}<cx:dataId val="0"/>`
        + `<cx:layoutPr><cx:binning intervalClosed="r"><cx:binSize val="${binSize}"/></cx:binning></cx:layoutPr></cx:series>`;
      return exChart({ data, chartTitle: title }, plot, axes({ cat: { gapWidth: 0 }, val: { min: 0, max, majorUnit, gridlines: true } }));
    },
    covers: (n) => [`xl/charts/chartEx${n}.xml|cx:binning@intervalClosed=r`, `xl/charts/chartEx${n}.xml|cx:layoutPr>cx:binning`, `xl/charts/chartEx${n}.xml|cx:numDim>cx:lvl`],
  };
}

export default {
  id: ID,
  slug: 'category-labels',
  format: 'xlsx',
  title: 'Category label sources',
  covers: SHEETS.flatMap((spec, i) => spec.covers(i + 1)),
  parts() {
    const first = SHEETS[0];
    const s = sheet({ id: ID, title: 'Labels: numeric categories', verify: first.verify, cols: colsFor(4) });
    const parts = {};
    const overrides = {};
    SHEETS.forEach((spec, i) => {
      const n = i + 1;
      const name = i === 0 ? ID : spec.name;
      const dataCols = spec.cols ?? 4;
      const api = i === 0 ? s : s.addSheet({ name, cols: colsFor(dataCols) });
      if (i > 0) {
        api.set('B2', `${ID}, sheet ${n}`, { font: 'captionBold' })
          .set('B3', `Labels: ${spec.title}`, { font: 'title' }).height(3, XLSX.TITLE_ROW_PT)
          .set('B4', spec.verify, { font: 'caption' });
      }
      spec.fill(api);
      api.after('<drawing r:id="rId1"/>');
      const rel = [['rId1', 'drawing', `../drawings/drawing${n}.xml`]];
      if (i === 0) s.attach({ sheetRels: rel }); else api.rels(rel);
      const frame = frameFor(dataCols);
      parts[`xl/drawings/drawing${n}.xml`] = spec.chartex ? chartExDrawing({ ...frame, requires: spec.requires ?? 'cx1', name: spec.title }) : classicDrawing(frame);
      overrides[`xl/drawings/drawing${n}.xml`] = DRAWING_CT;
      if (spec.chartex) {
        parts[`xl/drawings/_rels/drawing${n}.xml.rels`] = relationships([['rId1', CHARTEX_REL, `../charts/chartEx${n}.xml`]]);
        parts[`xl/charts/chartEx${n}.xml`] = spec.chartex(name);
        const style = chartExStyleParts('xl/charts', n);
        Object.assign(parts, style.parts);
        Object.assign(overrides, style.overrides);
        overrides[`xl/charts/chartEx${n}.xml`] = CHARTEX_CT;
      } else {
        parts[`xl/drawings/_rels/drawing${n}.xml.rels`] = relationships([['rId1', 'chart', `../charts/chart${n}.xml`]]);
        parts[`xl/charts/chart${n}.xml`] = spec.classic(name);
        overrides[`xl/charts/chart${n}.xml`] = CHART_CT;
      }
    });
    s.attach({ parts, overrides });
    return s.build();
  },
};
