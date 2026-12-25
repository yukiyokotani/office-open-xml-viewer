import { CHART_CT } from '../lib/chart.mjs';
import {
  CHARTEX_CT, CHARTEX_REL, DRAWING_CT, axes, chartExDrawing, chartExPart, chartExStyleParts, dim, fill, line, spPr, txPr, uniqueId,
} from '../lib/chartex.mjs';
import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, TYPE } = XLSX;
const ID = 'xlsx-034';
const CAP = TYPE.caption;
const headRight = { font: 'captionBold', align: { horizontal: 'right' } };
const QUARTERS = [['Q1', 90], ['Q2', 91], ['Q3', 92], ['Q4', 92]];
// The total bar of the waterfalls.
const YEAR = ['Year', 365];
const SERIES_NAME = 'Days';
const HEAD = FIRST_ROW;
const DATA = FIRST_ROW + 1;

// ── Chart extensions: one sheet per title ───────────────────────────────────
// The frame is four modules wide, so that a portrait page holds the whole chart.
const EX_COLS = [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MARGIN_COL], ['E', MODULE], ['F', MODULE], ['G', MODULE], ['H', MODULE]];
const EX_FRAME = { from: [4, FIRST_ROW - 1], to: [8, FIRST_ROW - 1 + 18] };
const TEXTLESS = '<cx:title pos="t" align="ctr" overlay="0"/>';
const BLANK = '<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:rich><a:bodyPr/><a:lstStyle/>'
  + `<a:p><a:endParaRPr lang="${LANG.latin}"/></a:p></cx:rich></cx:tx></cx:title>`;
const EX = [
  { name: ID, title: 'Automatic chart titles', layout: 'waterfall', titleXml: TEXTLESS,
    verify: 'Verify: the waterfall has the automatic title "Chart Title" (in the language of Excel), not the series name.' },
  { name: 'Treemap', title: 'Treemap, title without text', layout: 'treemap', titleXml: TEXTLESS,
    verify: 'Verify: the treemap has the automatic title "Chart Title" (in the language of Excel), not the series name.' },
  { name: 'Blank title', title: 'Waterfall, blank title', layout: 'waterfall', titleXml: BLANK,
    verify: 'Verify: the text of the title is authored and empty; no words stand above the plot.' },
  { name: 'No title', title: 'Waterfall, no title', layout: 'waterfall', titleXml: '',
    verify: 'Verify: there is no title element; the plot starts at the top of the frame.' },
];

function exChart({ layout, titleXml }, i) {
  const type = layout === 'treemap' ? 'size' : 'val';
  const rows = layout === 'treemap' ? QUARTERS : [...QUARTERS, YEAR];
  const data = dim('str', 'cat', { levels: [rows.map(([k]) => k)] })
    + dim('num', type, { levels: [rows.map(([, v]) => v)], formatCode: 'General' });
  const look = layout === 'treemap' ? fill(COLOR.accent) + line(COLOR.paper, 12700) : fill(COLOR.ink);
  const series = `<cx:series layoutId="${layout}" uniqueId="${uniqueId(i + 1)}"><cx:tx><cx:txData><cx:v>${SERIES_NAME}</cx:v></cx:txData></cx:tx>`
    + `${spPr(look)}<cx:dataLabels pos="${layout === 'treemap' ? 'inEnd' : 'outEnd'}">${txPr(CAP)}`
    + `<cx:visibility seriesName="0" categoryName="${layout === 'treemap' ? 1 : 0}" value="1"/></cx:dataLabels><cx:dataId val="0"/>`
    + `${layout === 'treemap' ? '' : '<cx:layoutPr><cx:subtotals><cx:idx val="4"/></cx:subtotals></cx:layoutPr>'}</cx:series>`;
  return chartExPart({
    data: [[0, data]], titleXml, textPt: CAP, plot: series,
    axesXml: layout === 'treemap' ? '' : axes({ cat: { gapWidth: 0.5 }, val: { min: 0, max: 400, majorUnit: 100, gridlines: true } }),
  });
}

// ── Classic charts: ten on two sheets, so that no page break cuts one ───────
const CLASSIC_COLS = [['A', MARGIN_COL], ...['B', 'C', 'D', 'E', 'F', 'G'].map((c) => [c, MODULE])];
// Two charts per row, three modules wide and 11 rows high under a caption row.
const ROWS_PER_CHART = 13;
const FIRST_CHART_ROW = DATA + QUARTERS.length + 1;
const LAST = DATA + QUARTERS.length - 1;
const ref = (name, col) => `'${name}'!$${col}$${DATA}:$${col}$${LAST}`;
const FLAG0 = '<c:autoTitleDeleted val="0"/>';
const EMPTY_TITLE = '<c:title><c:overlay val="0"/></c:title>';
const BLANK_TITLE = '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>'
  + `<a:p><a:endParaRPr lang="${LANG.latin}"/></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
const ONE = [SERIES_NAME];
// `sized: false` leaves the size of the chart text, and so of its title, to Excel.
const COLUMNS = [
  { caption: 'Title without text, two series: "Chart Title"', head: EMPTY_TITLE + FLAG0, names: ONE.concat('Weeks') },
  { caption: 'Title without text, one series without a name', head: EMPTY_TITLE + FLAG0, names: [null] },
  { caption: 'Blank title, one named series: room, no text', head: BLANK_TITLE + FLAG0, names: ONE },
  { caption: 'No title, flag 0: series name, 10 pt bold', head: FLAG0, names: ONE, sized: false },
  { caption: 'No title, flag 0, chart text of 8 pt: 9.6 pt bold', head: FLAG0, names: ONE },
  { caption: 'No title and no flag: no title', head: '', names: ONE, sized: false },
];
const PIES_AND_STYLE = [
  { caption: 'Pie of two series, no title, flag 0: first name', head: FLAG0, names: ONE.concat('Weeks'), group: 'pie' },
  { caption: 'Pie of two series, title without text: first name', head: EMPTY_TITLE + FLAG0, names: ONE.concat('Weeks'), group: 'pie' },
  { caption: 'Doughnut of two series, no title, flag 0: none', head: FLAG0, names: ONE.concat('Weeks'), group: 'doughnut' },
  { caption: 'No title, flag 0: linked style not applied', head: FLAG0, names: ONE, sized: false, linkedStyle: true },
];
// Italic on cyan. Belongs to a title element, which the last chart does not have.
const STYLE_TITLE = '<cs:title><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef>'
  + `<cs:spPr>${fill(COLOR.accent)}</cs:spPr><cs:defRPr sz="1200" b="0" i="1"/></cs:title>`;
const classicText = (tag, sz, color = '') => `<c:${tag}><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr${sz ? ` sz="${sz * 100}"` : ''}>`
  + `${color}<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr><a:endParaRPr lang="${LANG.latin}"/></a:p></c:${tag}>`;
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
const WEEKS = [13, 13, 13, 13];

function classicChart(sheetName, { head, names, sized = true, group = 'bar' }) {
  // Slices alternate, with a paper line between them.
  const slices = QUARTERS.map((_, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/>`
    + `<c:spPr>${fill(i % 2 ? COLOR.accent : COLOR.ink)}${line(COLOR.paper, 12700)}</c:spPr></c:dPt>`).join('');
  const ser = names.map((name, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${name ? `<c:tx><c:v>${name}</c:v></c:tx>` : ''}`
    + `${group === 'bar' ? `<c:spPr>${fill(i ? COLOR.accent : COLOR.ink)}</c:spPr><c:invertIfNegative val="0"/>` : slices}`
    + `<c:cat><c:strRef><c:f>${ref(sheetName, 'B')}</c:f><c:strCache>${pts(QUARTERS.map(([k]) => k))}</c:strCache></c:strRef></c:cat>`
    + `<c:val><c:numRef><c:f>${ref(sheetName, i ? 'D' : 'C')}</c:f><c:numCache><c:formatCode>General</c:formatCode>`
    + `${pts(i ? WEEKS : QUARTERS.map(([, v]) => v))}</c:numCache></c:numRef></c:val></c:ser>`).join('');
  const axis = `<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>`
    + `<c:spPr>${line(COLOR.ink)}</c:spPr>${classicText('txPr', CAP, fill(COLOR.ink))}`;
  const bars = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}`
    + '<c:gapWidth val="50"/><c:axId val="10"/><c:axId val="100"/></c:barChart>'
    + `<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${axis}`
    + '<c:crossAx val="100"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
    + '<c:valAx><c:axId val="100"/><c:scaling><c:orientation val="minMax"/><c:max val="100"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'
    + `<c:majorGridlines><c:spPr>${line(COLOR.ink, 3175)}</c:spPr></c:majorGridlines>${axis}`
    + '<c:crossAx val="10"/><c:crosses val="autoZero"/><c:crossBetween val="between"/><c:majorUnit val="50"/></c:valAx>';
  const plot = group === 'bar' ? bars : `<c:${group}Chart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/>`
    + `${group === 'doughnut' ? '<c:holeSize val="50"/>' : ''}</c:${group}Chart>`;
  return XML_DECL + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
    + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + `<c:roundedCorners val="0"/><c:chart>${head}<c:plotArea><c:layout/>${plot}`
    + '</c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
    + `<c:spPr>${fill(COLOR.paper)}${line(COLOR.ink, 3175)}</c:spPr>${classicText('txPr', sized ? CAP : 0)}</c:chartSpace>`;
}

const at = (i) => ({ col: i % 2 ? 4 : 1, row: FIRST_CHART_ROW + Math.floor(i / 2) * ROWS_PER_CHART });
const corner = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const classicDrawing = (charts) => XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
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
  slug: 'automatic-chart-titles',
  format: 'xlsx',
  title: 'Automatic chart titles',
  covers: [
    'xl/charts/chartEx1.xml|cx:chart>cx:title',
    'xl/charts/chartEx2.xml|cx:series@layoutId=treemap',
    'xl/charts/chartEx3.xml|cx:title>cx:tx',
    'xl/charts/chart1.xml|c:title>c:overlay',
    'xl/charts/chart1.xml|c:chart>c:autoTitleDeleted',
    'xl/charts/chart3.xml|c:title>c:tx',
    'xl/charts/chart4.xml|c:chart>c:autoTitleDeleted',
    'xl/charts/chart7.xml|c:pieChart>c:ser',
    'xl/charts/chart9.xml|c:doughnutChart>c:ser',
  ],
  parts() {
    const s = sheet({ id: ID, title: EX[0].title, verify: EX[0].verify, cols: EX_COLS });
    const parts = {};
    const overrides = {};
    const quarters = (api) => {
      api.set(`B${HEAD}`, 'Quarter', { font: 'captionBold' }).set(`C${HEAD}`, 'Days', headRight);
      QUARTERS.forEach(([k, v], i) => api.set(`B${DATA + i}`, k).set(`C${DATA + i}`, v));
    };
    const added = (n, name, title, verify, cols) => {
      const api = s.addSheet({ name, cols });
      return api.set('B2', `${ID}, sheet ${n}`, { font: 'captionBold' })
        .set('B3', title, { font: 'title' }).height(3, XLSX.TITLE_ROW_PT)
        .set('B4', verify, { font: 'caption' });
    };
    EX.forEach((spec, i) => {
      const n = i + 1;
      const api = i === 0 ? s : added(n, spec.name, spec.title, spec.verify, EX_COLS);
      quarters(api);
      api.after('<drawing r:id="rId1"/>');
      const rel = [['rId1', 'drawing', `../drawings/drawing${n}.xml`]];
      if (i === 0) s.attach({ sheetRels: rel }); else api.rels(rel);
      parts[`xl/drawings/drawing${n}.xml`] = chartExDrawing({ ...EX_FRAME, name: spec.title });
      parts[`xl/drawings/_rels/drawing${n}.xml.rels`] = relationships([['rId1', CHARTEX_REL, `../charts/chartEx${n}.xml`]]);
      parts[`xl/charts/chartEx${n}.xml`] = exChart(spec, i);
      const style = chartExStyleParts('xl/charts', n);
      Object.assign(parts, style.parts);
      Object.assign(overrides, style.overrides, { [`xl/drawings/drawing${n}.xml`]: DRAWING_CT, [`xl/charts/chartEx${n}.xml`]: CHARTEX_CT });
    });

    let chart = 0;
    [
      ['Classic charts', 'Verify: each chart has the title that its caption names, and nothing else above the plot.', COLUMNS],
      ['Pies and style', 'Verify: each chart has the title that its caption names; no title is italic or on cyan.', PIES_AND_STYLE],
    ].forEach(([name, verify, charts], k) => {
      const n = EX.length + 1 + k;
      const api = added(n, name, name, verify, CLASSIC_COLS);
      quarters(api);
      api.set(`D${HEAD}`, 'Weeks', headRight);
      WEEKS.forEach((v, i) => api.set(`D${DATA + i}`, v));
      const rels = charts.map((spec, i) => {
        chart += 1;
        const { col, row } = at(i);
        api.set(`${'ABCDEFG'[col]}${row}`, spec.caption, { font: 'caption' });
        parts[`xl/charts/chart${chart}.xml`] = classicChart(name, spec);
        overrides[`xl/charts/chart${chart}.xml`] = CHART_CT;
        if (spec.linkedStyle) {
          const style = chartExStyleParts('xl/charts', EX.length + 1);
          for (const [part, xml] of Object.entries(style.parts)) {
            parts[part.replace(`chartEx${EX.length + 1}.`, `chart${chart}.`)] = xml.replace(/<cs:title>.*<\/cs:title>/, STYLE_TITLE);
          }
          Object.assign(overrides, style.overrides);
        }
        return [`rId${i + 1}`, 'chart', `../charts/chart${chart}.xml`];
      });
      api.after('<drawing r:id="rId1"/>').rels([['rId1', 'drawing', `../drawings/drawing${n}.xml`]]);
      parts[`xl/drawings/drawing${n}.xml`] = classicDrawing(charts);
      parts[`xl/drawings/_rels/drawing${n}.xml.rels`] = relationships(rels);
      overrides[`xl/drawings/drawing${n}.xml`] = DRAWING_CT;
    });
    s.attach({ parts, overrides });
    return s.build();
  },
};
