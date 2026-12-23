import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { CHART_CT } from '../lib/chart.mjs';
import { A_SERIES, B_SERIES, C_SERIES } from '../lib/iso216.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
const SHEET = 'xlsx-029';
const N = 5;
// Sheet widths of sizes 0 to 4 in the three ISO 216 / ISO 269 series.
const SERIES = [
  ['C', 'A series (ISO 216), sheet width in millimetres', A_SERIES],
  ['D', 'B series (ISO 216), sheet width in millimetres', B_SERIES],
  ['E', 'C series (ISO 269), sheet width in millimetres', C_SERIES],
];
const first = FIRST_ROW + 1;
const last = first + N - 1;
const ref = (col) => `'${SHEET}'!$${col}$${first}:$${col}$${last}`;

const ink = `<a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`;
const SZ = XLSX.TYPE.caption * 100;
// The feature under test: legend text of 3 pt, whose filled keys Excel draws
// smaller with the text.
const LEGEND_SZ = 300;
const txPr = (sz) => `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}">${ink}<a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr><a:endParaRPr lang="${LANG.latin}"/></a:p></c:txPr>`;
const pts = (list) => `<c:ptCount val="${list.length}"/>${list.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
const cat = `<c:cat><c:strRef><c:f>${ref('B')}</c:f><c:strCache>${pts(Array.from({ length: N }, (_, i) => String(i)))}</c:strCache></c:strRef></c:cat>`;
const FILLS = [ink, `<a:solidFill><a:srgbClr val="${COLOR.accent}"/></a:solidFill>`, '<a:noFill/>'];
// The names are literal: Excel reads a referenced name from its cell again,
// and the column heads are shorter than the names that fill a legend row.
const ser = ([col, name, rows], i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>`
  + `<c:tx><c:v>${esc(name)}</c:v></c:tx>`
  + `<c:spPr>${FILLS[i]}<a:ln w="6350">${ink}</a:ln></c:spPr><c:invertIfNegative val="0"/>${cat}`
  + `<c:val><c:numRef><c:f>${ref(col)}</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(rows.slice(0, N).map(([, w]) => w))}</c:numCache></c:numRef></c:val></c:ser>`;
const RULE = `<c:spPr><a:ln w="6350">${ink}</a:ln></c:spPr>`;

const CHART = XML_DECL + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
  + '<c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>'
  + '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
  + SERIES.map(ser).join('')
  + '<c:gapWidth val="50"/><c:axId val="10"/><c:axId val="100"/></c:barChart>'
  + '<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>'
  + `<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${RULE}${txPr(SZ)}`
  + '<c:crossAx val="100"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
  + '<c:valAx><c:axId val="100"/><c:scaling><c:orientation val="minMax"/><c:max val="1000"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'
  + `<c:majorGridlines><c:spPr><a:ln w="3175">${ink}</a:ln></c:spPr></c:majorGridlines>`
  + `<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${RULE}${txPr(SZ)}`
  + '<c:crossAx val="10"/><c:crosses val="autoZero"/><c:crossBetween val="between"/><c:majorUnit val="500"/></c:valAx>'
  + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>'
  + `<c:legend><c:legendPos val="b"/><c:overlay val="0"/>${txPr(LEGEND_SZ)}</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`
  + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>';

const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
// Two modules wide (G:H), so each legend entry takes its own row, also in the
// slightly narrower columns of an Excel printout, and the
// filled keys of the three rows stand one above another.
const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + `<xdr:twoCellAnchor editAs="oneCell">${cell('from', 6, FIRST_ROW - 1)}${cell('to', 8, FIRST_ROW + 15)}`
  + '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
  + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
  + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`
  + '<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';

export default {
  id: 'xlsx-029',
  slug: 'small-legend-keys',
  format: 'xlsx',
  title: 'Filled legend keys under 3 pt text',
  covers: [
    'xl/charts/chart1.xml|c:chart>c:legend',
    'xl/charts/chart1.xml|c:legend>c:legendPos',
    'xl/charts/chart1.xml|c:legendPos@val=b',
    'xl/charts/chart1.xml|c:legend>c:txPr',
    'xl/charts/chart1.xml|c:barChart>c:ser',
  ],
  parts() {
    const s = sheet({
      id: SHEET,
      title: 'Filled legend keys under 3 pt text',
      verify: 'Verify: three legend rows below the plot; their filled keys do not overlap and stay inside the chart.',
      cols: [['A', MARGIN_COL], ['B', MODULE / 2], ['C', MODULE / 2], ['D', MODULE / 2], ['E', MODULE / 2], ['F', MARGIN_COL], ['G', MODULE], ['H', MODULE]],
    });
    s.set(`B${FIRST_ROW}`, 'Size', { font: 'captionBold' });
    SERIES.forEach(([col, , rows]) => s.set(`${col}${FIRST_ROW}`, `${rows[0][0][0]} mm`, { font: 'captionBold', align: { horizontal: 'right' } }));
    for (let i = 0; i < N; i++) {
      s.set(`B${first + i}`, i);
      SERIES.forEach(([col, , rows]) => s.set(`${col}${first + i}`, rows[i][1]));
    }
    const notes = [
      'Sheet widths in mm, sizes 0 to 4.',
      'The legend text is 3 pt. Its filled',
      'keys are about half a line high.',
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
