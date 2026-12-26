import { CHART_CT } from '../lib/chart.mjs';
import { themePart } from '../lib/draw-theme.mjs';
import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { relationships } from '../lib/opc.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, TYPE } = XLSX;
const ID = 'xlsx-040';
const COLS = [['A', MARGIN_COL], ...['B', 'C', 'D', 'E', 'F', 'G'].map((c) => [c, MODULE])];
const HAIR = 3175;
const RULE = 19050;
const DATE = 'yyyy\\-mm\\-dd';

// The columns have gaps of 1, 1, 3, 1, 3, 5 and 4 days from 1 January 2024. The
// line has dates of its own, nine days later and evenly two days apart.
const COLUMN_DATES = [45292, 45293, 45294, 45297, 45298, 45301, 45306, 45310];
const LINE_DATES = COLUMN_DATES.map((_, i) => 45301 + 2 * i);
const COLUMNS = [3, 10, 6, 5, 12, 11, 8, 4];
const LINE = [20, 40, 30, 50, 20, 30, 50, 40];

const CHART_ROWS = 24;
const HEAD_ROW = FIRST_ROW + CHART_ROWS + 1; // the row of the captions of the data
const FIRST = HEAD_ROW + 1;
const LAST = HEAD_ROW + COLUMNS.length;

const fill = (rgb) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
const stroke = (w, rgb) => `<c:spPr><a:ln w="${w}">${fill(rgb)}</a:ln></c:spPr>`;
const TEXT = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${TYPE.caption * 100}"><a:latin typeface="${FONT.latin}"/></a:defRPr></a:pPr>`
  + `<a:endParaRPr lang="${LANG.latin}"/></a:p></c:txPr>`;
const num = (tag, column, code, values) => `<c:${tag}><c:numRef><c:f>'${ID}'!$${column}$${FIRST}:$${column}$${LAST}</c:f>`
  + `<c:numCache><c:formatCode>${code}</c:formatCode><c:ptCount val="${values.length}"/>`
  + `${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:${tag}>`;

const axis = (kind, id, crossing, { deleted = 0, pos, scale = '', grid = '', code = 'General', crosses = 'autoZero', tail }) =>
  `<c:${kind}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/>${scale}</c:scaling><c:delete val="${deleted}"/><c:axPos val="${pos}"/>${grid}`
  + `<c:numFmt formatCode="${code}" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>`
  + `${stroke(HAIR, COLOR.ink)}<c:crossAx val="${crossing}"/><c:crosses val="${crosses}"/>${tail}</c:${kind}>`;
const values = (max, unit) => ({
  scale: `<c:max val="${max}"/><c:min val="0"/>`, tail: `<c:crossBetween val="between"/><c:majorUnit val="${unit}"/>`,
});
const days = '<c:auto val="0"/><c:lblOffset val="100"/><c:baseTimeUnit val="days"/>';

const chartPart = () => XML_DECL + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
  + '<c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>'
  + '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
  + `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Columns</c:v></c:tx><c:spPr>${fill(COLOR.ink)}</c:spPr><c:invertIfNegative val="0"/>`
  + `${num('cat', 'B', DATE, COLUMN_DATES)}${num('val', 'C', 'General', COLUMNS)}</c:ser><c:gapWidth val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart>`
  + '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'
  + `<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Line</c:v></c:tx>${stroke(RULE, COLOR.accent)}`
  + `<c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>${fill(COLOR.accent)}<a:ln><a:noFill/></a:ln></c:spPr></c:marker>`
  + `${num('cat', 'D', DATE, LINE_DATES)}${num('val', 'E', 'General', LINE)}<c:smooth val="0"/></c:ser><c:marker val="1"/><c:axId val="3"/><c:axId val="4"/></c:lineChart>`
  + axis('dateAx', 1, 2, { pos: 'b', code: DATE, tail: `${days}<c:majorUnit val="3"/><c:majorTimeUnit val="days"/>` })
  + axis('valAx', 2, 1, { pos: 'l', grid: `<c:majorGridlines>${stroke(HAIR, COLOR.ink)}</c:majorGridlines>`, ...values(12, 3) })
  + axis('valAx', 4, 3, { pos: 'r', crosses: 'max', ...values(60, 15) })
  + axis('dateAx', 3, 4, { deleted: 1, pos: 'b', code: DATE, tail: days })
  + '</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
  + `<c:spPr>${fill(COLOR.paper)}<a:ln w="${HAIR}">${fill(COLOR.ink)}</a:ln></c:spPr>${TEXT}</c:chartSpace>`;

const corner = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const drawingPart = () => XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + `<xdr:twoCellAnchor editAs="oneCell">${corner('from', 1, FIRST_ROW - 1)}${corner('to', COLS.length, FIRST_ROW - 1 + CHART_ROWS)}`
  + '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
  + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
  + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${R} r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`
  + '<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';

export default {
  id: ID,
  slug: 'dates-on-two-axis-pairs',
  format: 'xlsx',
  title: 'Columns and a line on two date axes',
  covers: [
    'xl/charts/chart1.xml|c:plotArea>c:dateAx',
    'xl/charts/chart1.xml|c:dateAx>c:baseTimeUnit',
    'xl/charts/chart1.xml|c:dateAx>c:majorTimeUnit',
    'xl/charts/chart1.xml|c:delete@val',
    'xl/charts/chart1.xml|c:lineChart>c:ser',
  ],
  parts() {
    const s = sheet({
      id: ID,
      title: 'Dates on two axis pairs',
      verify: 'Verify: each point of the line stands over a column. Its own dates count for nothing, as their axis is deleted.',
      cols: COLS,
    }).theme(themePart());
    const right = { align: { horizontal: 'right' } };
    ['Date', 'Columns', 'Date', 'Line'].forEach((caption, i) => s.set(`${'BCDE'[i]}${HEAD_ROW}`, caption, { font: 'captionBold', ...right }));
    COLUMNS.forEach((_, i) => {
      s.set(`B${FIRST + i}`, COLUMN_DATES[i], { numFmt: DATE, ...right }).set(`C${FIRST + i}`, COLUMNS[i], right)
        .set(`D${FIRST + i}`, LINE_DATES[i], { numFmt: DATE, ...right }).set(`E${FIRST + i}`, LINE[i], right);
    });
    s.after('<drawing r:id="rId1"/>').attach({
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      parts: {
        'xl/drawings/drawing1.xml': drawingPart(),
        'xl/drawings/_rels/drawing1.xml.rels': relationships([['rId1', 'chart', '../charts/chart1.xml']]),
        'xl/charts/chart1.xml': chartPart(),
      },
      overrides: {
        'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml',
        'xl/charts/chart1.xml': CHART_CT,
      },
    });
    return s.build();
  },
};
