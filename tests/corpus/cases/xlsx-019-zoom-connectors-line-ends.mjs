import { COLOR, XLSX } from '../lib/grid.mjs';
import { R, sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, TITLE_ROW_PT } = XLSX;
const COLS = [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MARGIN_COL], ['E', MODULE], ['F', MODULE], ['G', MARGIN_COL], ['H', MODULE], ['I', MODULE]];

// Three line objects on cell edges, each two modules wide and 9 rows tall:
// B10:C18 a straight connector, E10:F18 an elbow connector, H10:I18 a custom
// geometry line. All three carry a 1.5 pt dashed outline (a:ln w 19050,
// prstDash dash), a tail end (triangle, large) and a head end of another type.
const FIRST = FIRST_ROW + 3; // 0-based row index 9 = row 10
const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const ln = (head) => `<a:ln w="19050"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill><a:prstDash val="dash"/>`
  + `<a:headEnd type="${head}" w="med" len="med"/><a:tailEnd type="triangle" w="lg" len="lg"/></a:ln>`;
// The anchor places the object; the xfrm records the same box in EMU, as Excel
// writes it. At 96 dpi a 12-character module is 89 px, a 2-character margin
// 19 px, a 12 pt row 16 px and the 36 pt title row 48 px, so row 10 starts
// 8 rows of 16 px plus the title row below the top of the sheet.
const PX = 9525;
const MODULE_PX = 89;
const MARGIN_PX = 19;
const TOP_PX = 8 * 16 + 48;
const MODULE_X = [MARGIN_PX, MARGIN_PX + 2 * MODULE_PX + MARGIN_PX, MARGIN_PX + 4 * MODULE_PX + 2 * MARGIN_PX];
const xfrm = (i) => `<a:xfrm><a:off x="${MODULE_X[i] * PX}" y="${TOP_PX * PX}"/><a:ext cx="${2 * MODULE_PX * PX}" cy="${9 * 16 * PX}"/></a:xfrm>`;
const anchor = (c1, c2, body) => `<xdr:twoCellAnchor editAs="twoCell">${cell('from', c1, FIRST)}${cell('to', c2, FIRST + 9)}${body}<xdr:clientData/></xdr:twoCellAnchor>`;
const connector = (id, name, prst, head, i) => `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>`
  + `<xdr:spPr>${xfrm(i)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${ln(head)}</xdr:spPr></xdr:cxnSp>`;
// An open zigzag path, no fill: up to the middle top, then down to the right.
const freeform = (id, name, head, i) => `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr>`
  + `<xdr:spPr>${xfrm(i)}<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>`
  + '<a:pathLst><a:path w="100" h="100" fill="none"><a:moveTo><a:pt x="0" y="100"/></a:moveTo>'
  + '<a:lnTo><a:pt x="50" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo></a:path></a:pathLst></a:custGeom>'
  + `<a:noFill/>${ln(head)}</xdr:spPr></xdr:sp>`;
const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
  + anchor(1, 3, connector(2, 'Straight connector', 'straightConnector1', 'oval', 0))
  + anchor(4, 6, connector(3, 'Elbow connector', 'bentConnector3', 'diamond', 1))
  + anchor(7, 9, freeform(4, 'Custom geometry line', 'stealth', 2))
  + '</xdr:wsDr>';

const LABELS = [
  ['B', 'straightConnector1', 'head oval, tail triangle'],
  ['E', 'bentConnector3', 'head diamond, tail triangle'],
  ['H', 'custGeom, open path', 'head stealth, tail triangle'],
];
function furniture(api, id, title, verify) {
  api.set('B2', id, { font: 'captionBold' });
  api.set('B3', title, { font: 'title' }).height(3, TITLE_ROW_PT);
  api.set('B4', verify, { font: 'caption' });
  for (const [col, name, ends] of LABELS) {
    api.set(`${col}${FIRST_ROW}`, name, { font: 'captionBold' });
    api.set(`${col}${FIRST_ROW + 1}`, 'dash, w 19050 (1.5 pt)', { font: 'caption' });
    api.set(`${col}${FIRST_ROW + 2}`, ends, { font: 'caption' });
  }
}

export default {
  id: 'xlsx-019',
  slug: 'zoom-connectors-line-ends',
  format: 'xlsx',
  title: 'Zoomed connectors and line ends',
  covers: [
    'xl/worksheets/sheet1.xml|x:sheetView@zoomScale',
    'xl/worksheets/sheet1.xml|x:sheetView@zoomScaleNormal',
    'xl/worksheets/sheet2.xml|x:sheetView@zoomScale',
    'xl/drawings/drawing1.xml|xdr:twoCellAnchor>xdr:cxnSp',
    'xl/drawings/drawing1.xml|xdr:cxnSp>xdr:nvCxnSpPr',
    'xl/drawings/drawing1.xml|a:prstGeom@prst',
    'xl/drawings/drawing1.xml|xdr:spPr>a:custGeom',
    'xl/drawings/drawing1.xml|a:path@fill=none',
    'xl/drawings/drawing1.xml|a:ln@w',
    'xl/drawings/drawing1.xml|a:ln>a:prstDash',
    'xl/drawings/drawing1.xml|a:prstDash@val=dash',
    'xl/drawings/drawing1.xml|a:ln>a:headEnd',
    'xl/drawings/drawing1.xml|a:headEnd@type=oval',
    'xl/drawings/drawing1.xml|a:headEnd@type=diamond',
    'xl/drawings/drawing1.xml|a:headEnd@type=stealth',
    'xl/drawings/drawing1.xml|a:ln>a:tailEnd',
    'xl/drawings/drawing1.xml|a:tailEnd@type=triangle',
    'xl/drawings/drawing1.xml|a:tailEnd@w=lg',
    'xl/drawings/drawing1.xml|a:tailEnd@len=lg',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-019',
      title: 'Zoom 200 %',
      verify: 'Verify: zoom 200 %; line widths, dashes and arrowheads scale with it, like the cell edges.',
      cols: COLS,
      gridLines: true,
    });
    for (const [col, name, ends] of LABELS) {
      s.set(`${col}${FIRST_ROW}`, name, { font: 'captionBold' });
      s.set(`${col}${FIRST_ROW + 1}`, 'dash, w 19050 (1.5 pt)', { font: 'caption' });
      s.set(`${col}${FIRST_ROW + 2}`, ends, { font: 'caption' });
    }
    s.after('<drawing r:id="rId1"/>');
    const half = s.addSheet({ name: 'xlsx-019 zoom 50', cols: COLS, gridLines: true });
    furniture(half, 'xlsx-019', 'Zoom 50 %', 'Verify: zoom 50 %; the same lines at half scale: width about 0.75 pt, arrowheads halved.');
    half.after('<drawing r:id="rId1"/>');
    half.rels([['rId1', 'drawing', '../drawings/drawing2.xml']]);
    s.attach({
      parts: { 'xl/drawings/drawing1.xml': DRAWING, 'xl/drawings/drawing2.xml': DRAWING },
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      overrides: {
        'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml',
        'xl/drawings/drawing2.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml',
      },
    });
    const files = s.build();
    const VIEW = '<sheetView workbookViewId="0"/>';
    for (const [name, zoom] of [['xl/worksheets/sheet1.xml', 200], ['xl/worksheets/sheet2.xml', 50]]) {
      if (!files[name].includes(VIEW)) throw new Error(`${name}: sheetView not found`);
      files[name] = files[name].replace(VIEW, `<sheetView zoomScale="${zoom}" zoomScaleNormal="${zoom}" workbookViewId="0"/>`);
    }
    return files;
  },
};
