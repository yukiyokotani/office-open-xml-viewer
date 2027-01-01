import { COLOR, XLSX } from '../lib/grid.mjs';
import { relationships } from '../lib/opc.mjs';
import { gridPicture } from '../lib/png.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT } = XLSX;
const EMU_PER_PT = 12700;
// Every anchor is 4 rows (48 pt) high and lies flat: 144 pt wide, or the two
// module columns B and C. Excel gives such an anchor the box after the quarter
// turn, so the object's own box stands upright, 48 pt wide, about its centre.
const ROWS = 4;
const LONG = 144 * EMU_PER_PT;
const SHORT = ROWS * ROW_PT * EMU_PER_PT;
const QUARTER = 90 * 60000;
/** One block: a caption row, the object, an empty row. */
const BLOCK = ROWS + 2;
const PICTURE = gridPicture({ cols: 1, rows: 3, field: 64, gutterX: 0, fieldH: 64, gutterY: 0, accent: [[0, 0]] });

const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const line = (color) => `<a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln>`;
// Only the size counts here; the anchor places the object.
const xfrm = (attrs, more = '') => `<a:xfrm ${attrs}><a:off x="0" y="0"/><a:ext cx="${SHORT}" cy="${LONG}"/>${more}</a:xfrm>`;
const sp = (id, name, transform, prst, color = COLOR.ink) => `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr>`
  + `<xdr:spPr>${transform}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${line(color)}</xdr:spPr></xdr:sp>`;
const part = (id, name, top, height, color) => sp(id, name, `<a:xfrm><a:off x="0" y="${top}"/><a:ext cx="${SHORT}" cy="${height}"/></a:xfrm>`, 'rect', color);

const OBJECTS = [
  { label: 'shape, rot 90: the arrow points left', xml: sp(2, 'Shape', xfrm(`rot="${QUARTER}"`), 'downArrow') },
  { label: 'shape, rot 90 flipV: the arrow points right', xml: sp(3, 'Flipped shape', xfrm(`rot="${QUARTER}" flipV="1"`), 'downArrow') },
  {
    label: 'group, rot 90: its upper third is on the right',
    xml: '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>'
      + xfrm(`rot="${QUARTER}"`, `<a:chOff x="0" y="0"/><a:chExt cx="${SHORT}" cy="${LONG}"/>`) + '</xdr:grpSpPr>'
      + part(5, 'Upper third', 0, LONG / 3, COLOR.accent) + part(6, 'Lower two thirds', LONG / 3, (LONG / 3) * 2) + '</xdr:grpSp>',
  },
  {
    label: 'picture, rot 270: its upper third is on the left',
    xml: '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="7" name="Picture"/><xdr:cNvPicPr/></xdr:nvPicPr>'
      + '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
      + `<xdr:spPr>${xfrm(`rot="${3 * QUARTER}"`)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`,
  },
];
const captionRow = (i) => FIRST_ROW + i * BLOCK;
// The shapes span the cells B:C; the group and the picture state their size.
const anchors = OBJECTS.map(({ xml }, i) => {
  const top = captionRow(i);
  return i < 2
    ? `<xdr:twoCellAnchor>${cell('from', 1, top)}${cell('to', 3, top + ROWS)}${xml}<xdr:clientData/></xdr:twoCellAnchor>`
    : `<xdr:oneCellAnchor>${cell('from', 1, top)}<xdr:ext cx="${LONG}" cy="${SHORT}"/>${xml}<xdr:clientData/></xdr:oneCellAnchor>`;
}).join('');
const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
  + `${anchors}</xdr:wsDr>`;

export default {
  id: 'xlsx-043',
  slug: 'quarter-turned-anchors',
  format: 'xlsx',
  title: 'Quarter-turned anchors',
  covers: [
    'xl/drawings/drawing1.xml|xdr:twoCellAnchor>xdr:sp',
    'xl/drawings/drawing1.xml|xdr:oneCellAnchor>xdr:grpSp',
    'xl/drawings/drawing1.xml|xdr:oneCellAnchor>xdr:pic',
    'xl/drawings/drawing1.xml|a:xfrm@rot',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-043',
      title: 'Quarter-turned anchors',
      verify: `Verify: every object lies flat, ${ROWS} rows high from the row below its caption, and starts at column B.`,
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MODULE], ['E', MODULE]],
      gridLines: true,
    });
    OBJECTS.forEach(({ label }, i) => s.set(`B${captionRow(i)}`, label, { font: 'captionBold' }));
    // Excel fits a row with text and no stated height to that text.
    for (const row of [2, 4, ...OBJECTS.map((_, i) => captionRow(i))]) s.height(row, ROW_PT);
    s.after('<drawing r:id="rId1"/>');
    s.attach({
      parts: {
        'xl/drawings/drawing1.xml': DRAWING,
        'xl/drawings/_rels/drawing1.xml.rels': relationships([['rId1', 'image', '../media/image1.png']]),
        'xl/media/image1.png': PICTURE.bytes,
      },
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      overrides: { 'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml' },
      defaults: { png: 'image/png' },
    });
    return s.build();
  },
};
