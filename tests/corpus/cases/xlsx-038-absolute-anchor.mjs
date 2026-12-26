import { COLOR, FONT, LANG, OUTLINED_INSET, XLSX } from '../lib/grid.mjs';
import { relationships } from '../lib/opc.mjs';
import { gridPicture } from '../lib/png.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT, TITLE_ROW_PT } = XLSX;
const EMU_PER_PT = 12700;
const PICTURE = gridPicture({ cols: 2, rows: 1, field: 72, gutterX: 0, fieldH: 96, gutterY: 0, accent: [[1, 0]] });
// Every object is 8 rows (96 pt) high and 144 pt wide. Its top edge is the top
// edge of a row: rows are 12 pt, the title row 36 pt.
const ROWS = 8;
const WIDTH = 144 * EMU_PER_PT;
const HEIGHT = ROWS * ROW_PT * EMU_PER_PT;
const rowTop = (row) => ((row - 2) * ROW_PT + TITLE_ROW_PT) * EMU_PER_PT;
const LEFT = 2 * ROW_PT * EMU_PER_PT;
// Rows (1-based) whose top edge each object stands on.
const TOPS = [FIRST_ROW + 2, FIRST_ROW + 2 + ROWS + 2, FIRST_ROW + 2 + 2 * (ROWS + 2)];

const LINE = `<a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln>`;
const INSETS = ['lIns', 'tIns', 'rIns', 'bIns'].map((k) => `${k}="${OUTLINED_INSET}"`).join(' ');
const body = (text) => `<xdr:txBody><a:bodyPr wrap="square" ${INSETS}/><a:lstStyle/><a:p><a:r><a:rPr lang="${LANG.latin}" sz="${XLSX.TYPE.text * 100}">`
  + `<a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill><a:latin typeface="${FONT.latin}"/></a:rPr><a:t>${text}</a:t></a:r></a:p></xdr:txBody>`;
const sp = (id, name, text, off, ext) => `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr>`
  + `<xdr:spPr><a:xfrm><a:off x="${off[0]}" y="${off[1]}"/><a:ext cx="${ext[0]}" cy="${ext[1]}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${LINE}</xdr:spPr>${body(text)}</xdr:sp>`;
const anchor = (row, content) => `<xdr:absoluteAnchor><xdr:pos x="${LEFT}" y="${rowTop(row)}"/><xdr:ext cx="${WIDTH}" cy="${HEIGHT}"/>${content}<xdr:clientData/></xdr:absoluteAnchor>`;

const SHAPE = sp(2, 'Shape', `Shape: 96 pt high from the top of row ${TOPS[0]}`, [LEFT, rowTop(TOPS[0])], [WIDTH, HEIGHT]);
// Two halves of the group's box, side by side.
const GROUP = '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="3" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>'
  + `<a:off x="${LEFT}" y="${rowTop(TOPS[1])}"/><a:ext cx="${WIDTH}" cy="${HEIGHT}"/><a:chOff x="0" y="0"/><a:chExt cx="${WIDTH}" cy="${HEIGHT}"/></a:xfrm></xdr:grpSpPr>`
  + sp(4, 'Left half', 'Group, left', [0, 0], [WIDTH / 2, HEIGHT])
  + sp(5, 'Right half', 'Group, right', [WIDTH / 2, 0], [WIDTH / 2, HEIGHT]) + '</xdr:grpSp>';
const PIC = '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="6" name="Picture"/><xdr:cNvPicPr/></xdr:nvPicPr>'
  + '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm>'
  + `<a:off x="${LEFT}" y="${rowTop(TOPS[2])}"/><a:ext cx="${WIDTH}" cy="${HEIGHT}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;

const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
  + `${anchor(TOPS[0], SHAPE)}${anchor(TOPS[1], GROUP)}${anchor(TOPS[2], PIC)}</xdr:wsDr>`;

export default {
  id: 'xlsx-038',
  slug: 'absolute-anchor',
  format: 'xlsx',
  title: 'Absolute anchors',
  covers: [
    'xl/drawings/drawing1.xml|xdr:absoluteAnchor>xdr:pos',
    'xl/drawings/drawing1.xml|xdr:absoluteAnchor>xdr:sp',
    'xl/drawings/drawing1.xml|xdr:absoluteAnchor>xdr:grpSp',
    'xl/drawings/drawing1.xml|xdr:absoluteAnchor>xdr:pic',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-038',
      title: 'Absolute anchors',
      verify: `Verify: each object is ${ROWS} rows high, 24 pt from the left; tops at rows ${TOPS.join(', ')}.`,
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MODULE], ['E', MODULE]],
      gridLines: true,
    });
    ['shape', 'group', 'picture'].forEach((name, i) => s.set(`E${TOPS[i]}`, `${name}: row ${TOPS[i]}`, { font: 'captionBold' }));
    // Excel fits a row with text and no stated height to that text; the tops of
    // the rows are the subject here, so every such row states the grid height.
    for (const row of [2, 4, ...TOPS]) s.height(row, ROW_PT);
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
