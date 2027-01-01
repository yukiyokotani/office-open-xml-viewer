import { COLOR, FONT, LANG, OUTLINED_INSET, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
// Every shape is anchored to cell corners (zero offsets): one module column
// wide and ROWS rows tall. A wedgeRectCallout's text rectangle is its whole
// frame (ECMA-376 presetShapeDefinitions), and its tail (below the frame,
// left of centre) shows where the flips and the rotation put the geometry.
const ROWS = 5;
// A caption row, one row for a flipV tail above the frame, the shape rows,
// then one row for a tail below it; four blocks fit the first 40 rows.
const BLOCK = 2 + ROWS + 1;
const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const run = (text, ea) => `<a:r><a:rPr lang="${ea ? LANG.eastAsia : LANG.latin}" sz="${XLSX.TYPE.text * 100}"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`
  + `<a:latin typeface="${FONT.latin}"/><a:ea typeface="${FONT.eastAsia}"/></a:rPr><a:t>${esc(text)}</a:t></a:r>`;
const PARAGRAPH = `<a:p>${run('AB 12 ', false)}${run('縦書き', true)}</a:p>`;
// Anchor t and left-aligned lines: a mirrored body would read backwards and
// land at the bottom or right of its frame.
const INSETS = ['lIns', 'tIns', 'rIns', 'bIns'].map((k) => `${k}="${OUTLINED_INSET}"`).join(' ');
const BODY = `${INSETS} anchor="t"`;
const VERTS = ['horz', 'vert', 'vert270', 'eaVert'];
// 30 degrees keeps the anchor the unrotated frame (Excel stores the turned
// bounds only from 45 degrees on).
const ROT_30 = 30 * 60000;
const TRANSFORMS = [
  { label: 'none', attrs: '' },
  { label: 'flipH', attrs: ' flipH="1"' },
  { label: 'flipV', attrs: ' flipV="1"' },
  { label: 'flipH flipV', attrs: ' flipH="1" flipV="1"' },
  { label: 'rot 30 flipH', attrs: ` rot="${ROT_30}" flipH="1"` },
];
// Shapes in columns B, D, F, H and J; C, E and G are gutters. The rotated
// shape in J reaches past its column, so I and K are half modules.
const COLS = [1, 3, 5, 7, 9];
const HALF = MODULE / 2;
// Row FIRST_ROW names the transforms; each block starts with a caption row
// (1-based), and its shapes start two rows below it (0-based row + 1).
const blockRow = (i) => FIRST_ROW + 1 + i * BLOCK;

let id = 1;
const shape = (vert, transform, col, row) => {
  id += 1;
  return '<xdr:twoCellAnchor editAs="twoCell">' + cell('from', col, row) + cell('to', col + 1, row + ROWS)
    + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${vert} ${transform.label} ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr>`
    + `<xdr:spPr><a:xfrm${transform.attrs}><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="wedgeRectCallout"><a:avLst/></a:prstGeom>`
    + `<a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln></xdr:spPr>`
    + `<xdr:txBody><a:bodyPr vert="${vert}" wrap="square" ${BODY}/><a:lstStyle/>${PARAGRAPH}</xdr:txBody></xdr:sp>`
    + '<xdr:clientData/></xdr:twoCellAnchor>';
};

export default {
  id: 'xlsx-030',
  slug: 'flipped-shape-text',
  format: 'xlsx',
  title: 'Flipped shape text',
  covers: [
    'xl/drawings/drawing1.xml|a:xfrm@flipH',
    'xl/drawings/drawing1.xml|a:xfrm@flipV',
    'xl/drawings/drawing1.xml|a:xfrm@rot',
    'xl/drawings/drawing1.xml|a:prstGeom@prst=wedgeRectCallout',
    'xl/drawings/drawing1.xml|a:bodyPr@vert=horz',
  ],
  parts() {
    id = 1;
    const s = sheet({
      id: 'xlsx-030',
      title: 'Flipped shape text',
      verify: 'Verify: callout tails flip with the shape; text stays readable, anchored top, flush left; insets 12 pt.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MARGIN_COL], ['D', MODULE], ['E', MARGIN_COL], ['F', MODULE],
        ['G', MARGIN_COL], ['H', MODULE], ['I', HALF], ['J', MODULE], ['K', HALF]],
      gridLines: true,
    });
    TRANSFORMS.forEach((transform, t) => s.set(`${'BDFHJ'[t]}${FIRST_ROW}`, transform.label, { font: 'captionBold' }));
    let shapes = '';
    VERTS.forEach((vert, v) => {
      const row = blockRow(v);
      s.set(`B${row}`, `vert="${vert}"`, { font: 'captionBold' });
      TRANSFORMS.forEach((transform, t) => { shapes += shape(vert, transform, COLS[t], row + 1); });
    });
    const drawing = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
      + `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${shapes}</xdr:wsDr>`;
    s.after('<drawing r:id="rId1"/>');
    s.attach({
      parts: { 'xl/drawings/drawing1.xml': drawing },
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      overrides: { 'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml' },
    });
    return s.build();
  },
};
