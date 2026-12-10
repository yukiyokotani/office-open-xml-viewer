import { COLOR, FONT, LANG, OUTLINED_INSET, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
// Every shape is anchored to cell corners (zero offsets): one module column
// wide and ROWS rows tall, so its edges are column and row boundaries.
const ROWS = 12;
const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const run = (text, ea) => `<a:r><a:rPr lang="${ea ? LANG.eastAsia : LANG.latin}" sz="${XLSX.TYPE.text * 100}"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`
  + `<a:latin typeface="${FONT.latin}"/><a:ea typeface="${FONT.eastAsia}"/></a:rPr><a:t>${esc(text)}</a:t></a:r>`;
// Two paragraphs: Latin words, CJK and digits in one line, then CJK first.
const PARAGRAPHS = (algn) => {
  const pPr = algn ? `<a:pPr algn="${algn}"/>` : '';
  return `<a:p>${pPr}${run('Line 1 ', false)}${run('縦書き', true)}${run(' 2026', false)}</a:p>`
    + `<a:p>${pPr}${run('第二段落', true)}${run(' ABC', false)}</a:p>`;
};
// Row one: anchor t, left aligned. Row two: anchor b, right aligned. Both
// keep the outlined-shape insets (one 12 pt gutter on every side).
const INSETS = ['lIns', 'tIns', 'rIns', 'bIns'].map((k) => `${k}="${OUTLINED_INSET}"`).join(' ');
const TOP = `${INSETS} anchor="t"`;
const BOTTOM = `${INSETS} anchor="b"`;
const VERTS = ['vert', 'vert270', 'eaVert', 'mongolianVert'];
const TOP_ROW = FIRST_ROW; // 0-based index of the row under the captions
const SECOND_ROW = TOP_ROW + ROWS + 2;

let id = 1;
const shape = (vert, col, row, body, algn) => {
  id += 1;
  return '<xdr:twoCellAnchor editAs="twoCell">' + cell('from', col, row) + cell('to', col + 1, row + ROWS)
    + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${vert} ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr>`
    + '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    + `<a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln></xdr:spPr>`
    + `<xdr:txBody><a:bodyPr vert="${vert}" wrap="square" ${body}/><a:lstStyle/>${PARAGRAPHS(algn)}</xdr:txBody></xdr:sp>`
    + '<xdr:clientData/></xdr:twoCellAnchor>';
};
// Shapes in columns B, D, F and H; C, E and G are gutters.
const COLS = [1, 3, 5, 7];
const SHAPES = VERTS.map((vert, i) => shape(vert, COLS[i], TOP_ROW, TOP)).join('')
  + VERTS.map((vert, i) => shape(vert, COLS[i], SECOND_ROW, BOTTOM, 'r')).join('');
const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${SHAPES}</xdr:wsDr>`;

export default {
  id: 'xlsx-022',
  slug: 'vertical-shape-text',
  format: 'xlsx',
  title: 'Vertical shape text',
  covers: [
    'xl/drawings/drawing1.xml|a:bodyPr@vert=vert',
    'xl/drawings/drawing1.xml|a:bodyPr@vert=eaVert',
    'xl/drawings/drawing1.xml|a:bodyPr@vert=mongolianVert',
    'xl/drawings/drawing1.xml|a:bodyPr@anchor=b',
    'xl/drawings/drawing1.xml|a:pPr@algn=r',
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-022',
      title: 'Vertical shape text',
      verify: 'Verify: B, D, F, H hold vert, vert270, eaVert and mongolianVert bodies; row one anchor t, row two (b) anchor b, right aligned; insets 12 pt.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MARGIN_COL], ['D', MODULE], ['E', MARGIN_COL], ['F', MODULE], ['G', MARGIN_COL], ['H', MODULE]],
      gridLines: true,
    });
    VERTS.forEach((vert, i) => {
      const col = 'BDFH'[i];
      s.set(`${col}${FIRST_ROW}`, vert, { font: 'captionBold' });
      s.set(`${col}${SECOND_ROW}`, `${vert}, b`, { font: 'captionBold' });
    });
    s.after('<drawing r:id="rId1"/>');
    s.attach({
      parts: { 'xl/drawings/drawing1.xml': DRAWING },
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      overrides: { 'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml' },
    });
    return s.build();
  },
};
