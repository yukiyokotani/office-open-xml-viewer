import { COLOR, FONT, LANG, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
// Text in the rectangle a preset states for it (ECMA-376 §20.1.9.22 a:rect in
// presetShapeDefinitions), not in the box of the shape. Every shape is
// anchored to cell corners: one module wide and ROWS rows tall, insets 0.
const ROWS = 6;
const PRESETS = ['ellipse', 'triangle', 'rtTriangle', 'rightArrow', 'diamond'];
const COLS = [1, 3, 5, 7, 9];
const TRANSFORMS = [
  { label: 'none', attrs: '' },
  { label: 'flipH', attrs: ' flipH="1"' },
  { label: 'flipV', attrs: ' flipV="1"' },
  { label: 'flipH flipV', attrs: ' flipH="1" flipV="1"' },
];
const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const PARAGRAPH = `<a:p><a:r><a:rPr lang="${LANG.latin}" sz="${XLSX.TYPE.text * 100}"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`
  + `<a:latin typeface="${FONT.latin}"/></a:rPr><a:t>${esc('AB 12')}</a:t></a:r></a:p>`;

let id = 1;
const shape = (prst, transform, col, row) => {
  id += 1;
  return '<xdr:twoCellAnchor editAs="twoCell">' + cell('from', col, row) + cell('to', col + 1, row + ROWS)
    + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${prst} ${transform.label}"/><xdr:cNvSpPr/></xdr:nvSpPr>`
    + `<xdr:spPr><a:xfrm${transform.attrs}><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`
    + `<a:solidFill><a:srgbClr val="${COLOR.accent}"/></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>`
    + `<xdr:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"/><a:lstStyle/>${PARAGRAPH}</xdr:txBody></xdr:sp>`
    + '<xdr:clientData/></xdr:twoCellAnchor>';
};

export default {
  id: 'xlsx-036',
  slug: 'shape-text-rectangles',
  format: 'xlsx',
  title: 'Text rectangles of shapes',
  covers: [
    'xl/drawings/drawing1.xml|a:prstGeom@prst=ellipse',
    'xl/drawings/drawing1.xml|a:prstGeom@prst=triangle',
    'xl/drawings/drawing1.xml|a:prstGeom@prst=rtTriangle',
    'xl/drawings/drawing1.xml|a:prstGeom@prst=rightArrow',
    'xl/drawings/drawing1.xml|a:prstGeom@prst=diamond',
    'xl/drawings/drawing1.xml|a:xfrm@flipH',
    'xl/drawings/drawing1.xml|a:xfrm@flipV',
  ],
  parts() {
    id = 1;
    const s = sheet({
      id: 'xlsx-036',
      title: 'Text rectangles of shapes',
      verify: 'Verify: every text starts on its shape, flipped or not; insets 0, top, flush left.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MARGIN_COL], ['D', MODULE], ['E', MARGIN_COL], ['F', MODULE],
        ['G', MARGIN_COL], ['H', MODULE], ['I', MARGIN_COL], ['J', MODULE]],
      gridLines: true,
    });
    PRESETS.forEach((prst, p) => s.set(`${'BDFHJ'[p]}${FIRST_ROW}`, prst, { font: 'captionBold' }));
    let shapes = '';
    TRANSFORMS.forEach((transform, t) => {
      // A caption row, the shape rows and one empty row.
      const row = FIRST_ROW + 1 + t * (ROWS + 2);
      s.set(`B${row}`, transform.label, { font: 'captionBold' });
      PRESETS.forEach((prst, p) => { shapes += shape(prst, transform, COLS[p], row); });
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
