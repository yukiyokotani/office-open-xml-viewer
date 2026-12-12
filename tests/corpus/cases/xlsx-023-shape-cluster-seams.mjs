import { COLOR, FONT, LANG, OUTLINED_INSET, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW } = XLSX;
// Each shape is anchored to cell corners (zero offsets): one module column
// wide and ROWS rows tall, so its edges are column and row boundaries.
const ROWS = 12;
const cell = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const run = (text, ea) => `<a:r><a:rPr lang="${ea ? LANG.eastAsia : LANG.latin}" sz="${XLSX.TYPE.text * 100}"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`
  + `<a:latin typeface="${FONT.latin}"/><a:ea typeface="${FONT.eastAsia}"/></a:rPr><a:t>${esc(text)}</a:t></a:r>`;
// One word longer than the shape is wide, so it wraps at grapheme clusters:
// the alphabet with U+0301 (combining acute) after every vowel. Then a kana
// line with U+3099 (combining voiced mark) after every base. In the split
// shape every combining mark opens a run of its own, identical in format.
const LATIN = 'abcdefghijklmnopqrstuvwxyz'.replace(/[aeiou]/gu, '$&́');
const KANA = 'かきくけこさしすせそたちつてと'.replace(/./gu, '$&゙');
const splitBeforeMarks = (text, ea) => text.split(/(?=[゙́])/u).map((part) => run(part, ea)).join('');
const PARAGRAPHS = {
  whole: `<a:p>${run(LATIN, false)}</a:p><a:p>${run(KANA, true)}</a:p>`,
  split: `<a:p>${splitBeforeMarks(LATIN, false)}</a:p><a:p>${splitBeforeMarks(KANA, true)}</a:p>`,
};
const INSETS = ['lIns', 'tIns', 'rIns', 'bIns'].map((k) => `${k}="${OUTLINED_INSET}"`).join(' ');

let id = 1;
const shape = (name, col) => {
  id += 1;
  return '<xdr:twoCellAnchor editAs="twoCell">' + cell('from', col, FIRST_ROW) + cell('to', col + 1, FIRST_ROW + ROWS)
    + `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name} ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr>`
    + '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    + `<a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln></xdr:spPr>`
    + `<xdr:txBody><a:bodyPr wrap="square" ${INSETS} anchor="t"/><a:lstStyle/>${PARAGRAPHS[name]}</xdr:txBody></xdr:sp>`
    + '<xdr:clientData/></xdr:twoCellAnchor>';
};
const DRAWING = XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
  + `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${shape('whole', 1)}${shape('split', 3)}</xdr:wsDr>`;

export default {
  id: 'xlsx-023',
  slug: 'shape-cluster-seams',
  format: 'xlsx',
  title: 'Marks split over runs',
  covers: [
    'xl/drawings/drawing1.xml|a:p>a:r',
    'xl/drawings/drawing1.xml|a:bodyPr@wrap=square',
  ],
  parts() {
    id = 1;
    const s = sheet({
      id: 'xlsx-023',
      title: 'Marks split over runs',
      verify: 'Verify: both shapes wrap alike; no accent or voiced mark starts a line apart from its letter.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MARGIN_COL], ['D', MODULE]],
      gridLines: true,
    });
    s.set(`B${FIRST_ROW}`, 'One run', { font: 'captionBold' });
    s.set(`D${FIRST_ROW}`, 'Mark per run', { font: 'captionBold' });
    s.after('<drawing r:id="rId1"/>');
    s.attach({
      parts: { 'xl/drawings/drawing1.xml': DRAWING },
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      overrides: { 'xl/drawings/drawing1.xml': 'application/vnd.openxmlformats-officedocument.drawing+xml' },
    });
    return s.build();
  },
};
