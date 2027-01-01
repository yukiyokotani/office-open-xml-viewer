import { COLOR, FONT, LANG, OUTLINED_INSET, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT, TITLE_ROW_PT, TYPE } = XLSX;
const EMU_PER_PT = 12700;
const FIRST = FIRST_ROW + 2;
// Boxes stand in three columns; `row` is the row (1-based) of the top edge.
const LEFT = 2 * ROW_PT * EMU_PER_PT;
const WIDTH = 144 * EMU_PER_PT;
const STEP = 156 * EMU_PER_PT;
const rowTop = (row) => ((row - 2) * ROW_PT + TITLE_ROW_PT) * EMU_PER_PT;

const SIDES = `lIns="${OUTLINED_INSET}" rIns="${OUTLINED_INSET}"`;
const rPr = (tag, size = TYPE.text) => `<a:${tag} lang="${LANG.latin}" sz="${size * 100}"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill><a:latin typeface="${FONT.latin}"/></a:${tag}>`;
const r = (text) => `<a:r>${rPr('rPr')}<a:t>${text}</a:t></a:r>`;
const br = (size) => `<a:br>${rPr('rPr', size)}</a:br>`;
const p = (content, pPr = '') => `<a:p>${pPr}${content}</a:p>`;
const lines = [1, 2, 3, 4, 5].map((n) => p(r(`Line ${n}`))).join('');

let id = 1;
const box = (col, row, rows, bodyPr, content) => {
  const [x, y, h] = [LEFT + col * STEP, rowTop(row), rows * ROW_PT * EMU_PER_PT];
  id += 1;
  return `<xdr:absoluteAnchor><xdr:pos x="${x}" y="${y}"/><xdr:ext cx="${WIDTH}" cy="${h}"/><xdr:sp macro="" textlink="">`
    + `<xdr:nvSpPr><xdr:cNvPr id="${id}" name="Box ${id - 1}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${WIDTH}" cy="${h}"/></a:xfrm>`
    + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln></xdr:spPr>`
    + `<xdr:txBody><a:bodyPr ${SIDES} ${bodyPr}/><a:lstStyle/>${content}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`;
};
const INSET = `tIns="${OUTLINED_INSET}" bIns="${OUTLINED_INSET}"`;

const ROWS = { overflow: FIRST, anchored: FIRST + 9, paragraphs: FIRST + 15 };
const drawing = () => {
  id = 1;
  const wide = p(r('One unwrapped line that is clearly wider than its box'), '<a:pPr algn="ctr"/>');
  const out = [
    box(0, ROWS.overflow, 3, `wrap="square" ${INSET}`, lines),
    box(1, ROWS.overflow, 3, `vertOverflow="clip" horzOverflow="clip" wrap="square" ${INSET}`, lines),
    box(2, ROWS.overflow, 3, `vertOverflow="ellipsis" wrap="square" ${INSET}`, lines),
    box(0, ROWS.anchored, 3, `vertOverflow="clip" horzOverflow="clip" wrap="square" ${INSET} anchor="b"`, lines),
    box(1, ROWS.anchored, 3, `vertOverflow="clip" horzOverflow="clip" wrap="none" ${INSET}`, wide),
    // One row is lower than the two insets together.
    box(2, ROWS.anchored, 1, `wrap="square" ${INSET}`, p(r('Between crossed insets'))),
    box(0, ROWS.paragraphs, 10, `wrap="square" ${INSET}`,
      p(r('Hanging: the first line starts at the edge, the others at the margin'), `<a:pPr marL="${24 * EMU_PER_PT}" indent="${-24 * EMU_PER_PT}"/>`)
      + p(r('Tab\tstops at the margin'), `<a:pPr marL="${48 * EMU_PER_PT}" indent="${-48 * EMU_PER_PT}"/>`)),
    box(1, ROWS.paragraphs, 10, `wrap="square" ${INSET}`,
      p(r('Justified words fill every line of the paragraph up to its margin, but not the last one'), '<a:pPr algn="just"/>')
      + p(r('שלום עולם'), '<a:pPr rtl="1"/>')),
    box(2, ROWS.paragraphs, 10, `wrap="square" ${INSET}`,
      p(`${r('Before')}${br(TYPE.text)}${br(3 * TYPE.text)}${r('after a tall break')}`)
      + p(rPr('endParaRPr', 2 * TYPE.text))
      + p(`<a:fld id="{8D1D2F3A-0000-4000-8000-000000000001}" type="TxLink">${rPr('rPr')}<a:pPr/><a:t>A field</a:t></a:fld>`)),
  ];
  return XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    + `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${out.join('')}</xdr:wsDr>`;
};

const PART = 'xl/drawings/drawing1.xml';
export default {
  id: 'xlsx-039',
  slug: 'shape-text',
  format: 'xlsx',
  title: 'Text of shapes',
  covers: [
    `${PART}|a:bodyPr@vertOverflow=clip`,
    `${PART}|a:bodyPr@vertOverflow=ellipsis`,
    `${PART}|a:bodyPr@horzOverflow=clip`,
    `${PART}|a:pPr@indent`,
    `${PART}|a:pPr@rtl`,
    `${PART}|a:pPr@algn=just`,
    `${PART}|a:p>a:fld`,
    `${PART}|a:br>a:rPr`,
    `${PART}|a:p>a:endParaRPr`,
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-039',
      title: 'Text of shapes',
      verify: 'Verify: clip and ellipsis show whole lines inside the box only; the first box spills.',
      cols: [['A', MARGIN_COL], ['B', MODULE], ['C', MODULE], ['D', MODULE], ['E', MODULE]],
    });
    s.after('<drawing r:id="rId1"/>');
    s.attach({
      parts: { [PART]: drawing() },
      sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml']],
      overrides: { [PART]: 'application/vnd.openxmlformats-officedocument.drawing+xml' },
    });
    return s.build();
  },
};
