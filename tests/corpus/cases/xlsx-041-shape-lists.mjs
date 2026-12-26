import { COLOR, FONT, LANG, OUTLINED_INSET, XLSX } from '../lib/grid.mjs';
import { sheet } from '../lib/xlsx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

const { MARGIN_COL, MODULE, FIRST_ROW, ROW_PT, TITLE_ROW_PT, TYPE } = XLSX;
const EMU_PER_PT = 12700;
// Boxes stand in three columns; `row` is the row (1-based) of the top edge.
const LEFT = 2 * ROW_PT * EMU_PER_PT;
const WIDTH = 144 * EMU_PER_PT;
const STEP = 156 * EMU_PER_PT;
const HANG = 2 * ROW_PT * EMU_PER_PT;
const rowTop = (row) => ((row - 2) * ROW_PT + TITLE_ROW_PT) * EMU_PER_PT;

const fill = (color) => `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
const r = (text, color = COLOR.ink) => `<a:r><a:rPr lang="${LANG.latin}" sz="${TYPE.text * 100}">${fill(color)}<a:latin typeface="${FONT.latin}"/></a:rPr><a:t>${text}</a:t></a:r>`;
const CHAR = '<a:buChar char="•"/>';
const auto = (type = 'arabicPeriod', start = 0) => `<a:buAutoNum type="${type}"${start ? ` startAt="${start}"` : ''}/>`;
const item = (content, marker, level = 0, attrs = '') =>
  `<a:p><a:pPr marL="${(level + 1) * HANG}" indent="${-HANG}"${level ? ` lvl="${level}"` : ''}${attrs}>${marker}</a:pPr>${content}</a:p>`;
const plain = (content, attrs = '') => `<a:p>${attrs && `<a:pPr ${attrs}/>`}${content}</a:p>`;

let id = 1;
const box = (col, row, rows, content, lstStyle = '<a:lstStyle/>') => {
  const [x, y, h] = [LEFT + col * STEP, rowTop(row), rows * ROW_PT * EMU_PER_PT];
  id += 1;
  return `<xdr:absoluteAnchor><xdr:pos x="${x}" y="${y}"/><xdr:ext cx="${WIDTH}" cy="${h}"/><xdr:sp macro="" textlink="">`
    + `<xdr:nvSpPr><xdr:cNvPr id="${id}" name="Box ${id - 1}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${WIDTH}" cy="${h}"/></a:xfrm>`
    + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700">${fill(COLOR.ink)}</a:ln></xdr:spPr>`
    + `<xdr:txBody><a:bodyPr wrap="square" lIns="${OUTLINED_INSET}" tIns="${OUTLINED_INSET}" rIns="${OUTLINED_INSET}" bIns="${OUTLINED_INSET}"/>${lstStyle}${content}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`;
};

const ROWS = { upper: FIRST_ROW + 2, lower: FIRST_ROW + 15 };
const drawing = () => {
  id = 1;
  const out = [
    box(0, ROWS.upper, 12, item(r('A bullet; the second line starts at the margin'), CHAR)
      + item(r('Colour of the run', COLOR.accent), CHAR)
      + item(r('Own colour'), `<a:buClr><a:srgbClr val="${COLOR.accent}"/></a:buClr>${CHAR}`)
      + item(r('Half as large again'), `<a:buSzPct val="150000"/>${CHAR}`)
      + item(r('Of 6 pt'), `<a:buSzPts val="600"/>${CHAR}`)
      + item(r('Own font'), `<a:buFont typeface="${FONT.latin}"/><a:buChar char="–"/>`)),
    box(1, ROWS.upper, 12, item(r('One'), auto()) + item('', auto()) + item(r('Two'), auto())
      + item(r('Level 2, a'), auto('alphaLcParenR'), 1) + item(r('Level 2, b'), auto('alphaLcParenR'), 1)
      + item(r('Three'), auto()) + plain(r('Plain')) + item(r('One again'), auto())),
    box(2, ROWS.upper, 12, item(r('Four'), auto('romanUcPeriod', 4)) + item(r('Five'), auto('romanUcPeriod', 4))
      + item(r('Another scheme'), auto('alphaUcPeriod')) + item(r('Wide number'), auto('arabicPeriod', 30000))),
    box(0, ROWS.lower, 6, plain(r('Marker of the list style')) + plain(r('Its level 2'), 'lvl="1"')
      + `<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr>${r('No marker')}</a:p>`,
    `<a:lstStyle><a:lvl1pPr marL="${HANG}" indent="${-HANG}">${CHAR}</a:lvl1pPr><a:lvl2pPr marL="${2 * HANG}" indent="${-HANG}">${auto()}</a:lvl2pPr></a:lstStyle>`),
    box(1, ROWS.lower, 6, item(r('שלום עולם'), CHAR, 0, ' algn="r" rtl="1"') + item(r('שלום עולם'), auto(), 0, ' algn="r" rtl="1"')
      + plain(r('שלום 12 abc'), 'algn="r" rtl="1"')),
  ];
  return XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    + `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${out.join('')}</xdr:wsDr>`;
};

const PART = 'xl/drawings/drawing1.xml';
export default {
  id: 'xlsx-041',
  slug: 'shape-lists',
  format: 'xlsx',
  title: 'Lists in shapes',
  covers: [
    `${PART}|a:pPr>a:buChar`,
    `${PART}|a:pPr>a:buAutoNum`,
    `${PART}|a:pPr>a:buClr`,
    `${PART}|a:pPr>a:buSzPct`,
    `${PART}|a:pPr>a:buSzPts`,
    `${PART}|a:pPr>a:buFont`,
    `${PART}|a:pPr>a:buNone`,
    `${PART}|a:lstStyle>a:lvl2pPr`,
  ],
  parts() {
    const s = sheet({
      id: 'xlsx-041',
      title: 'Lists in shapes',
      verify: 'Verify: each number is the one its text names; an empty paragraph has none.',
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
