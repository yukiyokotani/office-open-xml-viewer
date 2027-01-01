import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header, run } from '../lib/docx.mjs';
import { p } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Tables in compatibility mode 14.
//   A. Where positioned tables stand (w:tblpPr, ECMA-376 §17.4.57). Word sets
//      the text of the first cell, not the edge of the table, at the position.
//      The cell margins and indents differ from case to case, so the place
//      tells which of them counts.
//   B. Empty paragraphs beside a positioned table, in a gap at its left. The
//      table is four lines tall, the marks three. Marks beside the table let
//      the text start in the gap beside its last line, marks below it put the
//      text three lines under it.
//   C. Rows at the foot of a page, with and without w:tblHeader. Four lines
//      tell a header row that never breaks from one with widow control.
const { GUTTER, LINE, LINES, LIVE_W, colStart, lineTop, rowLine, span } = DOCX;
const HALF = Math.floor(GUTTER / 2);
const SETTINGS = `${XML_DECL}<w:settings ${W}><w:compat>`
  + '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>'
  + '</w:compat></w:settings>';
const rules = (names) => `<w:tblBorders>${names.map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders>`;
const BOX = rules(['top', 'left', 'bottom', 'right']);

const table = ({ pos, width, ind, margin = 0, borders = BOX, rows }) => `<w:tbl><w:tblPr>${pos ? `<w:tblpPr ${pos}/>` : ''}`
  + `<w:tblW w:w="${width}" w:type="dxa"/>${ind === undefined ? '' : `<w:tblInd w:w="${ind}" w:type="dxa"/>`}${borders}<w:tblLayout w:type="fixed"/>`
  + `<w:tblCellMar><w:left w:w="${margin}" w:type="dxa"/><w:right w:w="${margin}" w:type="dxa"/></w:tblCellMar></w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>${rows.map(({ trPr = '', lines }) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
    + `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>`
    + `${p('', lines.map((text) => run(text)).join('<w:r><w:br/></w:r>'))}</w:tc></w:tr>`).join('')}</w:tbl>`;
const EXACT = `<w:trHeight w:val="${LINE}" w:hRule="exact"/>`;
const small = (text, pPr = '') => p(`<w:pStyle w:val="Caption"/>${pPr}`, run(text));
const caption = (text, extra) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });

// A. One case every four lines. The caption of a table in the text stands
// under it, that of a positioned table beside it.
const STEP = 4;
const FIRST = rowLine(2) + 2;
const placed = [
  { text: '1. In the text. Margins 5 mm, no indent given', flow: true, margin: GUTTER },
  { text: '2. In the text. Margins 5 mm, indent 0', flow: true, margin: GUTTER, ind: 0 },
  { text: '3. On the left. Margins 5 mm, no indent given', spec: 'left', margin: GUTTER },
  { text: '4. On the left. Margins 5 mm, indent 0', spec: 'left', margin: GUTTER, ind: 0 },
  { text: '5. On the left. Margins 10 mm', spec: 'left', margin: 2 * GUTTER },
  { text: '6. On the left. Margins 0', spec: 'left', margin: 0 },
  { text: '7. On the left. Margins 5 mm, indent 5 mm', spec: 'left', margin: GUTTER, ind: GUTTER },
  { text: '8. On the left. Margins 5 mm, indent 10 mm', spec: 'left', margin: GUTTER, ind: 2 * GUTTER },
  { text: '9. At column 2. Margins 5 mm', x: colStart(2), margin: GUTTER },
  { text: '10. On the right. Margins 5 mm', spec: 'right', margin: GUTTER },
  { text: '11. Centred. Margins 5 mm', spec: 'center', margin: GUTTER },
].map(({ text, flow, spec, x, margin, ind }, index, all) => {
  const pos = flow ? '' : `w:vertAnchor="margin" w:horzAnchor="margin" ${spec ? `w:tblpXSpec="${spec}"` : `w:tblpX="${x}"`} w:tblpY="${lineTop(FIRST + index * STEP)}"`;
  const xml = table({ pos, width: span(1, 1), ind, margin, rows: [{ trPr: EXACT, lines: ['Cell text'] }] });
  if (flow) return xml + small(text, `<w:spacing w:after="${(STEP - 2) * LINE}"/><w:ind w:left="${colStart(3)}"/>`);
  const before = all[index - 1].flow ? 0 : STEP - 1;
  const side = spec === 'right' || spec === 'center' ? '' : `<w:ind w:left="${colStart(3)}"/>`;
  return xml + small(text, `<w:spacing w:before="${before * LINE}"/>${side}`);
}).join('');

// B. The table starts one line below its caption. It is as wide as the text and
// passes the right margin by the gap, so only the left side has room.
const beside = [
  ['1. Gap 7.5 mm, marks without indent', GUTTER + HALF, 0],
  ['2. Gap 7.5 mm, marks indented by 5 mm', GUTTER + HALF, GUTTER],
  ['3. Gap 7.5 mm, marks indented by 37.5 mm', GUTTER + HALF, span(1, 1)],
  ['4. Gap 2.5 mm, marks without indent', HALF, 0],
].map(([text, gap, indent]) => table({
  pos: `w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="${gap}" w:tblpY="${LINE}"`,
  width: LIVE_W,
  rows: [1, 2, 3, 4].map((n) => ({ trPr: EXACT, lines: [`Table line ${n}`] })),
}) + small(text)
  + p(indent ? `<w:ind w:left="${indent}"/>` : '').repeat(3)
  + p(`<w:spacing w:after="${3 * LINE}"/>`, run('Paragraph after three empty ones.'))).join('');

// C. `room` lines are left on the page above the row.
const foot = ({ text, room, count, isHeader }) => small(text, `<w:pageBreakBefore/><w:spacing w:after="${(LINES - 1 - room) * LINE}"/>`)
  + table({
    width: span(1, 2),
    borders: rules(['left']),
    rows: [
      { trPr: isHeader ? '<w:tblHeader/>' : '', lines: Array.from({ length: count }, (_, i) => `Row 1, line ${i + 1} of ${count}`) },
      { lines: ['Row 2'] },
    ],
  }) + p('', run('The text after the table.'));

export default {
  id: 'docx-177',
  slug: 'positioned-tables-mode-14',
  format: 'docx',
  title: 'Tables in compatibility mode 14',
  covers: [
    'word/document.xml|w:tblPr>w:tblpPr',
    'word/document.xml|w:tblpPr@w:tblpXSpec=left',
    'word/document.xml|w:tblpPr@w:tblpXSpec=right',
    'word/document.xml|w:tblpPr@w:tblpXSpec=center',
    'word/document.xml|w:tblPr>w:tblInd',
    'word/document.xml|w:trPr>w:tblHeader',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-177',
      title: 'Tables in mode 14',
      verify: [
        'Verify: A cell text at the margin in 2 to 6; B the',
        'text beside the table in 1 to 3; C a line alone at',
        'the foot or top of a page, not in header rows.',
      ],
    }),
    caption('A. Where positioned tables stand', { at: rowLine(2) }),
    { kind: 'raw', at: FIRST, xml: placed + small('B. Empty paragraphs beside a positioned table', '<w:pageBreakBefore/>') + beside
      + foot({ text: 'C1. Row of three lines, room for two', room: 2, count: 3 })
      + foot({ text: 'C2. Row of two lines, room for one', room: 1, count: 2 })
      + foot({ text: 'C3. Header row of two lines, room for one', room: 1, count: 2, isHeader: true })
      + foot({ text: 'C4. Header row of four lines, room for two', room: 2, count: 4, isHeader: true }) },
  ], { parts: { 'word/settings.xml': SETTINGS } }),
};
