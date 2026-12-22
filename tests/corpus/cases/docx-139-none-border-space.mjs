import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// Paragraph borders without a line (w:pBdr edges w:val="none" and "nil",
// ECMA-376 §17.18.2) that carry a w:space (§17.3.4). The specification gives
// both values the same meaning and does not say what the space of either does.
// Word (#2655) keeps the space of a none edge above or below the paragraph, as
// for a visible border, and drops that of a nil edge. Here a space is 12 or
// 24 pt, one or two baselines, so every gap is a count of empty lines.
//   A. Top and bottom none, 12 pt: one line above and one below.
//   B. Two paragraphs with the borders of A form one group: no gap between.
//   C. The borders of A, then 24 pt: two groups, so both spaces apply.
//   D. Top only, then bottom only.
//   E. None without w:space, nil with 12 pt, left and right none with 12 pt:
//      no gap.
//   F. A style with 12 pt spaces cleared by a direct none edge without
//      w:space, and by nil: no gap.
//   G. The borders of A in a table cell, and at the top of page 2.
const edge = (name, val, space) => `<w:${name} w:val="${val}" w:sz="0"${space === undefined ? '' : ` w:space="${space}"`} w:color="auto"/>`;
const bdr = (...edges) => `<w:pBdr>${edges.join('')}</w:pBdr>`;
const both = (space) => bdr(edge('top', 'none', space), edge('bottom', 'none', space));
const ONE = DOCX.LINE / 20;
const TWO = 2 * ONE;

const raw = (pPr, text, height) => ({ kind: 'raw', height, xml: p(pPr, r(text)) });
const plain = (text = 'Plain paragraph.') => ({ kind: 'p', lines: [text] });
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, ...extra });
const STYLE = '<w:style w:type="paragraph" w:styleId="Spaced"><w:name w:val="Spaced"/><w:basedOn w:val="Normal"/>'
  + `<w:pPr>${both(ONE)}</w:pPr></w:style>`;
const styled = '<w:pStyle w:val="Spaced"/>';

const CELL = DOCX.span(1, 2);
const TABLE = '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${CELL}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right'].map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders>`
  + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${CELL}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${CELL}" w:type="dxa"/></w:tcPr>`
  + p(both(ONE), r('In a cell: none, 12 pt above and below.')) + p('', r('Second paragraph of the cell.')) + '</w:tc></w:tr></w:tbl>';

export default {
  id: 'docx-139',
  slug: 'none-border-space',
  format: 'docx',
  title: 'Space of borders without a line',
  covers: [
    'word/document.xml|w:pBdr>w:top',
    'word/document.xml|w:top@w:val=none',
    'word/document.xml|w:top@w:val=nil',
    'word/document.xml|w:top@w:space',
    'word/document.xml|w:bottom@w:val=none',
    'word/document.xml|w:left@w:val=none',
    'word/styles.xml|w:pPr>w:pBdr',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-139',
      title: 'Unpainted border space',
      verify: [
        'Verify: empty lines stand where A-D and G name a space',
        'and nowhere in E and F. In B none stands between the',
        'pair, in C three. No border is painted.',
      ],
    }),
    caption('A. none, 12 pt, top and bottom', { at: DOCX.rowLine(2), before: 0 }),
    plain(),
    raw(both(ONE), 'One line above and one below.', 3),
    plain(),
    caption('B. Two paragraphs with the borders of A'),
    plain(),
    raw(both(ONE), 'First of the group: one line above.', 2),
    raw(both(ONE), 'Second of the group: one line below.', 2),
    plain(),
    caption('C. The borders of A, then none, 24 pt'),
    plain(),
    raw(both(ONE), '12 pt: one line above and one below.', 3),
    raw(both(TWO), '24 pt: two lines above and two below.', 5),
    plain(),
    caption('D. Top only, 12 pt; bottom only, 12 pt'),
    plain(),
    raw(bdr(edge('top', 'none', ONE)), 'One line above.', 2),
    plain(),
    raw(bdr(edge('bottom', 'none', ONE)), 'One line below.', 2),
    plain(),
    caption('G. The borders of A in a table cell; page 2 starts with them'),
    { kind: 'raw', height: 5, xml: TABLE },
    {
      kind: 'raw',
      height: 3,
      pageBreakBefore: true,
      xml: p(`<w:pageBreakBefore/>${both(ONE)}`, r('Top of page 2: one line above and one below.')),
    },
    plain(),
    caption('E. none without w:space; nil, 12 pt; left and right none, 12 pt'),
    raw(both(), 'none without w:space.', 1),
    raw(bdr(edge('top', 'nil', ONE), edge('bottom', 'nil', ONE)), 'nil with a space of 12 pt.', 1),
    raw(bdr(edge('left', 'none', ONE), edge('right', 'none', ONE)), 'Left and right none with a space of 12 pt.', 1),
    plain(),
    caption('F. The style has the borders of A; direct edges clear them'),
    plain(),
    raw(styled, 'The style alone: one line above and one below.', 3),
    plain(),
    raw(styled + both(), 'Cleared by none without w:space.', 1),
    raw(styled + bdr(edge('top', 'nil'), edge('bottom', 'nil')), 'Cleared by nil.', 1),
    plain(),
  ], { styles: STYLE }),
};
