import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { A_NS, MC_NS, WP_NS, WPS_NS, wpsShape } from '../lib/drawing.mjs';
import { p, r } from '../lib/wml.mjs';

// The side edges of a paragraph box: w:pBdr (ECMA-376 §17.3.1.24) with w:shd
// (§17.3.1.31). Word ends the box 1.5 pt outside the text plus w:space.
//   A. In cells of a table, by the side margins of the cells and w:space:
//      the cell cuts the fill and the borders at its edges, so a side border
//      that lies outside is not seen.
//   B. A left border alone: the fill leaves out its w:space. A right border
//      alone: the fill reaches it.
//   C. A frame without borders (w:framePr): the fill has the frame's width.
//   D. Lines beside a floating shape: the fill stops 1.5 pt past each line.
const CELL = DOCX.span(1, 1);
const FILL = '<w:shd w:val="clear" w:color="auto" w:fill="FFE699"/>';
const edges = (names, sz, space) => `<w:pBdr>${names.map((name) =>
  `<w:${name} w:val="single" w:sz="${sz}" w:space="${space}" w:color="C00000"/>`).join('')}</w:pBdr>`;
const FOUR = ['top', 'left', 'bottom', 'right'];
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const caption = (text) => raw(p('<w:keepNext/><w:spacing w:before="200" w:after="80"/>', r(text, '<w:b/>')));

const RULES = [...FOUR, 'insideH', 'insideV'].map((side) =>
  `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join('');
const cell = (margin, sz, space) => `<w:tc><w:tcPr><w:tcW w:w="${CELL}" w:type="dxa"/><w:tcMar>`
  + `<w:left w:w="${margin}" w:type="dxa"/><w:right w:w="${margin}" w:type="dxa"/></w:tcMar></w:tcPr>`
  + p(edges(FOUR, sz, space) + FILL, r(`${margin / 20} pt, space ${space}`)) + '</w:tc>';
const row = (margin) => `<w:tr>${[[4, 1], [4, 4], [24, 1], [24, 4]].map(([sz, space]) => cell(margin, sz, space)).join('')}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${4 * CELL}" w:type="dxa"/><w:tblBorders>${RULES}</w:tblBorders>`
  + `<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${CELL}"/>`.repeat(4)}</w:tblGrid>`
  + [0, 60, 108, 200].map(row).join('') + '</w:tbl>';

const EMU = 12700;
const FLOAT = wpsShape({
  id: 166, h: { from: 'margin', align: 'right' }, y: 0, cx: 100 * EMU, cy: 20 * EMU, fill: '4472C4',
  wrap: '<wp:wrapSquare wrapText="bothSides"/>', dist: [0, 0, 9 * EMU, 9 * EMU],
});
const WORDS = 'The fill of these lines ends beside the bar and past the text area below it. '.repeat(4).trim();

export default {
  id: 'docx-166',
  slug: 'paragraph-box-sides',
  format: 'docx',
  title: 'Side edges of a paragraph box',
  covers: [
    'word/document.xml|w:pBdr>w:left',
    'word/document.xml|w:pBdr>w:right',
    'word/document.xml|w:left@w:space',
    'word/document.xml|w:tcPr>w:tcMar',
    'word/document.xml|w:pPr>w:shd',
    'word/document.xml|w:pPr>w:framePr',
    'word/document.xml|wp:anchor>wp:wrapSquare',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-166',
      title: 'Side edges of paragraph boxes',
      verify: [
        'Verify: in A no side rule in row 1, nor at space 4 in',
        'rows 2 and 3; every fill and rule ends at its cell.',
        'In B only the left rule stands clear of its fill.',
      ],
    }),
    caption('A. Cell margins of 0, 3, 5.4 and 10 pt'),
    raw(TABLE),
    caption('B. A left border alone, a right border alone'),
    raw(p(edges(['left'], 8, 4) + FILL, r('Left border, space 4.'))),
    raw(p('', '')),
    raw(p(edges(['right'], 8, 4) + FILL, r('Right border, space 4.'))),
    caption('C. A frame without borders'),
    raw(p(`<w:framePr w:w="3000" w:wrap="notBeside" w:vAnchor="text" w:hAnchor="margin" w:y="1"/>${FILL}`, r('Frame of 150 pt.'))),
    caption('D. Lines beside a floating shape'),
    raw(p(FILL, FLOAT + r(WORDS))),
  ], { ns: [WP_NS, WPS_NS, MC_NS, A_NS] }),
};
