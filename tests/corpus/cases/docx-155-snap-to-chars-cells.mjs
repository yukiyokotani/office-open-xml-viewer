import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';

// The character cells of w:docGrid w:type="snapToChars" (cells of the default
// size, 9 pt) where the width of the text is no whole number of cells. In
// compatibility mode 15 Word widens the cells until they fill it.
//   A. The live width.
//   B. Two columns.
//   C. A table cell of three grid columns.
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/>`;
const TEXT = '升目の幅は標準の文字の大きさで決まる。行の幅が升目の整数倍でないときは、余りをすべての升目に等しく分け、行の端まで文字を並べる。';
const spacing = '<w:spacing w:before="240" w:line="240" w:lineRule="auto"/>';
const para = (text) => `<w:p><w:pPr>${spacing}</w:pPr>${run(text, JA)}</w:p>`;
const raw = (xml) => ({ kind: 'raw', xml });
const label = (text) => raw(`<w:p><w:pPr>${spacing}</w:pPr>${run(text, '<w:b/><w:snapToGrid w:val="0"/><w:sz w:val="16"/>')}</w:p>`);
const GRID = '<w:docGrid w:type="snapToChars" w:linePitch="360"/>';
const CELL_W = DOCX.colEnd(3);
const table = raw(`<w:tbl><w:tblPr><w:tblW w:w="${CELL_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${CELL_W}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${CELL_W}" w:type="dxa"/></w:tcPr>${para(TEXT)}</w:tc></w:tr></w:tbl>`);

export default {
  id: 'docx-155',
  slug: 'snap-to-chars-cells',
  format: 'docx',
  title: 'Character cells',
  covers: [
    'word/document.xml|w:docGrid@w:type=snapToChars',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-155',
      title: 'Character cells',
      verify: [
        'Verify: every character stands in a cell of equal width, and',
        'the last cell of a full line ends at the edge of the text in',
        'A, of its column in B and of the table cell in C.',
      ],
    }),
    { kind: 'section', type: 'continuous', docGrid: GRID },
    label('A. The live width'),
    raw(para(TEXT.repeat(2))),
    { kind: 'p', lines: [' '] },
    { kind: 'section', type: 'continuous', docGrid: GRID, cols: { num: 2, space: DOCX.GUTTER } },
    label('B. Two columns'),
    raw(para(TEXT.repeat(4))),
    { kind: 'p', lines: [' '] },
    { kind: 'section', type: 'continuous', docGrid: GRID },
    label('C. A table cell'),
    table,
    raw(`<w:p><w:pPr>${spacing}</w:pPr></w:p>`),
  ]),
};
