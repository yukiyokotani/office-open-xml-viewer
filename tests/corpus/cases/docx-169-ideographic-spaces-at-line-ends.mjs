import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Ideographic spaces (U+3000) at the end of a line, in table cells whose
// text area is exactly eight 10pt characters wide. No space starts a line
// or takes a line of its own, and none counts in the alignment.
//   A. A line filled to its last character, then a space: in one run, and
//      with the space in the next run.
//   B. One, two and five spaces at the end of a paragraph that fills its
//      line, each followed by a paragraph of text.
//   C. Right-aligned and centred text with two spaces behind it, beside the
//      same text without them.
//   D. A paragraph of twelve spaces, and an empty one.
const { colEnd, GUTTER } = DOCX;
const colW = colEnd(1);
const INSET = Math.round(GUTTER / 2);
const SIZE = 200;
const ROOM = 8 * SIZE;
const SPACE = '\u3000';
const FULL = '用紙の寸法は幅と';
const JA = `<w:rFonts w:hint="eastAsia" w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/><w:sz w:val="${SIZE / 10}"/>`;
const p = (runs, jc = 'left') => `<w:p><w:pPr><w:jc w:val="${jc}"/><w:rPr>${JA}</w:rPr></w:pPr>`
  + `${runs.map((text) => `<w:r><w:rPr>${JA}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`).join('')}</w:p>`;
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], before: 1, after: 1 });

const RULES = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((n) => `<w:${n} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const table = (cells) => ({
  kind: 'raw',
  xml: `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${RULES}<w:tblLayout w:type="fixed"/>`
    + `<w:tblCellMar><w:left w:w="${INSET}" w:type="dxa"/><w:right w:w="${colW - INSET - ROOM}" w:type="dxa"/></w:tblCellMar></w:tblPr>`
    + `<w:tblGrid>${cells.map(() => `<w:gridCol w:w="${colW}"/>`).join('')}</w:tblGrid><w:tr>`
    + cells.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="${colW}" w:type="dxa"/></w:tcPr>${cell}</w:tc>`).join('')
    + '</w:tr></w:tbl>',
});

export default {
  id: 'docx-169',
  slug: 'ideographic-spaces-at-line-ends',
  format: 'docx',
  title: 'Spaces at line ends',
  covers: [
    'word/document.xml|w:r>w:t',
    'word/document.xml|w:pPr>w:jc',
    'word/document.xml|w:tcPr>w:tcW',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-169',
      title: 'Spaces at line ends',
      verify: [
        'Verify: every cell has two lines, and no line starts with a',
        'full-width space. In C the text of both cells stands at the',
        'same place; in D the first line of each cell is blank.',
      ],
    }),
    caption('A. Space after a full line'),
    table([p([`${FULL}${SPACE}高さの順`]), p([FULL, `${SPACE}高さの順`])]),
    caption('B. One, two and five spaces at the end'),
    table([1, 2, 5].map((count) => p([FULL + SPACE.repeat(count)]) + p(['次の段落']))),
    caption('C. Right-aligned and centred'),
    table([SPACE.repeat(2), ''].map((tail) => p([`縦横比${tail}`], 'right') + p([`縦横比${tail}`], 'center'))),
    caption('D. Twelve spaces, and an empty paragraph'),
    table([p([SPACE.repeat(12)]) + p(['次の段落']), p([]) + p(['次の段落'])]),
  ]),
};
