import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';

// Tables with no rows (issue #2269): w:tbl holding w:tblPr and w:tblGrid but
// no w:tr. A table with no rows is not valid per the schema's usual reading
// (CT_Tbl wants at least one row) and Word may repair such a file, so this
// specimen may end up without an Office reference. The viewer must neither
// fail nor move content: each marker sits on the line directly below its
// caption, and the document stays one page.
//   A. one table in flow
//   B. one floating table (w:tblpPr)
//   C. two adjacent tables
const { colStart, span } = DOCX;
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });
const marker = (text) => ({ kind: 'p', lines: [`▲ ${text}`] });
const raw = (xml) => ({ kind: 'raw', height: 0, xml });
const W1 = span(1, 2);
const table = (floating) => '<w:tbl><w:tblPr>'
  + (floating ? `<w:tblpPr w:leftFromText="0" w:rightFromText="0" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="${colStart(3)}" w:tblpY="1"/>` : '')
  + `<w:tblW w:w="${W1}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="${W1}"/></w:tblGrid></w:tbl>`;

export default {
  id: 'docx-087',
  slug: 'tables-no-rows',
  format: 'docx',
  title: 'Tables with no rows',
  covers: [
    'word/document.xml|w:tbl>w:tblGrid',
    'word/document.xml|w:tblPr>w:tblpPr',
    'word/document.xml|w:tblPr>w:tblLayout',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-087',
      title: 'Tables with no rows',
      verify: [
        'Verify: each marker sits directly below its',
        'caption; the document is one page.',
      ],
    }),
    caption('A. One table with no rows, in flow', { at: DOCX.rowLine(2) }),
    raw(table(false)),
    marker('marker A'),
    caption('B. One floating table with no rows', { at: DOCX.rowLine(2) + 3 }),
    raw(table(true)),
    marker('marker B'),
    caption('C. Two adjacent tables with no rows', { at: DOCX.rowLine(2) + 6 }),
    raw(table(false)),
    raw(table(false)),
    marker('marker C'),
  ]),
};
