import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { NOTES_STYLES, enRef, notesParts, notesSettings, notesXml } from '../lib/notes-parts.mjs';
import { p, r } from '../lib/wml.mjs';

// Endnotes at the end of a vertical section (tbRl) whose last page holds an
// upright table. The table takes no room in the direction of the lines'
// advance, so the text after it continues in the strips beside it and starts
// below its bottom edge (ECMA-376 §17.6.20 does not describe this). Word
// (#2510, one column) lays the endnote separator and the notes out the same
// way: they follow the last paragraph and wrap around the table. docx-074 has
// the footnotes of such a page.
const { span, LINE } = DOCX;
const CELL = span(1, 1);
const ROWS = 3;
const cell = (content) => `<w:tc><w:tcPr><w:tcW w:w="${CELL}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${2 * CELL}" w:type="dxa"/>`
  + `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders>`
  + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${CELL}"/><w:gridCol w:w="${CELL}"/></w:tblGrid>`
  + Array.from({ length: ROWS }, (_, i) => `<w:tr><w:trPr><w:trHeight w:val="${4 * LINE}" w:hRule="exact"/></w:trPr>`
    + cell(p('', r(`行 ${i + 1}、列 1。`) + (i === 0 ? enRef(1) : ''))) + cell(p('', r(`行 ${i + 1}、列 2。`))) + '</w:tr>').join('')
  + '</w:tbl>';
const NOTE = Array.from({ length: 4 }, (_, i) => `文末脚注の第 ${i + 1} 段落。`);
const notes = notesParts({
  footnotes: notesXml('footnote', []),
  endnotes: notesXml('endnote', [[1, NOTE]]),
});

export default {
  id: 'docx-150',
  slug: 'vertical-endnotes-around-table',
  format: 'docx',
  title: 'Endnotes beside a table in a vertical section',
  // A vertical section and an endnote area do not sit on the 60-line grid.
  offGrid: true,
  covers: [
    'word/document.xml|w:textDirection@w:val=tbRl',
    'word/document.xml|w:r>w:endnoteReference',
    'word/endnotes.xml|w:endnotes>w:endnote',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-150',
      title: 'Vertical endnotes',
      verify: [
        'Verify (page 2): the separator and the four paragraphs',
        'of the endnote follow the last sentence, below the',
        'table where it is in their way; nothing overlaps it.',
      ],
    }),
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl' },
    { kind: 'p', text: '表の前の段落。' },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', text: '表の後の段落。' },
  ], {
    styles: NOTES_STYLES,
    settings: notesSettings({ endnotes: true }),
    ...notes,
  }),
};
