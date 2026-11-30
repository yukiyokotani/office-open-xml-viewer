import { DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { anchor, p, r, spacing } from '../lib/wml.mjs';

// A float anchored in a table cell that is taller than the page (issue #2302).
// The anchor has layoutInCell="1", wrapSquare, paragraph-relative position 0,
// and the cell is vertically bottom-aligned (w:vAlign bottom).
//   A. Control: a 10 line float in a bottom-aligned cell; it fits the page.
//   B. A float 66 lines tall (a page band is 60 lines): the table must lay out
//      with no error, the float clipped to the cell or the page.
const { emu, LINE, span } = DOCX;
const BORDERS = '<w:tblBorders>'
  + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')
  + '</w:tblBorders>';
const MAR0 = '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>';
const W1 = span(1, 2);
const W2 = span(3, 4);
const line = (text) => p(spacing(LINE, 'exact'), r(text));
let nextId = 1;
const cell = (lines) => {
  const float = anchor({
    id: nextId++, h: { from: 'column', offset: 0 }, v: { from: 'paragraph', offset: 0 },
    cx: emu(span(3, 3)), cy: emu(lines * LINE), wrap: '<wp:wrapSquare wrapText="bothSides"/>', layoutInCell: true,
  });
  return `<w:tc><w:tcPr><w:tcW w:w="${W2}" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>${p(spacing(LINE, 'exact'), float + r('Anchor paragraph in the cell'))}</w:tc>`;
};
const table = (name, lines) => '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${W1 + W2}" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${MAR0}</w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="${W1}"/><w:gridCol w:w="${W2}"/></w:tblGrid>`
  + `<w:tr><w:tc><w:tcPr><w:tcW w:w="${W1}" w:type="dxa"/></w:tcPr>${line(`${name}: cell with text`)}</w:tc>${cell(lines)}</w:tr></w:tbl>`;
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });

export default {
  id: 'docx-085',
  slug: 'cell-float-taller-than-page',
  format: 'docx',
  title: 'Cell float taller than the page',
  covers: [
    'word/document.xml|wp:anchor@layoutInCell',
    'word/document.xml|wp:anchor>wp:wrapSquare',
    'word/document.xml|w:tcPr>w:vAlign',
    'word/document.xml|w:vAlign@w:val=bottom',
    'word/document.xml|wp:positionV@relativeFrom=paragraph',
  ],
  parts: () => {
    nextId = 1;
    return docxPackage([
      ...header({
        id: 'docx-085',
        title: 'Cell float taller than page',
        verify: [
          'Verify: A shows a 10 line box; B lays out',
          'without error, the 66 line box clipped to',
          'its cell or the page.',
        ],
      }),
      caption('A. 10 line float in a bottom-aligned cell', { at: DOCX.rowLine(2) }),
      raw(table('A', 10)),
      { kind: 'p', text: 'After table A.' },
      caption('B. 66 line float in a bottom-aligned cell', { pageBreakBefore: true }),
      raw(table('B', 66)),
      { kind: 'p', text: 'After table B.' },
    ], { ns: [R_NS, WP_NS, A_NS, WPS_NS, MC_NS] });
  },
};
