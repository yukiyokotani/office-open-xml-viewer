import { DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { anchor, p, r } from '../lib/wml.mjs';

// A paragraph whose mark is vanished (w:rPr>w:vanish) and that holds only a
// floating rectangle (wp:anchor, wrapNone, 2 lines high, in columns 3-4).
// Word: the hidden paragraph takes no line height and the drawing anchors with
// the content that follows. One variant per page:
//   A. Page 1: hidden anchor paragraph, then a visible paragraph. The
//      rectangle stands beside the visible paragraph's first line.
//   B. Pages 2-3: a table row that may split across pages; the cell holds
//      numbered lines with a hidden anchor paragraph in the middle (B1) and
//      one just before the page foot (B2). Where the row splits is Word's
//      decision; compare the Office PDF for the page of B2's rectangle.
//   C. Pages 4-5: the page is filled to the last line but one, the hidden
//      anchor paragraph comes next, then a two-line visible paragraph that
//      moves to page 5 (automatic page break). Compare the Office PDF.
//   D. Page 5: two columns; text, hidden anchor paragraph, then a paragraph
//      that starts with <w:br w:type="column"/>. Word keeps the drawing in
//      column 1.
//   E. Pages 6-7: text, hidden anchor paragraph, then a paragraph with
//      w:pageBreakBefore. Word keeps the drawing on page 6.
// Issue #2325, fix deferred (#2325).
const { LINE, GUTTER, colStart, span, emu } = DOCX;
let nextId = 1;
const shape = (h) => anchor({
  id: nextId++, h: { from: h, offset: emu(colStart(3)) }, v: { from: 'paragraph', offset: 0 },
  cx: emu(span(3, 3)), cy: emu(2 * LINE),
});
// h: anchor origin; 'narrow' is the column origin with a half-column offset.
const hidden = (h = 'margin') => ({ kind: 'raw', height: 0, xml: p('<w:rPr><w:vanish/></w:rPr>', h === 'narrow' ? anchor({ id: nextId++, h: { from: 'column', offset: emu(colStart(2)) }, v: { from: 'paragraph', offset: 0 }, cx: emu(span(3, 3)), cy: emu(2 * LINE) }) : shape(h)) });
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], height: NaN, ...extra });
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const text = (s, cols = [1, 2]) => ({ kind: 'p', runs: [r(s)], cols });
const numbered = (from, to) => Array.from({ length: to - from + 1 }, (_, k) => `Line ${String(from + k).padStart(2, '0')} of 60`);

// B: a splittable row (no cantSplit, no height rule); lines 1-59 fit on page 2.
const cellLines = (from, to) => Array.from({ length: to - from + 1 }, (_, k) => p('', r(`Cell line ${String(from + k).padStart(2, '0')}`))).join('');
const TABLE = '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${span(1, 4)}" w:type="dxa"/><w:tblBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>`
  + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${span(1, 4)}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${span(1, 4)}" w:type="dxa"/></w:tcPr>`;

export default {
  id: 'docx-073',
  slug: 'hidden-anchor-paragraph',
  format: 'docx',
  title: 'Hidden anchor paragraph',
  covers: [
    'word/document.xml|w:pPr>w:rPr',
    'word/document.xml|w:rPr>w:vanish',
    'word/document.xml|wp:anchor>wp:wrapNone',
    'word/document.xml|wp:positionV@relativeFrom=paragraph',
    'word/document.xml|w:br@w:type=column',
    'word/document.xml|w:pPr>w:pageBreakBefore',
    'word/document.xml|w:pPr>w:keepLines',
    'word/document.xml|w:tbl>w:tr',
  ],
  parts: () => {
    nextId = 1;
    return docxPackage([
      ...header({
        id: 'docx-073',
        title: 'Hidden anchor paragraph',
        verify: [
          'Verify: each rectangle (columns 3-4) stands beside the',
          'content that follows its hidden paragraph; in D it',
          'stays in column 1, in E on page 6. Compare the PDF.',
        ],
      }),
      caption('A. Page 1: hidden anchor paragraph, then visible text', { at: DOCX.rowLine(2), before: 0 }),
      hidden(),
      { kind: 'p', lines: ['A visible paragraph follows the hidden one.', 'The rectangle stands beside its first line.'], cols: [1, 2] },
      { kind: 'section', type: 'nextPage' },
      caption('B. Pages 2-3: hidden anchor paragraphs inside a splittable row'),
      raw(TABLE + cellLines(1, 29) + hidden('column').xml + cellLines(30, 58) + hidden('column').xml + cellLines(59, 64) + '</w:tc></w:tr></w:tbl>'),
      text('B. After the table.'),
      { kind: 'section', type: 'nextPage' },
      caption('C. Pages 4-5: the hidden paragraph before an automatic page break'),
      { kind: 'p', lines: numbered(2, 59), cols: [1, 2] },
      hidden(),
      raw(p('<w:keepLines/>', r('C. This two-line paragraph does not fit on page 4')
        + '<w:r><w:br/></w:r>' + r('and moves to page 5 with its keepLines setting.'))),
      text('C. Last paragraph of this section.'),
      { kind: 'section', type: 'continuous', cols: { num: 2, space: GUTTER } },
      caption('D. Two columns: before a column break'),
      text('D. Column 1 text, then the hidden paragraph.', null),
      hidden('narrow'),
      raw(p('', '<w:r><w:br w:type="column"/></w:r>' + r('D. Column 2 starts here.'))),
      text('D. Column 2, second line.', null),
      { kind: 'section', type: 'nextPage' },
      caption('E. Pages 6-7: before pageBreakBefore'),
      text('E. Page 6 text, then the hidden paragraph.'),
      hidden(),
      raw(p('<w:pageBreakBefore/>', r('E. Page 7 starts here (pageBreakBefore).'))),
    ], { ns: [A_NS, WP_NS, WPS_NS, MC_NS] });
  },
};
