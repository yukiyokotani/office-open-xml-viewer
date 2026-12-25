import { DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { WML, docxPackage, header, run } from '../lib/docx.mjs';
import { anchor, inlineShape, p } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Mode 15.
//   A. A style separator: the mark of the first paragraph has w:specVanish
//      (ECMA-376 §17.3.2.36) and the next paragraph continues its line. The
//      two paragraphs differ in one property family per case, each value
//      being its own number of lines or its own column, so the page tells
//      which paragraph gave it.
//        1 space before, line height, space after    2 indent, tab stop
//        3 alignment                                 4 borders
//      5 holds three headings with two separators. In 6 the second paragraph
//      has a number of its own, which is not shown; the item after it tells
//      whether it counts.
//   B. A list whose definition only names a numbering style (w:numStyleLink,
//      §17.9.21) beside one that uses the definition of the style. The last
//      item belongs to the first list: 3 with separate counters, 5 with
//      shared ones.
//   C. A rectangle anchored after the page break that ends its paragraph.
//      Every rectangle has a column of its own; two controls have text or an
//      inline shape after the break.
const { GUTTER, LINE, colStart, colEnd, emu, lineTop, rowLine, span } = DOCX;
const spacing = (before, line, after) => `<w:spacing w:before="${before * LINE}" w:after="${after * LINE}" w:line="${line * LINE}" w:lineRule="exact"/>`;
const tab = (pos) => `<w:tabs><w:tab w:val="left" w:pos="${pos}"/></w:tabs>`;
const indent = (left) => `<w:ind w:left="${left}"/>`;
const rule = (side) => `<w:pBdr><w:${side} w:val="single" w:sz="8" w:space="0" w:color="000000"/></w:pBdr>`;
const SEPARATOR = '<w:rPr><w:vanish/><w:specVanish/></w:rPr>';
const OUTLINE = '<w:outlineLvl w:val="0"/>';
const heading = (text, pPr = '') => p(pPr + OUTLINE + SEPARATOR, run(text, '<w:b/>'));
const joined = (first, second, content) => heading('Heading.', first) + p(second, content);

const level = (lvlText) => '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
  + `<w:lvlText w:val="${lvlText}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${GUTTER}" w:hanging="${GUTTER}"/></w:pPr></w:lvl>`;
const NUMBERING = XML_DECL
  + '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
  + `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/><w:styleLink w:val="Clauses"/>${level('%1)')}</w:abstractNum>`
  + '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/><w:numStyleLink w:val="Clauses"/></w:abstractNum>'
  + `<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="singleLevel"/>${level('(%1)')}</w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
  + '<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>';
const STYLES = '<w:style w:type="numbering" w:styleId="Clauses"><w:name w:val="Clauses"/>'
  + '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>';
const number = (numId) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`;
const item = (numId, text) => ({ kind: 'p', lines: [text], numPr: number(numId) });

const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
const box = (column) => anchor({
  id: column, h: { from: 'margin', offset: emu(colStart(column)) }, v: { from: 'margin', offset: emu(lineTop(rowLine(6))) },
  cx: emu(span(column, column)), cy: emu(9 * LINE),
});
const caption = (text, extra) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });
const raw = (height, xml) => ({ kind: 'raw', height, xml });

export default {
  id: 'docx-176',
  slug: 'joined-paragraphs-list-styles',
  format: 'docx',
  title: 'Joined paragraphs, a list style by name and shapes after a page break',
  covers: [
    'word/document.xml|w:rPr>w:specVanish',
    'word/numbering.xml|w:abstractNum>w:numStyleLink',
    'word/numbering.xml|w:abstractNum>w:styleLink',
    'word/document.xml|w:br@w:type=page',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-176',
      title: 'Joined paragraphs',
      verify: [
        'Verify: A1 to A6 each on one line; B a list',
        'number in every item; C a rectangle in column 2 of',
        'page 1, column 3 of page 3, column 4 of page 4.',
      ],
    }),
    caption('A1. Heading: 1 line before, 3 after, 1 high. Text: 2 lines before, 1 after, 2 high.', { at: rowLine(2) }),
    raw(5, joined(spacing(1, 1, 3), spacing(2, 2, 1), run(' The text continues the line.')) + p('', run('The next paragraph.'))),
    caption('A2. Heading: column 2, tab stop at column 4. Text: column 3, tab stop at the end of column 3.', { before: 1 }),
    raw(2, joined(tab(colStart(4)) + indent(colStart(2)), tab(colEnd(3)) + indent(colStart(3)),
      `${run(' The text goes on.\tAfter the tab.')}<w:r><w:br/></w:r>${run('Second line.')}`)),
    caption('A3. Heading: right-aligned. Text: centred.', { before: 1 }),
    raw(1, joined('<w:jc w:val="right"/>', '<w:jc w:val="center"/>', run(' The text continues the line.'))),
    caption('A4. Heading: rule below. Text: rule above.', { before: 1 }),
    raw(1, joined(rule('bottom'), rule('top'), run(' The text continues the line.'))),
    caption('A5. Three headings.', { before: 1 }),
    raw(1, heading('One.') + heading(' Two.') + p(OUTLINE, run(' Three.', '<w:b/>'))),
    caption('A6. Text: numbered.', { before: 1 }),
    raw(2, joined('', number(3), run(' The text has a number.')) + p(number(3), run('The next item.'))),
    caption('B. A list that names a numbering style', { at: rowLine(4) + 5 }),
    item(1, 'First list, the definition of the style.'),
    item(1, 'First list.'),
    item(2, 'Second list, the name of the style.'),
    item(2, 'Second list.'),
    item(1, 'First list again.'),
    caption('C. Rectangles after a page break', { at: rowLine(5) + 2 }),
    { kind: 'raw', xml:
      p('', run('The rectangle alone follows the page break.') + PAGE_BREAK + box(2))
      + p('', run('Page 2. A rectangle and text follow the page break.') + PAGE_BREAK + box(3) + run('Page 3 starts with this text.'))
      + p('', run('A rectangle and an inline shape follow the page break.') + PAGE_BREAK + box(4)
        + inlineShape({ id: 5, cx: emu(LINE), cy: emu(LINE / 2) }))
      + p('', run('Page 4. The last paragraph.')) },
  ], {
    styles: STYLES,
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
    ns: [WP_NS, A_NS, WPS_NS, MC_NS],
  }),
};
