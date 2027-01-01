import { DOCX, FONT } from '../lib/grid.mjs';
import { W, WML, docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Least width of AutoFit columns (ECMA-376 §17.18.87) whose text holds tabs,
// indents and list labels, mode 15. The middle cell asks for one gutter
// only, so the column takes the widest part that no line divides, each part
// on a line of its own; a tab adds its gap to the part after it.
//   A. The stop at column 2 with the length in the same format and in bold.
//   B. A leading tab, alone before a space.
//   C. A hanging indent of one gutter: the first word starts at the edge of
//      the cell, the others at the indent.
//   D. Arabic lists whose number is followed by a space, by nothing and by a
//      tab: the text follows the number at the right edge.
const { colStart, colEnd, GUTTER, TYPE } = DOCX;
const RULES = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((n) => `<w:${n} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const tc = (width, content) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (rows) => ({
  kind: 'raw',
  xml: `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${RULES}<w:tblLayout w:type="autofit"/>`
    + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
    + `<w:tblGrid>${[colEnd(1), GUTTER, colEnd(1)].map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    + rows.map(([label, content]) => `<w:tr>${tc(colEnd(1), p('', r(label)))}${tc(GUTTER, content)}${tc(colEnd(1), p('', r('Next column')))}</w:tr>`).join('')
    + '</w:tbl>',
});
const TAB = '<w:r><w:tab/></w:r>';
const TABS = `<w:tabs><w:tab w:val="left" w:pos="${colStart(2)}"/></w:tabs>`;
const HANGING = `<w:ind w:left="${GUTTER}" w:hanging="${GUTTER}"/>`;
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], before: 1, after: 1 });

const SIZE = `<w:szCs w:val="${TYPE.text.sz}"/>`;
const ARABIC = `<w:rFonts w:cs="${FONT.arabic}"/>${SIZE}<w:rtl/>`;
const SUFFIXES = ['space', 'nothing', 'tab'];
const NUMBERING = XML_DECL + `<w:numbering ${W}>`
  + SUFFIXES.map((suffix, i) => `<w:abstractNum w:abstractNumId="${i + 1}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>`
    + `<w:suff w:val="${suffix}"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${GUTTER}" w:hanging="${GUTTER}"/></w:pPr><w:rPr>${SIZE}</w:rPr></w:lvl></w:abstractNum>`).join('')
  + SUFFIXES.map((_, i) => `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="${i + 1}"/></w:num>`).join('') + '</w:numbering>';
const item = (id) => p(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr><w:bidi/>`,
  r('ماراثون كامل', ARABIC));

export default {
  id: 'docx-165',
  slug: 'autofit-least-width-tabs',
  format: 'docx',
  title: 'Least column width with tabs',
  covers: [
    'word/document.xml|w:tblLayout@w:type=autofit',
    'word/document.xml|w:tabs>w:tab',
    'word/document.xml|w:ind@w:hanging',
    'word/document.xml|w:pPr>w:bidi',
    'word/numbering.xml|w:suff@w:val=space',
    'word/numbering.xml|w:suff@w:val=nothing',
    'word/numbering.xml|w:suff@w:val=tab',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-165',
      title: 'Column width with tabs',
      verify: [
        'Verify: the middle column just holds its widest part. In',
        'A the lengths take a line of their own behind the tab; in',
        'D the Arabic text follows its number inside the cell.',
      ],
    }),
    caption('A. Tab and length'),
    table([['Same format', p(TABS, r('Marathon') + TAB + r('42.195 km'))], ['Length in bold', p(TABS, r('Marathon') + TAB + r('42.195 km', '<w:b/>'))]]),
    caption('B. Tab alone before a space'),
    table([['Leading tab', p(TABS, TAB + r(' Marathon and half marathon'))]]),
    caption('C. Hanging indent'),
    table([['Longest word last', p(HANGING, r('Run many kilometres'))]]),
    caption('D. Arabic lists: space, nothing, tab'),
    table(SUFFIXES.map((suffix, i) => [`Suffix ${suffix}`, item(i + 1)])),
  ], {
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
    rels: [['rId4', 'numbering', 'numbering.xml']],
    parts: { 'word/numbering.xml': NUMBERING },
  }),
};
