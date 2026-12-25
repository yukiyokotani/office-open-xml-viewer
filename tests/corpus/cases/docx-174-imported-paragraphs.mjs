import { DOCX } from '../lib/grid.mjs';
import { WML, docxPackage, header, run } from '../lib/docx.mjs';
import { p } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Paragraph markup that converters write and Word reads.
//   A. Numbering levels without w:ind (ECMA-376 §17.9.6): the level adds no
//      indent at any depth (§17.3.1.12), and one of the paragraph style stays.
//   B. w:spacing w:line with decimals. The schema asks for an integer; Word
//      reads the number.
//   C. w:br directly in w:p. The schema allows it in a run only; Word breaks
//      the line there.
//   D. Long displayed URLs in a narrow column. The line breaks after hyphens,
//      those of the host name included, and not after slashes.
//   E. The last line of page 1 has an outline level. It does not keep the
//      paragraph with the next one (§17.3.1.20), which starts page 2.
const { LINE, LINES, colStart, rowLine } = DOCX;
const STYLED_IND = colStart(2);

const lvl = (ilvl, lvlText) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>`
  + `<w:suff w:val="space"/><w:lvlText w:val="${lvlText}"/><w:lvlJc w:val="left"/></w:lvl>`;
const NUMBERING = XML_DECL
  + '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
  + '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
  + `${lvl(0, '%1.')}${lvl(1, '%1.%2')}${lvl(2, '%1.%2.%3')}</w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
const STYLES = '<w:style w:type="paragraph" w:styleId="Indented"><w:name w:val="Indented"/><w:basedOn w:val="Normal"/>'
  + `<w:pPr><w:ind w:left="${STYLED_IND}"/></w:pPr></w:style>`;

const item = (ilvl, text, pStyle) => ({
  kind: 'p', lines: [text], pStyle, numPr: `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr>`,
});
const caption = (text, extra) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });

export default {
  id: 'docx-174',
  slug: 'imported-paragraphs',
  format: 'docx',
  title: 'Imported paragraphs',
  covers: [
    'word/numbering.xml|w:abstractNum>w:lvl',
    'word/document.xml|w:p>w:br',
    'word/document.xml|w:spacing@w:line',
    'word/document.xml|w:pPr>w:outlineLvl',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-174',
      title: 'Imported paragraphs',
      verify: [
        'Verify: A at the margin, the last in column 2; B two',
        'lines apart; C on three lines; D broken after hyphens;',
        'E the last line of page 1.',
      ],
    }),
    caption('A. Numbering levels without w:ind', { at: rowLine(2) }),
    item(0, 'Level 0 stands at the margin.'),
    item(1, 'Level 1 stands at the margin.'),
    item(2, 'Level 2 stands at the margin.'),
    item(2, 'The indent of the paragraph style stays.', 'Indented'),
    caption('B. A line height with decimals', { at: rowLine(3) }),
    {
      kind: 'raw',
      height: 4,
      xml: p(`<w:spacing w:line="${2 * LINE}.0" w:lineRule="exact"/>`, run('This line is 24 pt high.'))
        + p(`<w:spacing w:line="${2 * LINE}.0" w:lineRule="exact"/>`, run('And so is this one.')),
    },
    caption('C. Line breaks outside a run', { at: rowLine(4) }),
    { kind: 'p', height: 3, runs: [run('First line'), '<w:br/>', run('second line'), '<w:br/>', run('third line.')] },
    caption('D. Displayed URLs', { at: rowLine(5) }),
    ...[
      'https://www.example.org/standards/paper-sizes/international/series/a',
      'https://paper-sizes-of-the-international-standard.example.org/series/a/width',
    ].map((url) => ({ kind: 'p', cols: [1, 2], height: 2, runs: [run(url)] })),
    caption('E. An outline level at the end of the page', { at: rowLine(6) }),
    {
      kind: 'raw',
      at: LINES,
      xml: p('<w:outlineLvl w:val="0"/>', run('This last line of page 1 has outline level 1.')) + p('', run('Page 2 starts with this line.')),
    },
  ], {
    styles: STYLES,
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
