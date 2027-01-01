import { DOCX } from '../lib/grid.mjs';
import { WML, docxPackage, header, run } from '../lib/docx.mjs';
import { p } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Which indents a listed paragraph takes when its style, the style that one is
// based on and the list level all state some (ECMA-376 §17.3.1.12, §17.7.2,
// §17.9.22). Level 1 puts the text at column 3, level 2 at the end of
// column 1, the styles at column 2 or 4, so the place of the text tells whose
// indent counts. The styles that select a list have one each: of styles that
// share a level Word numbered only the first. The dash stands one gutter before the text while the hanging
// indent is that of the level.
const { GUTTER, colStart, colEnd, rowLine } = DOCX;
const lvl = (ilvl, left) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="bullet"/>`
  + `<w:lvlText w:val="–"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${GUTTER}"/></w:pPr></w:lvl>`;
const NUMBERING = XML_DECL
  + '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
  + [1, 2, 3, 4, 5, 6].map((id) => `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="multilevel"/>`
    + `${id === 1 ? '<w:styleLink w:val="Dashes"/>' : ''}${lvl(0, colStart(3))}${lvl(1, colEnd(1))}</w:abstractNum>`).join('')
  + '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:numStyleLink w:val="Dashes"/></w:abstractNum>'
  + [1, 2, 3, 4, 5, 6, 7].map((id) => `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`).join('')
  + '</w:numbering>';
const list = (numId) => `<w:numPr><w:numId w:val="${numId}"/></w:numPr>`;
const level = (ilvl) => `<w:numPr><w:ilvl w:val="${ilvl}"/></w:numPr>`;
const left = (pos) => `<w:ind w:left="${pos}"/>`;
const style = (id, basedOn, pPr = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>`
  + `<w:basedOn w:val="${basedOn}"/>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}</w:style>`;
const STYLES = [
  `<w:style w:type="numbering" w:styleId="Dashes"><w:name w:val="Dashes"/><w:pPr>${list(1)}</w:pPr></w:style>`,
  style('Indented', 'Normal', left(colStart(2))),
  style('FirstLine', 'Normal', `<w:ind w:firstLine="${GUTTER}"/>`),
  style('ListOnIndented', 'Indented', list(2)),
  style('NamedListOnIndented', 'Indented', list(7)),
  style('ListOnFirstLine', 'FirstLine', list(3)),
  style('ListWithIndent', 'Indented', list(4) + left(colStart(4))),
  style('Child', 'ListWithIndent'),
  style('ChildWithIndent', 'ListOnIndented', left(colStart(4))),
  style('ChildWithLevel', 'ListWithIndent', level(1)),
  style('ChildWithList', 'ListWithIndent', list(5)),
].join('');
const cases = [
  ['1. The style selects the list, its parent has column 2', 'ListOnIndented'],
  ['2. The same through the name of a numbering style', 'NamedListOnIndented'],
  ['3. The style selects the list, its parent has a first-line indent', 'ListOnFirstLine'],
  ['4. The style selects the list and has column 4', 'ListWithIndent'],
  ['5. Based on 4', 'Child'],
  ['6. Based on 1 and has column 4', 'ChildWithIndent'],
  ['7. Based on 4 and states level 2', 'ChildWithLevel'],
  ['8. Based on 4 and selects another list', 'ChildWithList'],
  ['9. Style of 4, the paragraph selects another list', 'ListWithIndent', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="6"/></w:numPr>'],
  ['10. Style of 4, the paragraph states level 2', 'ListWithIndent', level(1)],
];

export default {
  id: 'docx-178',
  slug: 'list-style-indents',
  format: 'docx',
  title: 'Indents of list styles, their parents and the list level',
  covers: [
    'word/styles.xml|w:pPr>w:numPr',
    'word/styles.xml|w:numPr>w:ilvl',
    'word/styles.xml|w:pPr>w:ind',
    'word/numbering.xml|w:pPr>w:ind',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-178',
      title: 'Indents of list styles',
      verify: [
        'Verify: the text at column 3 in 1, 2, 3, 8 and 9,',
        'at column 4 in 4 to 6, at the end of column 1',
        'in 7 and 10. The dash one gutter before the text.',
      ],
    }),
    { kind: 'p', style: 'caption', lines: ['Column 1\tColumn 2\tColumn 3\tColumn 4'], at: rowLine(2), tabs: [2, 3, 4].map((c) => ['left', colStart(c)]) },
    ...cases.flatMap(([text, id, numPr = '']) => [
      { kind: 'p', style: 'caption', bold: true, lines: [text], before: 1 },
      { kind: 'raw', height: 2, xml: p(`<w:pStyle w:val="${id}"/>${numPr}`, `${run('First line')}<w:r><w:br/></w:r>${run('Second line')}`) },
    ]),
  ], {
    styles: STYLES,
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
