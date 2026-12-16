import { DOCX } from '../lib/grid.mjs';
import { WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// The levels of an abstract numbering definition are named by their w:ilvl
// (ECMA-376 §17.9.6), not by their order (issue #2633). abstractNum 0 lists
// its w:lvl elements as 2, 0, 1; each level has its own number format and
// indent, so a level taken by position shows the wrong number and indent.
const { colStart: start } = DOCX;

// Numbers sit on a column edge, text on the next, as in docx-008.
const lvl = (ilvl, numFmt, lvlText) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/>`
  + `<w:numFmt w:val="${numFmt}"/><w:lvlText w:val="${lvlText}"/><w:lvlJc w:val="left"/>`
  + `<w:pPr><w:ind w:left="${start(ilvl + 2)}" w:hanging="${start(ilvl + 2) - start(ilvl + 1)}"/></w:pPr></w:lvl>`;

const NUMBERING = XML_DECL
  + '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
  + '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
  + `${lvl(2, 'lowerRoman', '%1.%2.%3')}${lvl(0, 'upperLetter', '%1.')}${lvl(1, 'decimal', '%1.%2')}</w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
  + '</w:numbering>';

const item = (ilvl, text) => ({
  kind: 'p', lines: [text], numPr: `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr>`,
});
const caption = (text) => ({ kind: 'p', before: 1, style: 'caption', bold: true, lines: [text] });

export default {
  id: 'docx-124',
  slug: 'numbering-level-order',
  format: 'docx',
  title: 'Numbering levels out of order',
  covers: [
    'word/numbering.xml|w:abstractNum>w:lvl',
    'word/numbering.xml|w:lvl@w:ilvl',
    'word/numbering.xml|w:numFmt@w:val=upperLetter',
    'word/numbering.xml|w:numFmt@w:val=decimal',
    'word/numbering.xml|w:numFmt@w:val=lowerRoman',
    'word/document.xml|w:numPr>w:ilvl',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-124',
      title: 'Numbering levels out of order',
      verify: [
        'Verify: counts A., A.1, A.1.i, A.1.ii, A.2, B.;',
        'each level one column deeper than the one above it.',
      ],
    }),
    caption('w:abstractNum 0 lists its w:lvl elements as ilvl 2, 0, 1'),
    { kind: 'p', lines: [`Level 2 has lvlText %1.%2.%3, number at ${start(3)}, text at ${start(4)}.`] },
    item(0, `Level 0: upperLetter, lvlText %1., number at 0, text at ${start(2)}.`),
    item(1, `Level 1: decimal, lvlText %1.%2, number at ${start(2)}.`),
    item(2, 'Level 2: lowerRoman.'),
    item(2, 'The count goes on: ii.'),
    item(1, 'Back at level 1, the count resumes at 2.'),
    item(0, 'Back at level 0, the count resumes at B.'),
  ], {
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
