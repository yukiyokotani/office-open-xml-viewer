import { DOCX } from '../lib/grid.mjs';
import { WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// A numbering level whose w:rPr holds w:vanish hides its marker (ECMA-376
// §17.9.6 applies the level rPr to the numbering symbol, §17.3.2.41), while the
// level still counts (issue #2647). Level 0 is hidden with w:suff nothing and
// level 1 shows "%1.%2", so the visible numbers prove the hidden level counted.
const { colStart: start } = DOCX;

const NUMBERING = XML_DECL
  + '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
  + '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
  + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:suff w:val="nothing"/>'
  + '<w:lvlText w:val="%1"/><w:lvlJc w:val="left"/>'
  + '<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr><w:rPr><w:vanish/></w:rPr></w:lvl>'
  + '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
  + '<w:lvlText w:val="%1.%2"/><w:lvlJc w:val="left"/>'
  + `<w:pPr><w:ind w:left="${start(2)}" w:hanging="${start(2) - start(1)}"/></w:pPr></w:lvl>`
  + '</w:abstractNum>'
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
  + '</w:numbering>';

const item = (ilvl, text) => ({
  kind: 'p', lines: [text], numPr: `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr>`,
});

export default {
  id: 'docx-128',
  slug: 'numbering-level-vanish',
  format: 'docx',
  title: 'Numbering level with hidden marker',
  covers: [
    'word/numbering.xml|w:lvl>w:rPr',
    'word/numbering.xml|w:suff@w:val=nothing',
    'word/document.xml|w:numPr>w:ilvl',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-128',
      title: 'Numbering level with hidden marker',
      verify: [
        'Verify: the level 0 lines show no number and no gap before the text;',
        'the level 1 lines read 1.1, 1.2, then 2.1 (the hidden level counts).',
      ],
    }),
    item(0, 'Purpose and scope'),
    item(1, 'First clause under the hidden level.'),
    item(1, 'Second clause under the hidden level.'),
    item(0, 'Global footprint'),
    item(1, 'First clause under the second heading.'),
  ], {
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
