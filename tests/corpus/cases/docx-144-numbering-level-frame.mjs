import { DOCX } from '../lib/grid.mjs';
import { W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// A text frame from the paragraph properties of a numbering level (w:lvl >
// w:pPr > w:framePr, ECMA-376 §17.9.22, §17.3.1.11). The level's properties
// apply where the numbering is chosen (§17.7.2): under the paragraph style
// when the style names the numbering, over it when the paragraph does; direct
// properties come last. Every layer that sets a frame puts it at a column of
// its own, so the column shows the layer that won: the level at column 2, the
// style at column 3, the paragraph at column 4.
const { colStart, span, GUTTER } = DOCX;
const frame = (col) => `<w:framePr w:w="${span(1, 1)}" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="${colStart(col)}"/>`;
const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const style = (id, pPr) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/><w:pPr>${pPr}</w:pPr></w:style>`;
const STYLES = style('StyleNum', NUM) + style('StyleFrame', frame(3)) + style('StyleBoth', frame(3) + NUM);
const NUMBERING = XML_DECL + `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>`
  + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
  + `<w:pPr>${frame(2)}<w:ind w:left="${GUTTER}" w:hanging="${GUTTER}"/></w:pPr></w:lvl></w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
const GROUPS = [
  ['A. Numbering from the style; only the level has a frame', '<w:pStyle w:val="StyleNum"/>', 2],
  ['B. Direct numbering; only the level has a frame', NUM, 2],
  ['C. Numbering and a frame from the style: the style wins', '<w:pStyle w:val="StyleBoth"/>', 3],
  ['D. Direct numbering, a frame from the style: the level wins', `<w:pStyle w:val="StyleFrame"/>${NUM}`, 2],
  ['E. As D, and a direct frame, which wins', `<w:pStyle w:val="StyleFrame"/>${frame(4)}${NUM}`, 4],
];

export default {
  id: 'docx-144',
  slug: 'numbering-level-frame',
  format: 'docx',
  title: 'Frame of a numbering level',
  covers: [
    'word/numbering.xml|w:pPr>w:framePr',
    'word/numbering.xml|w:framePr@w:x',
    'word/styles.xml|w:pPr>w:framePr',
    'word/styles.xml|w:pPr>w:numPr',
    'word/document.xml|w:pPr>w:framePr',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-144',
      title: 'Numbering level frame',
      verify: [
        'Verify: the numbered paragraph is framed at column 2',
        'in A, B and D, at 3 in C and at 4 in E, beside the',
        'sentence that follows it at column 1.',
      ],
    }),
    ...GROUPS.flatMap(([title, pPr, col], i) => [
      { kind: 'p', style: 'caption', bold: true, lines: [title], ...(i ? { before: 1 } : { at: DOCX.rowLine(2) }) },
      { kind: 'raw', height: 1, xml: p(pPr, r(`Column ${col}`)) },
      { kind: 'p', lines: ['Follows.'] },
    ]),
  ], {
    styles: STYLES,
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
