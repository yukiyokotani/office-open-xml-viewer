import { DOCX } from '../lib/grid.mjs';
import { WML, docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';
import { NS, XML_DECL } from '../lib/xml.mjs';

// A page break inside a paragraph (ECMA-376 §17.3.3.1 w:br w:type="page")
// with text on both sides. The specification does not say how the paragraph's
// properties apply to the two parts. Word treats the second part as a
// continuation: it starts at the top of the page without the space before,
// repeats no list number, takes the left indent instead of the first-line one,
// and a border box stays open at the cut. Every page after the first starts
// with such a part, and the paragraph below it follows one line apart.
//   Page 2. Space before 24 pt, first-line indent.
//   Page 3. List item.
//   Page 4. Border box.
//   Page 5. The break ends its paragraph: the next paragraph starts at the
//      top, again without its space before.
const LINE = DOCX.LINE;
const spacing = `<w:spacing w:before="${2 * LINE}" w:after="${LINE}"/>`;
const PAGE = '<w:r><w:br w:type="page"/></w:r>';
const EDGES = ['top', 'left', 'bottom', 'right'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="4" w:color="000000"/>`).join('');
const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const LEVEL = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
  + `<w:pPr><w:ind w:left="${2 * DOCX.GUTTER}" w:hanging="${DOCX.GUTTER}"/></w:pPr></w:lvl>`;
const NUMBERING = `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>${LEVEL}</w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';

const raw = (pPr, ...runs) => ({ kind: 'raw', height: 3, xml: p(pPr, runs.join('')) });
const caption = (text) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1 });

export default {
  id: 'docx-156',
  slug: 'break-inside-paragraph',
  format: 'docx',
  title: 'Page break inside a paragraph',
  covers: [
    'word/document.xml|w:br@w:type=page',
    'word/document.xml|w:spacing@w:before',
    'word/document.xml|w:ind@w:firstLine',
    'word/document.xml|w:pPr>w:numPr',
    'word/document.xml|w:pPr>w:pBdr',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-156',
      title: 'Break inside a paragraph',
      verify: [
        'Verify: pages 2 to 5 start with text on the first line,',
        'at the left indent and without a number; the box of page',
        '3 and 4 is open where the page ends.',
      ],
    }),
    caption('A. Space before 24 pt, first-line indent'),
    raw(`${spacing}<w:ind w:firstLine="${DOCX.GUTTER}"/>`, r('Before the break.'), PAGE, r('Page 2: at the top, no first-line indent.')),
    caption('B. List item'),
    raw(`${NUM}${spacing}`, r('Before the break.'), PAGE, r('Page 3: at the top, no number.')),
    raw(NUM, r('The next item has number 2.')),
    caption('C. Border box'),
    raw(`<w:pBdr>${EDGES}</w:pBdr>${spacing}<w:ind w:left="${DOCX.GUTTER}" w:right="${DOCX.GUTTER}"/>`, r('Before the break: no bottom border.'), PAGE, r('Page 4: no top border.')),
    caption('D. The break ends the paragraph'),
    raw(spacing, r('Before the break.'), PAGE),
    raw(spacing, r('Page 5: at the top, although this paragraph has 24 pt before it.')),
  ], {
    parts: { 'word/numbering.xml': `${XML_DECL}<w:numbering xmlns:w="${NS.w}">${NUMBERING}</w:numbering>` },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
