import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Punctuation compression on demand in mode-15 justified paragraphs
// (w:characterSpacingControl compressPunctuation, w:jc both). Every
// paragraph is 10pt text in a two-column band (4535 twips). Run spacing sets
// the cell so that twenty cells are just wider or narrower than the band;
// the twenty-first character starts the second line.
//   A. 1.3pt spacing: twenty cells leave 0.75pt spare. The commas keep their
//      full cell; a twenty-first cell would need more than they may give.
//   B. 1.4pt spacing: twenty cells are 1.25pt too wide. The two commas give
//      it up and the first line keeps twenty characters.
//   C. 1.85pt spacing: twenty cells are 10.25pt too wide. That is within
//      the commas' half cells but too much for a line of this length: the
//      twentieth character wraps.
//   D. As B with brackets: the opening bracket gives up its leading blank,
//      the closing bracket and the comma their trailing blank.
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/><w:sz w:val="20"/>`;
const r = (text, spacingTwips) =>
  `<w:r><w:rPr>${JA}<w:spacing w:val="${spacingTwips}"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const IND_2 = `<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/>`;

const para = (runs) => ({
  kind: 'raw',
  height: 2,
  xml: `<w:p><w:pPr>${IND_2}<w:jc w:val="both"/></w:pPr>${runs}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

// Twenty characters with two commas, then the second line.
const COMMAS = '用紙の寸法は、幅と高さの順に書き、単位は' + 'ミリメートルとする。';
// Twenty characters with a bracket pair and a comma.
const BRACKETS = '用紙の寸法（幅と高さ）は順に書き、単位は' + 'ミリメートルとする。';

export default {
  id: 'docx-121',
  slug: 'justified-punctuation-on-demand',
  format: 'docx',
  title: 'Justified punctuation compressed on demand',
  covers: [
    'word/settings.xml|w:settings>w:characterSpacingControl',
    'word/document.xml|w:pPr>w:jc',
    'word/document.xml|w:jc@w:val=both',
    'word/document.xml|w:rPr>w:spacing',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-121',
      title: 'Justified punctuation compressed on demand',
      verify: [
        'Verify: the first line of A, B and D ends with 単位は and',
        'that of C with 単位; in A the commas keep a full cell,',
        'in B and D the marks are narrower.',
      ],
    }),
    { ...caption('A. 20 cells, 0.75pt spare', 0), at: DOCX.rowLine(2) },
    para(r(COMMAS, 26)),
    caption('B. 20 cells, 1.25pt too wide'),
    para(r(COMMAS, 28)),
    caption('C. 20 cells, 10.25pt too wide'),
    para(r(COMMAS, 37)),
    caption('D. As B, with brackets'),
    para(r(BRACKETS, 28)),
  ], {
    settings: '<w:characterSpacingControl w:val="compressPunctuation"/>',
  }),
};
