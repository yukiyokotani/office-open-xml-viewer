import { DOCX, FONT } from '../lib/grid.mjs';
import { W, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

// Line breaks at the hyphen-minus (U+002D), the en dash (U+2013) and the em
// dash (U+2014). UAX #14 gives each its own class; ECMA-376 does not say which
// a consumer uses. Word for Windows decides per document (#2675), from the
// compatibility mode and w:characterSpacingControl (ECMA-376 §17.18.7):
//   docx-130  mode 15, no w:characterSpacingControl: a line may end after
//             each of the three;
//   docx-131  mode 14, compressPunctuation: after the en dash only;
//   docx-132  mode 12, compressPunctuation: after none of them.
// The body is the same in all three. Every row is set in grid columns 1-2 and
// starts with text that leaves room for the token up to its dash, but not for
// the whole token, so the break taken shows at the end of the first line.
//   A. After six groups of H and a space.
//   B. Directly after nineteen Japanese characters.
//   C. A token longer than the line, after two groups.
// The rule was measured with controls in another font; the Office PDFs of
// these files are the check in the corpus font.

// In the corpus Latin face H advances 741/1000 em, the space 260, a digit 572,
// the hyphen-minus 322, the en dash 500 and the em dash 1000: six groups leave
// 5850/1000 em of the 25.2 em field, nineteen full-width characters about 6000.
const HYPHEN = '-';
const EN_DASH = '–';
const EM_DASH = '—';
const LEAD = 'HHHH '.repeat(6);
const JA_LEAD = '用紙の寸法を示す表の列に続けて書く語は、';
const LATIN_ROWS = [
  `HHHH${HYPHEN}HHHHH`,
  `HHHH${EN_DASH}HHHHH`,
  `HHHH${EM_DASH}HHHHH`,
  `HHHH${HYPHEN}${HYPHEN}HHHHH`,
  `12345${HYPHEN}123456`,
  `HHHH${EM_DASH}“HHHH”`,
];
const JA_ROWS = [HYPHEN, EN_DASH, EM_DASH].map((dash) => `HHHH${dash}HHHHH`);

const FACE = `<w:rFonts w:ascii="${FONT.latin}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.latin}"/>`;
const row = (text) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/></w:pPr>`
    + `<w:r><w:rPr>${FACE}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });
const numbered = (index) => String(index + 1).repeat(4);

const settings = (mode, spacingControl) => XML_DECL + `<w:settings ${W}>`
  + (spacingControl ? `<w:characterSpacingControl w:val="${spacingControl}"/>` : '')
  + `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`;

/** The specimen with the given compatibility mode and, unless undefined,
 * w:characterSpacingControl value. */
export function dashLineBreaks({ id, slug, title, mode, spacingControl, verify }) {
  return {
    id,
    slug,
    format: 'docx',
    title,
    covers: [
      'word/settings.xml|w:compat>w:compatSetting',
      ...(spacingControl ? [`word/settings.xml|w:characterSpacingControl@w:val=${spacingControl}`] : []),
      'word/document.xml|w:ind@w:right',
    ],
    parts: () => docxPackage([
      ...header({ id, title, verify }),
      { ...caption('A. After Latin words: - – — -- digits, —“', 0), at: DOCX.rowLine(2) },
      ...LATIN_ROWS.map((token, i) => row(`${LEAD}${token} ${numbered(i)}`)),
      caption('B. After Japanese text: - – —'),
      ...JA_ROWS.map((token, i) => row(`${JA_LEAD}${token} ${numbered(i)}`)),
      caption('C. A token longer than the line: - – —'),
      ...[HYPHEN, EN_DASH, EM_DASH].map((dash, i) => row(`HHHH HHHH ${Array(9).fill('HHHH').join(dash)} ${numbered(i)}`)),
    ], {
      parts: { 'word/settings.xml': settings(mode, spacingControl) },
    }),
  };
}

export default dashLineBreaks({
  id: 'docx-130',
  slug: 'dash-line-breaks',
  title: 'Line breaks after dashes',
  mode: 15,
  verify: [
    'Verify (mode 15): the first line of every row ends',
    'with a dash; in A row 4 with both, in A row 6 the',
    'opening quotation mark starts the second line.',
  ],
});
