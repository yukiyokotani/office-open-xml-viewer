import { FONT } from '../lib/grid.mjs';
import { FONT_TABLE_ENTRIES, WML, W, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';

// Alternate font names (ECMA-376 §17.8.3.1 w:altName). The runs name fonts
// that exist nowhere; each font table entry gives the corpus Latin face as an
// alternate name, so the text is set in that face and not in a substitute.
// Both entries are classed roman, so a consumer that ignores the alternate
// names falls back to a serif face and the lines differ visibly from line A.
//   A. The corpus face named directly.
//   B. An unavailable name whose only alternate is the corpus face.
//   C. An unavailable name with two alternates: the first is unavailable too,
//      the second is the corpus face.
// Word (16.0.20625 for Windows, 16.111 for Mac; the reference PDFs) sets line
// B in the corpus face and line C in its serif fallback: it uses w:altName
// only when the value is a single name. The renderer reads the value as the
// list §17.8.3.1 describes, so its line C matches lines A and B.
const ONE = 'Specimen Alias One';
const TWO = 'Specimen Alias Two';
const entry = (name, alt) => `<w:font w:name="${name}"><w:altName w:val="${alt}"/><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/></w:font>`;
const FONT_TABLE = XML_DECL + `<w:fonts ${W}>${FONT_TABLE_ENTRIES}`
  + entry(ONE, FONT.latin)
  + entry(TWO, `Specimen Absent Name,${FONT.latin}`)
  + '</w:fonts>';

const TEXT = 'ISO 216: A4 measures 210 mm by 297 mm, and A5 is one half of it.';
const line = (font) => ({
  kind: 'raw',
  height: 1,
  xml: `<w:p><w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/></w:rPr><w:t xml:space="preserve">${esc(TEXT)}</w:t></w:r></w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

export default {
  id: 'docx-098',
  slug: 'font-alt-names',
  format: 'docx',
  title: 'Alternate font names',
  covers: [
    'word/fontTable.xml|w:font>w:altName',
    'word/fontTable.xml|w:altName@w:val',
    'word/document.xml|w:rFonts@w:ascii',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-098',
      title: 'Alternate font names',
      verify: [
        'Verify: lines A, B and C are set in the same sans face',
        'with the same width; B and C name fonts that do not',
        'exist and reach the face through w:altName.',
      ],
    }),
    caption('A. The face named directly', 0),
    line(FONT.latin),
    caption('B. Unavailable name, one alternate'),
    line(ONE),
    caption('C. Unavailable name, second alternate'),
    line(TWO),
  ], {
    parts: { 'word/fontTable.xml': FONT_TABLE },
    rels: [['rId3', 'fontTable', 'fontTable.xml']],
    overrides: { 'word/fontTable.xml': `${WML}.fontTable+xml` },
  }),
};
