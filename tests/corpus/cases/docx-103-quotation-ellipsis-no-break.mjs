import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// A curly quotation mark or an ellipsis inside a sequence without spaces. The
// marks are not ASCII, so a consumer that selects fonts per rFonts slot
// (ECMA-376 §17.3.2.26: w:ascii for U+0000-U+007F, w:hAnsi for these marks)
// cuts the text into pieces at each mark. Those cuts are not line-break
// opportunities: UAX #14 LB19a allows no break before or after a quotation
// mark outside East Asian text, and LB22 none before U+2026.
// Every row has six groups of H in grid columns 1-2 and then a sequence that
// does not fit in the rest of the line, although its part before or after the
// mark would. Word moves the whole sequence to the second line. A consumer
// that breaks at the font-slot cut leaves its first part on the first line.

// In the corpus Latin face H advances 741/1000 em and the space 260/1000 em,
// so six groups leave about two groups (5850/1000 em) of the field: more than
// any first part below, less than any whole sequence.
const LEAD_GROUPS = 6;
const FIELD = DOCX.colEnd(2);

const FACE = `<w:rFonts w:ascii="${FONT.latin}" w:hAnsi="${FONT.latin}"/>`;
const row = (sequence, index) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - FIELD}"/></w:pPr>`
    + `<w:r><w:rPr>${FACE}</w:rPr><w:t xml:space="preserve">${esc(`${'HHHH '.repeat(LEAD_GROUPS)}${sequence} ${String(index + 1).repeat(4)}`)}</w:t></w:r>`
    + '</w:p>',
});
const SEQUENCES = [
  'HHHH”[HHHH]',
  'HHHH”HHHHH',
  'HHHH’HHHHH',
  '“’HHHHHHHH',
  'HHHH………………',
];

export default {
  id: 'docx-103',
  slug: 'quotation-ellipsis-no-break',
  format: 'docx',
  title: 'Quotation marks and ellipses inside a sequence',
  covers: [
    'word/document.xml|w:rFonts@w:hAnsi',
    'word/document.xml|w:ind@w:right',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-103',
      title: 'Marks inside a sequence',
      verify: [
        'Verify: every row has six groups of H on its first',
        'line. Each second line starts with H or an opening',
        'quotation mark and holds the whole marked sequence.',
      ],
    }),
    ...SEQUENCES.map(row),
  ]),
};
