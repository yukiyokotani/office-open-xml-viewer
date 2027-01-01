import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Characters that join their neighbours: U+00A0, U+202F, U+2007 and U+2011
// (UAX #14 class GL) and U+2060 and U+FEFF (WJ). Word breaks a line on neither
// side of them, also where the character has a run of its own, and it does not
// break at an ordinary space beside one (#2663; UAX #14 LB12a would allow a
// break after the space). Every row of A-C has six groups of H in grid columns
// 1-2 and then a joined unit of which only the first part fits.
//   A. The six characters between two groups, in one run.
//   B. U+00A0 in a bold run of its own, and at the start of a bold run.
//   C. An ordinary space before and after U+00A0.
//   D. Nine groups joined by U+00A0, longer than the line, after two groups.
// The rule was measured with controls in another font.
const NBSP = '\u00a0';
const GLUE = [NBSP, '\u202f', '\u2007', '\u2011', '\u2060', '\ufeff'];
const LEAD = 'HHHH '.repeat(6);

const FACE = `<w:rFonts w:ascii="${FONT.latin}" w:hAnsi="${FONT.latin}"/>`;
const r = (text, bold = false) => `<w:r><w:rPr>${FACE}${bold ? '<w:b/>' : ''}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const row = (...runs) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/></w:pPr>${runs.join('')}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

export default {
  id: 'docx-136',
  slug: 'glue-characters',
  format: 'docx',
  title: 'Joining characters',
  covers: [
    'word/document.xml|w:rPr>w:b',
    'word/document.xml|w:ind@w:right',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-136',
      title: 'Joining characters',
      verify: [
        'Verify: in A-C line 1 holds six groups and line 2',
        'starts with the whole joined unit. In D the chain',
        'starts line 2 and is cut there between two letters.',
      ],
    }),
    { ...caption('A. U+00A0, U+202F, U+2007, U+2011, U+2060, U+FEFF', 0), at: DOCX.rowLine(2) },
    ...GLUE.map((glue, i) => row(r(`${LEAD}HHHH${glue}HHHHH ${String(i + 1).repeat(4)}`))),
    caption('B. U+00A0 in a bold run; at the start of a bold run'),
    row(r(`${LEAD}HHHH`), r(NBSP, true), r('HHHHH 1111')),
    row(r(`${LEAD}HHHH`), r(`${NBSP}HHHHH`, true), r(' 2222')),
    caption('C. A space before U+00A0; a space after it'),
    row(r(`${LEAD}HHHH ${NBSP}HHHHH 1111`)),
    row(r(`${LEAD}HHHH${NBSP} HHHHH 2222`)),
    caption('D. A joined chain longer than the line'),
    row(r(`HHHH HHHH ${Array(9).fill('HHHH').join(NBSP)} 1111`)),
  ]),
};
