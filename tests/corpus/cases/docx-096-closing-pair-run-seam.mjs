import { FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// A full stop followed by a closing bracket (。） and 。」) under punctuation
// compression (w:characterSpacingControl compressPunctuation) in justified
// paragraphs, where compatibility mode 15 still compresses punctuation. The
// closing bracket is either in the same run as the full stop or in a run of
// its own that follows it.
//   A. The pair ends the paragraph: one run, then the bracket split off.
//   B. The pair is mid-line, before more text: one run, then split.
//   C. The same with a corner bracket (。」) at the paragraph end.
// Every paragraph is one line, so justification leaves it as set.
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/>`;
const r = (text) => `<w:r><w:rPr>${JA}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const justified = (texts) => ({
  kind: 'raw',
  height: 1,
  xml: `<w:p><w:pPr><w:jc w:val="both"/></w:pPr>${texts.map(r).join('')}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

const A = 'Ａ列の各判は長辺を半分に折ると次の判になる。';
const B = 'Ａ４判は２１０ｍｍ×２９７ｍｍである。';
const C = 'Ｂ列の各判も同じ規則に従う。';

export default {
  id: 'docx-096',
  slug: 'closing-pair-run-seam',
  format: 'docx',
  title: 'Full stop and closing bracket',
  covers: [
    'word/settings.xml|w:characterSpacingControl@w:val=compressPunctuation',
    'word/document.xml|w:jc@w:val=both',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-096',
      title: 'Full stop and closing bracket',
      verify: [
        'Verify: in each pair the bracket starts after the full stop',
        'and never overlaps it; a bracket in its own run sets like',
        'one run, at the paragraph end and mid-line.',
      ],
    }),
    caption('A. 。） at the paragraph end: one run, then two runs', 0),
    justified([`（${A}）`]),
    justified([`（${A}`, '）']),
    caption('B. 。） mid-line: one run, then two runs'),
    justified([`（${B}）続く文が同じ行にある。`]),
    justified([`（${B}`, '）', '続く文が同じ行にある。']),
    caption('C. 。」 at the paragraph end: one run, then two runs'),
    justified([`「${C}」`]),
    justified([`「${C}`, '」']),
  ], {
    settings: '<w:characterSpacingControl w:val="compressPunctuation"/>',
  }),
};
