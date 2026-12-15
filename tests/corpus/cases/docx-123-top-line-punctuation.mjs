import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Punctuation compressed at the start of a line (w:topLinePunct, ECMA-376
// §17.3.1.43). A full-width opening bracket that starts a line loses the
// leading half of its cell: it starts half a cell before the line start and
// the line has half a cell more room. 10pt Japanese text in a two-column band
// (4535 twips, 22.7 cells).
//   A. Twenty-three cells starting with （, 3.25pt wider than the band: with
//      topLinePunct the first line keeps them; without it the twenty-third
//      cell wraps.
//   B. Brackets starting the paragraph, a manual-break line and, in a
//      justified paragraph, a soft-wrapped line, with and without
//      topLinePunct: with it each bracket starts half a cell to the left.
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/><w:sz w:val="20"/>`;
const t = (text) => `<w:t xml:space="preserve">${esc(text)}</w:t>`;
const r = (lines) => `<w:r><w:rPr>${JA}</w:rPr>${lines.map((x, i) => `${i ? '<w:br/>' : ''}${t(x)}`).join('')}</w:r>`;
const IND_2 = `<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/>`;

const para = (lines, { top, jc = 'left', height = 2 }) => ({
  kind: 'raw',
  height,
  xml: `<w:p><w:pPr>${top ? '<w:topLinePunct/>' : ''}${IND_2}<w:jc w:val="${jc}"/></w:pPr>${r(lines)}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

// Twenty-three cells, then the second line.
const FIT = '（用紙の寸法は幅と高さの順に書き単位は粍で示し' + 'た値とする。';
// Twenty-two cells, so that the twenty-third (「) starts the second line.
const WRAP = '用紙の寸法は幅と高さの順に書き単位は粍で示す' + '「縦横比は変わらない」';

export default {
  id: 'docx-123',
  slug: 'top-line-punctuation',
  format: 'docx',
  title: 'Punctuation compressed at the start of a line',
  covers: [
    'word/document.xml|w:pPr>w:topLinePunct',
    'word/document.xml|w:pPr>w:jc',
    'word/document.xml|w:r>w:br',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-123',
      title: 'Punctuation compressed at the start of a line',
      verify: [
        'Verify: in A the first line with topLinePunct ends with し',
        'and the one without it with 示; in B every line that',
        'starts with a bracket starts half a cell left of the other.',
      ],
    }),
    { ...caption('A. 23 cells, 3.25pt wider than the band', 0), at: DOCX.rowLine(2) },
    para([FIT], { top: true }),
    para([FIT], { top: false }),
    caption('B. Paragraph start, manual break, soft wrap'),
    para(['【寸法】', '『判型』'], { top: true }),
    para(['【寸法】', '『判型』'], { top: false }),
    para([WRAP], { top: true, jc: 'both' }),
    para([WRAP], { top: false, jc: 'both' }),
  ], {
    settings: '<w:characterSpacingControl w:val="compressPunctuation"/>',
  }),
};
