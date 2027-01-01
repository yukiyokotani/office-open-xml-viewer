import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// How far a justified line of compatibility mode 15 is narrowed to keep its
// last character: by its word spaces, by the marks of w:characterSpacingControl
// and by the gaps between Japanese and Latin text together, and only where
// widening the line without that character would take more. Every text is set
// twice, the second time with one or two spaces more, so that its last
// character no longer stays.
//   A. Spaces.
//   B. Spaces and marks.
//   C. Spaces, a mark and gaps beside digits.
//   D. A mark at the end of the line with w:overflowPunct off: it gives up to
//      half of its cell before the spaces narrow.
const run = (text) => `<w:r><w:rPr><w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/>`
  + `<w:lang w:eastAsia="ja-JP"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const field = (text, hang = true) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr>${hang ? '' : '<w:overflowPunct w:val="0"/>'}<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/><w:jc w:val="both"/></w:pPr>${run(text)}</w:p>`,
});
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

export default {
  id: 'docx-160',
  slug: 'justified-line-narrowing',
  format: 'docx',
  title: 'Narrowing a justified line',
  covers: [
    'word/document.xml|w:pPr>w:jc',
    'word/document.xml|w:jc@w:val=both',
    'word/document.xml|w:pPr>w:overflowPunct',
    'word/settings.xml|w:characterSpacingControl@w:val=compressPunctuation',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-160',
      title: 'Narrowing a justified line',
      verify: [
        'Verify: of the two paragraphs of each text the first keeps',
        'one character more on its first line (two in D), set',
        'tighter; the second sets that line wider.',
      ],
    }),
    { ...caption('A. Spaces', 0), at: DOCX.rowLine(2) },
    field('春の朝 夏の昼 秋の夕 冬の夜 山の空 海の波 雨の音風の声森の色'),
    field('春の朝 夏の昼 秋の夕 冬の夜 山の空 海の波 雨の音 風の声森の色'),
    caption('B. Spaces and marks'),
    field('春の朝、夏の昼 秋の夕、冬の夜 山の空 海の波雨の音風の声森の色'),
    field('春の朝、夏の昼 秋の夕、冬の夜 山の空 海の波 雨の音風の声森の色'),
    caption('C. Spaces, a mark and gaps beside digits'),
    field('春の3日、夏の昼 秋の5日 冬の夜山の空海の波雨の音風の声森の色'),
    field('春の3日、夏の昼 秋の5日 冬の夜 山の空海の波雨の音風の声森の色'),
    caption('D. A mark at the end that may not hang'),
    field('春の朝 夏の昼 秋の夕 冬の夜山の空海の波雨の音風の声、森の色', false),
    field('春の朝 夏の昼 秋の夕 冬の夜 山の空 海の波雨の音風の声、森の色', false),
  ], { settings: '<w:characterSpacingControl w:val="compressPunctuation"/>' }),
};
