import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// A Latin full stop or comma at the line end in compatibility mode 15
// (w:overflowPunct, ECMA-376 §17.3.1.21, is on by default). Each row sets
// the same text in grid columns 1-2. Character spacing (w:spacing) on the
// first space moves the rest of the line, so the mark after the seventh group
// ends a little inside the text limit in row 1 and a little further outside
// it in every later row:
//   row 1: the mark ends 1.5 pt inside the limit;
//   rows 2-4: the mark crosses the limit, the group itself still fits;
//   rows 5-6: the group no longer fits either.
// Word keeps the seventh group on the first line in row 1 only. A consumer
// that lets the mark extend past the limit keeps it in rows 2-4 as well.
//   A. Full stop, left aligned.   B. Comma, left aligned.
//   C. Full stop, right aligned.

// Advances of the corpus Latin face in 1/1000 em (H, space, `.` and `,`),
// which place the mark; H has no kerning pair with itself, the space or
// the marks. The last row label is a digit group.
const ADVANCE = { letter: 741, space: 260, mark: 268 };
const GROUPS = 6;
const SIZE_PT = DOCX.TYPE.text.sz / 2;
const toTwips = (units) => (units * SIZE_PT * 20) / 1000;
const GROUP = 4 * ADVANCE.letter;
/** Width of the line up to the right edge of the mark, without the shift. */
const MARK_END = toTwips(GROUPS * (GROUP + ADVANCE.space) + GROUP + ADVANCE.mark);
const FIELD = DOCX.colEnd(2);
/** Limit minus mark edge per row, in twips; the mark is about 48 twips wide. */
const OFFSETS = [30, -14, -24, -34, -62, -90];

const FACE = `<w:rFonts w:ascii="${FONT.latin}" w:hAnsi="${FONT.latin}"/>`;
const r = (text, rPr = '') => `<w:r><w:rPr>${FACE}${rPr}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const row = (mark, offset, index, jc) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - FIELD}"/>${jc ? `<w:jc w:val="${jc}"/>` : ''}</w:pPr>`
    + r('HHHH')
    + r(' ', `<w:spacing w:val="${Math.round(FIELD - offset - MARK_END)}"/>`)
    + r(`${'HHHH '.repeat(GROUPS - 1)}HHHH${mark} ${String(index + 1).repeat(4)}`)
    + '</w:p>',
});
const rows = (mark, jc) => OFFSETS.map((offset, index) => row(mark, offset, index, jc));
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

export default {
  id: 'docx-099',
  slug: 'latin-line-end-marks',
  format: 'docx',
  title: 'Latin marks at the line end',
  covers: [
    'word/document.xml|w:rPr>w:spacing',
    'word/document.xml|w:jc@w:val=right',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-099',
      title: 'Latin marks at the line end',
      verify: [
        'Verify: in each group only row 1 keeps seven groups of',
        'H on its first line; rows 2 to 6 start their second',
        'line with the seventh group and its mark.',
      ],
    }),
    caption('A. Full stop, left aligned', 0),
    ...rows('.'),
    caption('B. Comma, left aligned'),
    ...rows(','),
    caption('C. Full stop, right aligned'),
    ...rows('.', 'right'),
  ]),
};
