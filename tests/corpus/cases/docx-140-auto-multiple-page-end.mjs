import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r, spacing } from '../lib/wml.mjs';

// The last line of a page under a multiple of single spacing (w:lineRule
// auto, w:line above 240, ECMA-376 §17.3.1.33). The specification defines the
// multiple, not which part of the line must fit above the bottom margin. Word
// (#2656) needs room for the single line only: the extra space of the multiple
// may hang into the margin. A multiple below 1 needs its whole advance.
// Each group fills a page with exact lines; the last of them sets the room
// left on the page. The single line of the corpus Latin face at 9 pt is
// 1.362 em = 12.26 pt; every room is at least 0.7 pt away from its limit, so
// that rounded font metrics do not decide.
//   A. 1.5 lines (18.4 pt), 14 pt left: the line stays.
//   B. 1.5 lines, 11.5 pt left: the line moves to the next page.
//   C. 3 lines (36.8 pt), 14 pt left: the line stays.
//   D. A paragraph of two 1.5 lines, 34 pt left (one whole line and one
//      single line take 30.6 pt, two whole lines 36.8 pt): both lines stay.
//   E. 0.8 lines (9.8 pt), 9 pt left: the line moves.
const { LINE, LINES } = DOCX;
const twips = (pt) => pt * 20;
const GROUPS = [
  { name: 'A', factor: 1.5, room: 14, count: 1, result: 'stays' },
  { name: 'B', factor: 1.5, room: 11.5, count: 1, result: 'moves' },
  { name: 'C', factor: 3, room: 14, count: 1, result: 'stays' },
  { name: 'D', factor: 1.5, room: 34, count: 2, result: 'stays' },
  { name: 'E', factor: 0.8, room: 9, count: 1, result: 'moves' },
];
const FULL = LINES - 4; // exact lines above the one that sets the room
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const group = ({ name, factor, room, count }) => [
  ...Array.from({ length: FULL }, (_, i) => raw(p(i ? '' : '<w:pageBreakBefore/>', r(`${name}, line ${i + 1} of ${FULL}.`)))),
  raw(p(spacing(4 * LINE - twips(room), 'exact'), r(`${name}: this line leaves ${room} pt of the page.`))),
  raw(p(spacing(factor * LINE, 'auto'), Array.from({ length: count }, (_, i) => r(`${name}: ${factor} lines${count > 1 ? `, line ${i + 1} of ${count}` : ''}.`)).join('<w:r><w:br/></w:r>'))),
  raw(p('', r(`${name}: this sentence follows.`))),
];

export default {
  id: 'docx-140',
  slug: 'auto-multiple-page-end',
  format: 'docx',
  title: 'Multiple line spacing at the page end',
  covers: [
    'word/document.xml|w:spacing@w:line',
    'word/document.xml|w:spacing@w:lineRule=auto',
    'word/document.xml|w:spacing@w:lineRule=exact',
    'word/document.xml|w:pPr>w:pageBreakBefore',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-140',
      title: 'Multiples at a page end',
      verify: [
        'Verify: each group takes two pages (A 2-3 to E 10-11).',
        'The spaced lines end pages 2, 6 and 8 in A, C and D',
        'and open pages 5 and 11 in B and E.',
      ],
    }),
    ...GROUPS.flatMap(group),
  ]),
};
