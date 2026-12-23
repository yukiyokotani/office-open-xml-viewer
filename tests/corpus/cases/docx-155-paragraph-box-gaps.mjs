import { COLOR, DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';

// The space between two paragraphs of one painted box (ECMA-376 §17.3.1.24,
// §17.3.1.31, §17.3.1.33). The specification does not say who paints it. Word
// runs the upper box through its space after and the lower one through the
// rest of the gap, for a border group and for two shaded paragraphs with the
// same left and right edges. Spaces are 12 or 24 pt, one or two baselines.
//   A. Shaded pair, after 12 before 24: the shades meet one line below the
//      upper text.
//   B. Shaded pair whose left indent differs, then a shaded and a plain
//      paragraph: the gap stays white.
//   C. Border group with spacing: the side rules run through the gap.
//   D. The same group with a w:between rule, which stands w:space below the
//      space after.
//   E. Two boxes of different line widths: each closed, the gap white.
const EDGE = (name, sz = 4) => `<w:${name} w:val="single" w:sz="${sz}" w:space="4" w:color="000000"/>`;
const SIDES = ['top', 'left', 'bottom', 'right'];
const BOX = `<w:pBdr>${SIDES.map((name) => EDGE(name)).join('')}</w:pBdr>`;
const THICK = `<w:pBdr>${SIDES.map((name) => EDGE(name, 12)).join('')}</w:pBdr>`;
const RULED = `<w:pBdr>${[...SIDES, 'between'].map((name) => EDGE(name)).join('')}</w:pBdr>`;
const UPPER = `<w:shd w:val="clear" w:color="auto" w:fill="${COLOR.accent}"/>`;
const LOWER = '<w:shd w:val="pct20" w:color="auto" w:fill="auto"/>';
const IND = { 'w:left': DOCX.GUTTER, 'w:right': DOCX.GUTTER };
const DEEP = { 'w:left': DOCX.colStart(2), 'w:right': DOCX.GUTTER };

const caption = (text) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, after: 1 });
const p = (text, extra = {}) => ({ kind: 'p', ind: IND, text, ...extra });

export default {
  id: 'docx-155',
  slug: 'paragraph-box-gaps',
  format: 'docx',
  title: 'Space between paragraphs of one box',
  covers: [
    'word/document.xml|w:pBdr>w:between',
    'word/document.xml|w:pPr>w:shd',
    'word/document.xml|w:spacing@w:before',
    'word/document.xml|w:spacing@w:after',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-155',
      title: 'Gaps inside a box',
      verify: [
        'Verify: in A, C and D no white band crosses the box; the',
        'shade changes one line below the upper text. In B and E',
        'the space between the paragraphs is white.',
      ],
    }),
    caption('A. Shaded pair: 12 pt after, then 24 pt before'),
    p('Shaded, 12 pt after.', { shd: UPPER, after: 1 }),
    p('Shaded, 24 pt before.', { shd: LOWER, before: 2 }),
    caption('B. Different indent; plain neighbour'),
    p('Shaded, 12 pt after.', { shd: UPPER, after: 1 }),
    p('Shaded from grid column 2.', { shd: LOWER, ind: DEEP, after: 1 }),
    p('Not shaded.'),
    caption('C. Border group: 12 pt after, then 24 pt before'),
    p('Same borders, 12 pt after.', { pBdr: BOX, shd: UPPER, after: 1 }),
    p('Same borders, 24 pt before.', { pBdr: BOX, before: 2 }),
    caption('D. The group of C with a w:between rule'),
    p('Same borders, 12 pt after.', { pBdr: RULED, shd: UPPER, after: 1 }),
    p('Same borders, 24 pt before.', { pBdr: RULED, shd: LOWER, before: 2 }),
    caption('E. Different borders: two boxes'),
    p('0.5 pt rules, 12 pt after.', { pBdr: BOX, shd: UPPER, after: 1 }),
    p('1.5 pt rules, 24 pt before.', { pBdr: THICK, shd: LOWER, before: 2 }),
  ]),
};
