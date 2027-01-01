import { COLOR, DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';

// Compound paragraph borders (issues #2338, #2419). Every sample is two
// paragraphs with the same w:pBdr (top, bottom and between, or a box), then a
// one-line marker: the distance from the second text line to the marker is the
// band the border reserves. A border's drawn width depends on its style
// (double = 3 x sz, triple = 5 x sz, ...), so the reserved band is not a whole
// number of lines; each sample is allotted whole lines (extraLines) and the
// marker shows what Word or the viewer actually reserves. Lengths that place
// text come from the grid; w:space is 4 pt (80 twips) on every rail.
//   Pages 1-4  eight line styles at w:sz 4, 12 and 24 (0.5, 1.5, 3 pt)
//   Page 5     wave and doubleWave at sz 48; a double box at sz 4, 6, 12 and 24
//              (side rails meet the top and bottom rails; the inner side edge
//              stays put as sz grows); a two-paragraph group with
//              w:between double; a mixed box (double top and bottom, single sides)
const { LINE } = DOCX;
const SPACE = 4;
const rail = (name, val, sz) => `<w:${name} w:val="${val}" w:sz="${sz}" w:space="${SPACE}" w:color="${COLOR.ink}"/>`;
const rails = (val, sz, names) => `<w:pBdr>${names.map((n) => rail(n, val, sz)).join('')}</w:pBdr>`;
// CT_PBdr order: top, left, bottom, right, between.
const STACK = ['top', 'bottom', 'between'];
const BOX = ['top', 'left', 'bottom', 'right'];
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });
const marker = (text) => ({ kind: 'p', style: 'caption', cols: [1, 1], lines: [`▲ ${text}`] });
const EXTRA = { 4: 2, 12: 4, 24: 6, 48: 8 };
const para = (text, pBdr, extraLines) => ({ kind: 'p', cols: [2, 3], pBdr, lines: [text], extraLines });

const stack = (val, sz) => {
  const half = EXTRA[sz] / 2;
  const bdr = rails(val, sz, STACK);
  return [
    para(`${val} sz ${sz}, first paragraph`, bdr, half),
    para(`${val} sz ${sz}, second paragraph`, bdr, half),
    marker(`marker, sz ${sz}`),
  ];
};
const STYLES = ['double', 'triple', 'thinThickSmallGap', 'thickThinMediumGap', 'thinThickThinLargeGap', 'thickThinLargeGap', 'thinThickMediumGap', 'thinThickThinSmallGap'];
const boxes = [4, 6, 12, 24].flatMap((sz, i) => [
  para(`double box, sz ${sz}, space ${SPACE}`, rails('double', sz, BOX), [2, 2, 3, 4][i]),
  marker(`marker, sz ${sz}`),
]);
const groupBdr = `<w:pBdr>${BOX.map((n) => rail(n, 'double', 12)).join('')}${rail('between', 'double', 12)}</w:pBdr>`;
const mixedBdr = `<w:pBdr>${rail('top', 'double', 12)}${rail('left', 'single', 12)}${rail('bottom', 'double', 12)}${rail('right', 'single', 12)}</w:pBdr>`;

export default {
  id: 'docx-082',
  slug: 'compound-borders',
  format: 'docx',
  title: 'Compound paragraph borders',
  covers: [
    'word/document.xml|w:pBdr>w:between',
    'word/document.xml|w:top@w:val=double',
    'word/document.xml|w:top@w:val=triple',
    'word/document.xml|w:top@w:val=thinThickSmallGap',
    'word/document.xml|w:top@w:val=thickThinMediumGap',
    'word/document.xml|w:top@w:val=thinThickThinLargeGap',
    'word/document.xml|w:top@w:val=thickThinLargeGap',
    'word/document.xml|w:top@w:val=thinThickMediumGap',
    'word/document.xml|w:top@w:val=thinThickThinSmallGap',
    'word/document.xml|w:top@w:val=wave',
    'word/document.xml|w:top@w:val=doubleWave',
    'word/document.xml|w:left@w:val=double',
    'word/document.xml|w:left@w:val=single',
    'word/document.xml|w:between@w:val=double',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-082',
      title: 'Compound borders',
      verify: [
        'Verify: each marker sits below the reserved',
        'border band; box rails meet at the corners;',
        'the inner side edge stays put as sz grows.',
      ],
    }),
    ...STYLES.flatMap((s, i) => [
      caption(`${s}: top, bottom and between at sz 4, 12, 24`, i === 0 ? { at: DOCX.rowLine(2) } : i % 2 === 0 ? { pageBreakBefore: true } : {}),
      ...[4, 12, 24].flatMap((sz) => stack(s, sz)),
    ]),
    caption('wave and doubleWave at sz 48; boxes; group; mixed box', { pageBreakBefore: true }),
    ...stack('wave', 48),
    ...stack('doubleWave', 48),
    ...boxes,
    para('group, between double: first', groupBdr, 2),
    para('group, between double: second', groupBdr, 2),
    marker('marker, group'),
    para('mixed box: double top and bottom, single sides', mixedBdr, 3),
    marker('marker, mixed'),
  ]),
};
