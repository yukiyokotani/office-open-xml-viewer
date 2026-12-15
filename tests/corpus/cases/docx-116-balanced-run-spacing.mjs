import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Run character spacing (w:spacing, §17.3.2.35) under
// w:balanceSingleByteDoubleByteWidth (§17.15.3.3). Word adds the spacing
// twice after a double-width character and once after any other.
//   A. Ideographs, kana, full-width Latin and ASCII letters, each in its
//      own run with 2pt spacing. Ideographs and full-width letters always
//      take 4pt; Noto Sans JP kana are one em wide, so they take 4pt too;
//      ASCII letters take 2pt.
//   B. Greek letters between ideographs, set in the East Asian face: a
//      proportional Greek glyph takes the spacing once.
//   C. The same run with -0.2pt spacing in a justified paragraph two
//      columns wide that wraps naturally.
//   D. Japanese and Latin side by side with 2pt spacing: the automatic gap
//      between them (autoSpaceDE) grows by a quarter of the doubled spacing.
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}" w:hint="eastAsia"/>`;
const LA = `<w:rFonts w:ascii="${FONT.latin}" w:hAnsi="${FONT.latin}"/>`;
const spacing = (twips) => `<w:spacing w:val="${twips}"/>`;
const r = (text, rPr) => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const IND_2 = `<w:ind w:right="${DOCX.LIVE_W - DOCX.colEnd(2)}"/>`;

const para = (runs, { jc, ind = '' } = {}) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr>${ind}${jc ? `<w:jc w:val="${jc}"/>` : ''}</w:pPr>${runs}</w:p>`,
});
const fixed = (runs, n, opts = {}) => ({ ...para(runs, opts), height: n });
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

export default {
  id: 'docx-116',
  slug: 'balanced-run-spacing',
  format: 'docx',
  title: 'Run spacing with balanced character widths',
  covers: [
    'word/settings.xml|w:compat>w:balanceSingleByteDoubleByteWidth',
    'word/document.xml|w:rPr>w:spacing',
    'word/document.xml|w:rFonts@w:hint=eastAsia',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-116',
      title: 'Run spacing with balanced character widths',
      verify: [
        'Verify: ideographs, kana and full-width letters are spaced',
        'twice as wide as ASCII and Greek letters; C wraps naturally',
        'in two columns; the gap in D is wider than a quarter em.',
      ],
    }),
    { ...caption('A. 2pt spacing: ideographs, kana, full-width, ASCII', 0), at: DOCX.rowLine(2) },
    fixed(r('漢字漢字', JA + spacing(40)), 1),
    fixed(r('かなカナ', JA + spacing(40)), 1),
    fixed(r('ＦＵＬＬ', JA + spacing(40)), 1),
    fixed(r('HALF', LA + spacing(40)), 1),
    caption('B. Greek letters between ideographs, 2pt spacing'),
    fixed(r('角αβγ度', JA + spacing(40)), 1),
    caption('C. -0.2pt spacing, justified, natural wrap'),
    para(r('用紙の寸法は幅と高さの順に書き、単位はミリメートルとする。A列の各判は面積が半分ずつになり、縦横比は変わらない。B列も同じ規則に従う。', JA + spacing(-4)), { jc: 'both', ind: IND_2 }),
    caption('D. Japanese and Latin side by side, 2pt spacing'),
    fixed(r('寸法', JA + spacing(40)) + r('A4', LA + spacing(40)) + r('判', JA + spacing(40)), 1),
  ], {
    compat: '<w:balanceSingleByteDoubleByteWidth/>',
  }),
};
