import { DOCX, FONT } from '../lib/grid.mjs';
import { W as WNS, WML, docxPackage, header, FONT_TABLE_ENTRIES } from '../lib/docx.mjs';
import { line, sample, sampleP, tableBlock } from '../lib/langspec.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Regional Han forms through w:lang@w:eastAsia. The same six characters
// 直 骨 誤 角 過 刃 are set with ja-JP, zh-CN, zh-TW and ko-KR. Han unification
// gives each of them a different stroke form per region, and a pan-CJK
// OpenType font stores the forms as locl lookups (JAN, ZHS, ZHT, KOR).
//   A. Noto Sans JP, the corpus face: it carries the Japanese forms only (its
//      GSUB locl has a single JAN lookup on the ASCII quotation mark), so the
//      four rows must be identical.
//   B. Noto Sans CJK JP, a pan-CJK face with locl for ZHS, ZHT, ZHH and KOR.
//      It is named, not embedded, and is not a corpus face (this specimen is
//      in the Office-font set): without it the rows fall back to whatever
//      face the viewer picks and may differ or not.
//   C. The same face with the tag on w:val only: w:eastAsia stays ja-JP.
// Word chooses glyphs by the installed font and the run language, so the
// Office reference PDFs show what Word does with this font.
const { colStart, span } = DOCX;
const W = [colStart(3), span(3, 4)];
const HAN = '直骨誤角過刃';
const CJK = 'Noto Sans CJK JP';
const FONT_TABLE = XML_DECL + `<w:fonts ${WNS}>${FONT_TABLE_ENTRIES}`
  + `<w:font w:name="${CJK}"><w:charset w:val="80"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font></w:fonts>`;
const row = (runs, a, b) => ({ lines: 2, left: sampleP(runs), right: line(a) + line(b) });
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, height: NaN, ...extra });
const tags = [['ja-JP', 'Japanese'], ['zh-CN', 'Simplified Chinese'], ['zh-TW', 'Traditional Chinese'], ['ko-KR', 'Korean']];
const rowsFor = (font, expect) => tags.map(([tag, name], i) => row(
  sample(HAN, { font, lang: { eastAsia: tag } }), `w:eastAsia="${tag}"`, expect(name, i),
));

const A = rowsFor(FONT.eastAsia, (name, i) => (i ? 'no locl in Noto Sans JP: as ja-JP' : 'Japanese forms (the only forms in the font)'));
const B = rowsFor(CJK, (name, i) => (i ? `expect: ${name} forms, unlike ja-JP` : 'expect: Japanese forms'));
const C = [
  row(sample(HAN, { font: CJK, lang: { val: 'zh-CN' } }), 'w:val="zh-CN", w:eastAsia absent', 'expect: as ja-JP (default eastAsia)'),
  row(sample(HAN, { font: CJK, lang: { val: 'zh-CN', eastAsia: 'zh-CN' } }), 'w:val and w:eastAsia both zh-CN', 'expect: as the zh-CN row above'),
];

export default {
  id: 'docx-069',
  slug: 'regional-han-variants',
  format: 'docx',
  title: 'Regional Han variants (installed font)',
  covers: [
    'word/document.xml|w:rPr>w:lang',
    'word/document.xml|w:lang@w:eastAsia',
    'word/document.xml|w:lang@w:val',
    'word/document.xml|w:rFonts@w:eastAsia',
    'word/fontTable.xml|w:fonts>w:font',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-069',
      title: 'Regional Han variants',
      verify: [
        'Verify: A rows identical; B needs Noto Sans CJK JP',
        'installed, then its ja, zh-CN, zh-TW, ko rows differ',
        'in stroke forms; C follows w:eastAsia, not w:val.',
      ],
    }),
    caption('A. Noto Sans JP (corpus face): all four identical', { at: DOCX.rowLine(2), before: 0 }),
    tableBlock(W, A),
    caption('B. Noto Sans CJK JP, named and not embedded'),
    tableBlock(W, B),
    caption('C. Noto Sans CJK JP: tag on w:val'),
    tableBlock(W, C),
  ], {
    parts: { 'word/fontTable.xml': FONT_TABLE },
    rels: [['rId3', 'fontTable', 'fontTable.xml']],
    overrides: { 'word/fontTable.xml': `${WML}.fontTable+xml` },
  }),
};
