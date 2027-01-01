import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { line, sample, sampleP, tableBlock } from '../lib/langspec.mjs';

// Run language (w:lang) on its three axes, and how it picks OpenType locl
// forms from Noto Sans. GSUB locl in the corpus faces, as built by the corpus
// font packages (checked with fontTools):
//   Noto Sans Cyrillic: б (U+0431) has a form for Serbian (SRB) and
//     Macedonian (MKD); there is none for Bulgarian or Russian.
//   Noto Sans Latin Extended: Ş ş Ţ ţ become comma-below Ș ș Ț ț for Romanian
//     (ROM) and Moldovan (MOL).
//   Noto Sans Arabic: ۴ ۶ ۷ (U+06F4, 06F6, 06F7) change for Urdu (URD); no
//     locl for Arabic or Persian, so ar and fa are identical.
//   Noto Sans Devanagari: ल श change for Marathi (MAR); झ ५ ८ ९ for
//     Nepali (NEP); none for Hindi.
//   Noto Sans JP: no locl for any Chinese or Korean language system.
// The document default is sr-Cyrl-RS (w:val) and ur-PK (w:bidi), so a run with
// no w:lang shows the Serbian б and the Urdu digits. The three axes:
//   w:val      Latin and Cyrillic text
//   w:bidi     complex scripts (Arabic, Devanagari)
//   w:eastAsia Han, kana, Hangul
// A. w:val.  B. w:bidi.  C. Edge tags.  D. Parity control.
const { LINE, colStart, span } = DOCX;
const W = [colStart(3), span(3, 4)];
const CYR = 'абв ббб';
const LAT = 'Şş Ţţ';
const ARB = 'ص ۴ ۶ ۷';
const DEV = 'ल श झ ५ ८ ९';
const HAN = '直骨角';
const lab = (a, b) => line(a) + line(b);
const cyr = (lang) => sample(CYR, { lang });
const row = (runs, a, b) => ({ lines: 2, left: sampleP(runs), right: lab(a, b) });
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, height: NaN, ...extra });
const rows = (list) => ({ ...tableBlock(W, list), height: list.length * 2 });

const A = [
  row(cyr(), 'no w:lang on the run', 'expect: Serbian б (document default)'),
  row(cyr({ val: 'ru-RU' }), 'w:val="ru-RU"', 'expect: default б'),
  row(cyr({ val: 'mk-MK' }), 'w:val="mk-MK"', 'expect: Macedonian б (as Serbian)'),
  row(cyr({ val: 'bg-BG' }), 'w:val="bg-BG"', 'no locl in Noto Sans: as ru-RU'),
  row(cyr({ eastAsia: 'ru-RU' }), 'w:eastAsia="ru-RU", w:val absent', 'expect: Serbian б (val inherited)'),
  row(sample(LAT, { lang: { val: 'ro-RO' } }), 'w:val="ro-RO", Ş ş Ţ ţ', 'expect: comma below (Ș ș Ț ț)'),
];
const B = [
  row(sample(ARB, { rtl: true }), 'no w:lang on the run', 'expect: Urdu ۴ ۶ ۷ (document default)'),
  row(sample(ARB, { rtl: true, lang: { bidi: 'ar-SA' } }), 'w:bidi="ar-SA"', 'expect: default ۴ ۶ ۷'),
  row(sample(ARB, { rtl: true, lang: { bidi: 'fa-IR' } }), 'w:bidi="fa-IR"', 'no locl in Noto Sans Arabic: as ar-SA'),
  row(sample(ARB, { rtl: true, lang: { val: 'ar-SA' } }), 'w:val="ar-SA", w:bidi absent', 'expect: Urdu (bidi inherited)'),
  row(sample(ARB, { rtl: true, lang: { val: 'ru-RU', eastAsia: 'zh-CN', bidi: 'ar-SA' } }), 'val ru-RU, eastAsia zh-CN, bidi ar-SA', 'expect: default ۴ ۶ ۷'),
  row(sample(DEV, { lang: { bidi: 'mr-IN' } }), 'w:bidi="mr-IN", ल श झ ५ ८ ९', 'expect: Marathi ल श; rest as hi-IN'),
  row(sample(DEV, { lang: { bidi: 'ne-NP' } }), 'w:bidi="ne-NP", ल श झ ५ ८ ९', 'expect: Nepali झ ५ ८ ९; rest as hi-IN'),
];
const C = [
  row(cyr({ val: 'x-none' }), 'w:val="x-none"', 'expect: default б (no language)'),
  row(cyr({ val: 'sr_RS' }), 'w:val="sr_RS" (ill-formed)', 'expect: ignored, Serbian б inherited'),
  row(cyr({ val: '--' }), 'w:val="--" (ill-formed)', 'expect: ignored, Serbian б inherited'),
  row(cyr({ val: 'RU-ru' }), 'w:val="RU-ru" (case variant)', 'expect: default б (tags ignore case)'),
  row(cyr({ val: 'SR-latn-RS' }), 'w:val="SR-latn-RS"', 'expect: Serbian б (language decides)'),
  row(cyr({ val: 'en-US' }), 'w:val="en-US"', 'expect: default б'),
  // zh-yue is mapped to yue since #2388. Noto Sans JP has no Chinese locl, so
  // the expected drawing is still the untagged one; only the printed
  // "deferred" is out of date. Reword it with the next Office export (a text
  // change makes the reference PDFs stale).
  row(sample(HAN, { lang: { eastAsia: 'zh-yue' } }), 'w:eastAsia="zh-yue" (extlang) 直骨角', 'expect change: none (deferred #2388)'),
];

export default {
  id: 'docx-067',
  slug: 'run-language-axes',
  format: 'docx',
  title: 'Run language axes',
  covers: [
    'word/document.xml|w:rPr>w:lang',
    'word/document.xml|w:lang@w:val',
    'word/document.xml|w:lang@w:eastAsia',
    'word/document.xml|w:lang@w:bidi',
    'word/document.xml|w:rPr>w:rtl',
    'word/styles.xml|w:rPrDefault>w:rPr',
    'word/styles.xml|w:lang@w:bidi',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-067',
      title: 'Run language axes',
      verify: [
        'Verify: each sample matches its "expect" line;',
        'w:val, w:eastAsia and w:bidi each affect only',
        'their own script; Noto Sans has no locl for bg, fa.',
      ],
    }),
    caption('A. w:val: Cyrillic б and Latin Ş ş Ţ ţ', { at: DOCX.rowLine(2), before: 0 }),
    rows(A),
    caption('B. w:bidi: Arabic ۴ ۶ ۷ and Devanagari'),
    rows(B),
    caption('C. Edge tags on w:val; extlang on w:eastAsia'),
    rows(C),
    caption('D. Parity: untagged and en-US must be identical'),
    { kind: 'p', lines: [`Şş Ţţ 0123 ábc untagged (document default sr-Cyrl-RS)`], height: NaN },
    { kind: 'p', runs: [`<w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>Şş Ţţ 0123 ábc tagged en-US (this run only)</w:t></w:r>`], height: 1 },
  ], { docLang: { val: 'sr-Cyrl-RS', bidi: 'ur-PK' } }),
};
