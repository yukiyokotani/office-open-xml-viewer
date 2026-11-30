import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { line, sample, sampleP, tableBlock } from '../lib/langspec.mjs';

// A language change inside a cluster or a word. Every row sets the same text
// twice: on the left in runs with different w:lang values, on the right as one
// untagged run. A run boundary is not a shaping boundary for a combining
// mark, a variation selector, a joiner or a joining letter, so the left
// sample must equal its copy, except in row F, where the middle run asks for
// the Serbian б (Noto Sans Cyrillic locl SRB; the glyph is 7/1000 em wider).
// Noto Sans has no emoji; a ZWJ emoji sequence has no corpus font and is
// left out. U+FE0E follows ©, which Noto Sans covers.
//   A. e + U+0301, the mark in its own run;  B. © + U+FE0E in its own run.
//   C. Arabic letters joined by ZWJ in three runs;  D. Arabic word split into
//   four runs with four w:bidi languages;  E. Devanagari conjunct क्ष split
//   into two runs, and क + virama + ZWJ + ष split into three.
//   F. An accented Latin word with a language change in the middle, and a
//   Cyrillic word whose middle б is tagged Serbian.
const { colStart, span } = DOCX;
const W = [colStart(3), span(3, 4)];
const ZWJ = '‍';
const COPY = 'untagged copy, one run';
const cell = (tagged, copy, label, copyLabel = COPY) => ({
  lines: 3,
  left: sampleP(tagged) + line(label, true),
  right: sampleP(copy) + line(copyLabel, true),
});
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, height: NaN, ...extra });
const ar = (text, bidi) => sample(text, { rtl: true, lang: bidi ? { bidi } : undefined });
const dv = (text, bidi) => sample(text, { lang: { bidi } });

const A = [
  cell(sample('caf') + sample('e', { lang: { val: 'fr-FR' } }) + sample('́', { lang: { val: 'ro-RO' } }),
    sample('café'), 'runs: caf | e fr-FR | U+0301 ro-RO'),
  cell(sample('©', { lang: { val: 'en-US' } }) + sample('︎', { lang: { val: 'ru-RU' } }) + sample(' text'),
    sample('©︎ text'), 'runs: © en-US | U+FE0E ru-RU | rest'),
];
const B = [
  cell(ar('ب', 'ar-SA') + ar(ZWJ, 'fa-IR') + ar('ب', 'ur-PK') + ar(ZWJ, 'ar-EG') + ar('ب', 'ar-SA'),
    ar(`ب${ZWJ}ب${ZWJ}ب`), 'runs: BEH ar-SA | ZWJ fa-IR | BEH ur-PK | ZWJ | BEH'),
  cell(ar('ك', 'ar-SA') + ar('ت', 'ur-PK') + ar('ا', 'fa-IR') + ar('ب', 'ar-EG'),
    ar('كتاب'), 'runs: four letters, four w:bidi languages'),
  cell(dv('क्', 'hi-IN') + dv('ष', 'mr-IN'), dv('क्ष'), 'runs: क् hi-IN | ष mr-IN'),
  cell(dv('क्', 'hi-IN') + dv(ZWJ, 'mr-IN') + dv('ष', 'ne-NP'), dv(`क्${ZWJ}ष`), 'runs: क् hi-IN | ZWJ mr-IN | ष ne-NP'),
];
const C = [
  cell(sample('bé', { lang: { val: 'ru-RU' } }) + sample('z', { lang: { val: 'sr-Cyrl-RS' } }) + sample('ier', { lang: { val: 'ru-RU' } }),
    sample('bézier'), 'runs: bé ru-RU | z sr-Cyrl-RS | ier ru-RU'),
  cell(sample('аб', { lang: { val: 'ru-RU' } }) + sample('б', { lang: { val: 'sr-Cyrl-RS' } }) + sample('бб', { lang: { val: 'ru-RU' } }),
    sample('абббб'), 'runs: аб ru-RU | б sr-Cyrl-RS | бб ru-RU',
    'untagged copy: expect middle б differs, rest same'),
];

export default {
  id: 'docx-068',
  slug: 'run-language-clusters',
  format: 'docx',
  title: 'Run language inside clusters',
  covers: [
    'word/document.xml|w:rPr>w:lang',
    'word/document.xml|w:lang@w:val',
    'word/document.xml|w:lang@w:bidi',
    'word/document.xml|w:rPr>w:rtl',
    'word/document.xml|w:p>w:r',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-068',
      title: 'Run language inside clusters',
      verify: [
        'Verify: each left sample equals the untagged copy',
        'to its right: marks stay on their base, Arabic and',
        'Devanagari stay joined; only the last row differs.',
      ],
    }),
    caption('A. Combining mark and variation selector in own runs', { at: DOCX.rowLine(2), before: 0 }),
    tableBlock(W, A),
    caption('B. Joiners, joined letters and conjuncts across runs'),
    tableBlock(W, B),
    caption('C. Language change in the middle of a word'),
    tableBlock(W, C),
  ]),
};
