// Self-made control: where the letter schemes begin anew, and East Asian numbers by run language.
// Run: node controls/xlsx-shape-markers/build-scheme-limits.mjs
import { writeFileSync } from 'node:fs';
import { field, pptxPackage, textBox } from '../../tests/corpus/lib/pptx.mjs';
import { zipStored } from '../../tests/corpus/lib/zip.mjs';

const p = (pPr, text, lang) => ({ xml: `<a:p>${pPr}<a:r><a:rPr lang="${lang}" altLang="en-US" sz="800"/><a:t>${text}</a:t></a:r></a:p>` });
const box = (scheme, values, lang, i) => textBox(10 + i, `${scheme} ${lang}`, field(1 + (i % 4) * 3, 3 + (i % 4) * 3, i < 4 ? 1 : 3, i < 4 ? 2 : 4), [
  p('<a:pPr><a:buNone/></a:pPr>', `${scheme} ${lang}`, lang),
  ...values.map((v) => p(`<a:pPr marL="1828800" indent="-1828800"><a:buAutoNum type="${scheme}" startAt="${v}"/></a:pPr>`, `is ${v}`, lang)),
]);
const LIMITS = [131, 148, 157, 169, 197, 261, 295, 391, 392, 393, 589, 779, 780, 781, 1177];
const limits = ['alphaUcPeriod', 'arabic1Minus', 'arabic2Minus', 'hebrew2Minus', 'thaiAlphaPeriod', 'hindiAlphaPeriod', 'hindiAlpha1Period']
  .map((scheme, i) => box(scheme, LIMITS, 'en-GB', i));
// The two hindiAlpha1 numbers that 17 values of p2 left open.
limits.push(box('hindiAlpha1Period', [28, 29, 30, 31, 34, 35], 'hi-IN', 7));
const slides = ['ja-JP', 'zh-CN', 'zh-TW', 'ko-KR'].map((lang) => [
  'ea1ChsPeriod', 'ea1ChtPeriod', 'ea1JpnKorPeriod', 'ea1JpnChsDbPeriod', 'circleNumDbPlain', 'circleNumWdWhitePlain', 'arabicDbPeriod', 'alphaLcPeriod',
].map((scheme, i) => box(scheme, [1, 9, 10, 11, 20, 21, 100, 101], lang, i)));
writeFileSync(new URL('p3-scheme-limits.pptx', import.meta.url), zipStored(pptxPackage(limits, { slides })));
