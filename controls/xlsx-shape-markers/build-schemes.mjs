// Self-made control: every ST_TextAutonumberScheme in PowerPoint. Run: node controls/xlsx-shape-markers/build-schemes.mjs
import { writeFileSync } from 'node:fs';
import { field, header, pptxPackage, textBox } from '../../tests/corpus/lib/pptx.mjs';
import { zipStored } from '../../tests/corpus/lib/zip.mjs';

const SCHEMES = `alphaLcParenBoth alphaUcParenBoth alphaLcParenR alphaUcParenR alphaLcPeriod alphaUcPeriod
arabicParenBoth arabicParenR arabicPeriod arabicPlain romanLcParenBoth romanUcParenBoth
romanLcParenR romanUcParenR romanLcPeriod romanUcPeriod circleNumDbPlain circleNumWdBlackPlain
circleNumWdWhitePlain arabicDbPeriod arabicDbPlain ea1ChsPeriod ea1ChsPlain ea1ChtPeriod
ea1ChtPlain ea1JpnChsDbPeriod ea1JpnKorPlain ea1JpnKorPeriod arabic1Minus arabic2Minus
hebrew2Minus thaiAlphaPeriod thaiAlphaParenR thaiAlphaParenBoth thaiNumPeriod thaiNumParenR
thaiNumParenBoth hindiAlphaPeriod hindiNumPeriod hindiNumParenR hindiAlpha1Period`.split(/\s+/);
const VALUES = [1, 2, 9, 10, 11, 20, 21, 23, 27, 28, 45, 53, 99, 100, 101, 110, 1234];
const rPr = (tag, inner = '') => `<a:${tag} lang="en-GB" sz="800">${inner}</a:${tag}>`;
const p = (pPr, text) => ({ xml: `<a:p>${pPr}<a:r>${rPr('rPr')}<a:t>${text}</a:t></a:r></a:p>` });
const box = (scheme, i) => textBox(10 + i, scheme, field(1 + (i % 6) * 2, 2 + (i % 6) * 2, i < 6 ? 1 : 3, i < 6 ? 2 : 4), [
  p('<a:pPr><a:buNone/></a:pPr>', scheme),
  ...VALUES.map((v) => p(`<a:pPr marL="685800" indent="-685800"><a:buAutoNum type="${scheme}" startAt="${v}"/></a:pPr>`, `is ${v}`)),
]);
const pages = [];
for (let i = 0; i < SCHEMES.length; i += 12) pages.push(SCHEMES.slice(i, i + 12).map((s, k) => box(s, k)));
const [first, ...slides] = pages;
writeFileSync(new URL('p2-schemes.pptx', import.meta.url), zipStored(pptxPackage(first, { slides })));
