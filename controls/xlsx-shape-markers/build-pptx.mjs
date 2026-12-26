// Self-made control for list numbers across levels in PowerPoint. Run: node controls/xlsx-shape-markers/build-pptx.mjs
import { writeFileSync } from 'node:fs';
import { field, header, pptxPackage, textBox } from '../../tests/corpus/lib/pptx.mjs';
import { zipStored } from '../../tests/corpus/lib/zip.mjs';

const DOT = '<a:buChar char="•"/>';
const num = (type = 'arabicPeriod', start) => `<a:buAutoNum type="${type}"${start ? ` startAt="${start}"` : ''}/>`;
const p = (lvl, bu, text) => ({
  xml: `<a:p><a:pPr${lvl ? ` lvl="${lvl}"` : ''} marL="${(lvl + 1) * 342900}" indent="-342900">${bu || '<a:buNone/>'}</a:pPr>`
    + (text ? `<a:r><a:rPr lang="en-GB" sz="1200"/><a:t>${text}</a:t></a:r>` : '<a:endParaRPr lang="en-GB" sz="1200"/>') + '</a:p>',
});
const boxes = [
  [p(0, num(), 'level 1'), p(1, DOT, 'bullet, level 2'), p(0, num(), 'level 1 after it'), p(1, '', 'plain, level 2'), p(0, num(), 'level 1 after it'), p(0, DOT, 'bullet, level 1'), p(0, num(), 'level 1 after it'), p(0, '', 'plain, level 1'), p(0, num(), 'level 1 after it')],
  [p(0, num(), 'level 1'), p(1, num(), 'level 2'), p(1, num(), 'level 2'), p(0, num(), 'level 1'), p(1, num(), 'level 2, second visit'), p(2, num(), 'level 3'), p(1, num(), 'level 2'), p(0, num(), 'level 1')],
  [p(0, num(), 'one'), p(0, num(), 'next'), p(0, num('alphaLcParenR'), 'other scheme'), p(0, num(), 'first scheme again'), p(0, num('arabicPeriod', 5), 'startAt 5'), p(0, num('arabicPeriod', 5), 'startAt 5'), p(0, num(), 'no startAt'), p(0, '', ''), p(0, num(), 'after an empty plain one'), p(0, num(), ''), p(0, num(), 'after an empty numbered one')],
  [p(1, num(), 'level 2 first'), p(0, num(), 'level 1'), p(1, num(), 'level 2'), p(1, DOT, 'bullet, level 2'), p(1, num(), 'level 2 after it'), p(0, DOT, 'bullet, level 1'), p(1, num(), 'level 2 after it')],
];
const parts = pptxPackage([
  header({ id: 'p1-numbers', title: 'List numbers across levels', verify: ['The number of every item.'] }),
  ...boxes.map((paras, i) => textBox(10 + i, `Box ${i + 1}`, field(1 + i * 3, 3 + i * 3, 2, 4), paras)),
]);
writeFileSync(new URL('p1-numbers.pptx', import.meta.url), zipStored(parts));
