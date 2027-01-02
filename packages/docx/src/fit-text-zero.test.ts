// §17.3.2.14 w:fitText of a width that holds nothing.
import { beforeAll, expect, it } from 'vitest';
import { groupFitTextRegions } from './fit-text.js';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const run = (text: string, properties: string) => `<w:r><w:rPr>${properties}</w:rPr><w:t>${text}</w:t></w:r>`;
const fit = (value: number) => `<w:fitText w:val="${value}" w:id="4"/>`;

it.each([false, true])('a run fitted into no width is painted at its own (vertical section: %s)', async (vertical) => {
  for (const text of ['abcd', '漢字漢字', '漢']) for (const other of ['', '<w:spacing w:val="40"/>', '<w:w w:val="50"/>']) {
    const glyphs = async (properties: string) => (await paintedDocument(
      `<w:p>${run('x', '')}${run(text, other + properties)}${run('y', '')}</w:p>`, { vertical })).glyphs;
    const plain = await glyphs('');
    expect(plain.length).toBeGreaterThan(2);
    for (const value of [0, -20]) expect(await glyphs(fit(value))).toEqual(plain);
  }
});

it('such a run belongs to no region', () => {
  const member = (fitTextValTwips: number) => ({ fitTextValTwips, fitTextId: 4, charCount: 2, naturalWidthPx: 20 });
  expect(groupFitTextRegions([member(800), member(0), member(800)], 1).map(({ start, end }) => [start, end])).toEqual([[0, 1], [2, 3]]);
});
