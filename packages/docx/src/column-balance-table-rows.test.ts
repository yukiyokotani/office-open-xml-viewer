import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

// §17.18.77: the rows of a table over balanced columns. A column that ends
// inside the table draws the table's bottom rule and needs room for it.
beforeAll(() => initParser());

const page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/>';

/** The rows of each column, from a table of rows with `lines` 14pt lines. */
async function rowsByColumn(lines: readonly number[], columns: number, rulePt: number): Promise<number[]> {
  const width = columns === 2 ? 4000 : 2600;
  const rule = (edge: string) => `<w:${edge} w:val="single" w:sz="${rulePt * 8}" w:space="0" w:color="000000"/>`;
  const line = (text: string) => `<w:p><w:pPr><w:spacing w:line="280" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const rows = lines.map((count) => `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>`
    + `${line('r')}${line('x').repeat(count - 1)}</w:tc></w:tr>`).join('');
  const borders = rulePt > 0 ? `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(rule).join('')}</w:tblBorders>` : '';
  const { runs } = await paintedDocument(
    `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/>${borders}<w:tblLayout w:type="fixed"/></w:tblPr>`
    + `<w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>${rows}</w:tbl>`
    + `<w:p><w:pPr><w:sectPr>${page}<w:cols w:num="${columns}" w:space="425"/></w:sectPr></w:pPr></w:p><w:p><w:r><w:t>n</w:t></w:r></w:p>`,
    { section: '<w:type w:val="continuous"/>' });
  const counts = new Map<number, number>();
  for (const { text, x } of runs) if (text === 'r') counts.set(x, (counts.get(x) ?? 0) + 1);
  return [...counts.keys()].sort((a, b) => a - b).map((x) => counts.get(x)!);
}

describe('table rows over balanced columns', () => {
  // Windows Word PDFs, mode 15.
  it.each([
    [[1, 1, 1, 1, 1], 2, [3, 2]], [[1, 1, 1, 1, 1, 1, 1], 2, [4, 3]],
    [[1, 1, 1, 1, 1], 3, [2, 2, 1]], [[1, 1, 1, 1, 1, 1, 1], 3, [3, 3, 1]],
    [[2, 1, 1, 2, 1], 2, [3, 2]], [[2, 1, 1, 2, 1], 3, [2, 2, 1]], [[1, 3, 1, 1], 2, [2, 2]], [[1, 3, 1, 1], 3, [1, 1, 2]],
  ])('sets rows of %j lines over %d columns as %j', async (lines, columns, expected) => {
    expect(await rowsByColumn(lines, columns, 0.5)).toEqual(expected);
  });

  it('divides them alike with thick rules and without rules', async () => {
    expect(await rowsByColumn([1, 1, 1, 1, 1], 2, 3)).toEqual([3, 2]);
    expect(await rowsByColumn([1, 1, 1, 1, 1], 2, 0)).toEqual([3, 2]);
  });
});
