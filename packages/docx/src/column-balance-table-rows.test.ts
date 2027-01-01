import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

// §17.18.77: the rows of a table over balanced columns. A column that ends
// inside the table draws the table's bottom rule and needs room for it.
beforeAll(() => initParser());

const page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/>';

/** The rows of each column, from a table of rows with `lines` 14pt lines, all
 * rules `rulePt` wide but the bottom one of the table or of the last row. */
async function rowsByColumn(lines: readonly number[], columns: number, rulePt: number,
  bottomPt: Readonly<{ table?: number; lastRow?: number }> = {},
  options: Readonly<{ mark?: string; cellSpacingPt?: number; keepNext?: true }> = {}): Promise<number[]> {
  const width = columns === 2 ? 4000 : 2600;
  const rule = (edge: string, widthPt = rulePt) => `<w:${edge} w:val="single" w:sz="${widthPt * 8}" w:space="0" w:color="000000"/>`;
  const line = (text: string) => `<w:p><w:pPr>${options.keepNext ? '<w:keepNext/>' : ''}<w:spacing w:line="280" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const rows = lines.map((count, index) => `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>`
    + `${bottomPt.lastRow !== undefined && index === lines.length - 1 ? `<w:tcBorders>${rule('bottom', bottomPt.lastRow)}</w:tcBorders>` : ''}</w:tcPr>`
    + `${line('r')}${line('x').repeat(count - 1)}</w:tc></w:tr>`).join('');
  const borders = rulePt > 0 ? `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((edge) => rule(edge, edge === 'bottom' ? bottomPt.table : undefined)).join('')}</w:tblBorders>` : '';
  const { runs } = await paintedDocument(
    `${options.keepNext ? `<w:p><w:r><w:t>p</w:t></w:r></w:p><w:p><w:pPr><w:sectPr>${page}</w:sectPr></w:pPr></w:p>${line('h')}` : ''}<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/>${options.cellSpacingPt ? `<w:tblCellSpacing w:w="${options.cellSpacingPt * 20}" w:type="dxa"/>` : ''}${borders}<w:tblLayout w:type="fixed"/></w:tblPr>`
    + `<w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>${rows}</w:tbl>`
    + `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${page}<w:cols w:num="${columns}" w:space="425"/></w:sectPr></w:pPr>${options.mark ?? ''}</w:p><w:p><w:r><w:t>n</w:t></w:r></w:p>`,
    { section: '<w:type w:val="continuous"/>' });
  const pitchPt = (468 + 21.25) / columns;
  const counts: number[] = [];
  for (const { text, x } of runs) if (text === 'r') {
    const column = Math.floor((x - 60) / pitchPt);
    while (counts.length <= column) counts.push(0);
    counts[column]! += 1;
  }
  return counts;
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

  it('counts the rule drawn under the row a column ends with', async () => {
    // A heavy rule under a total row closes the last column only (Windows
    // Word PDFs, mode 15, like the table's heavy bottom border below).
    expect(await rowsByColumn([1, 1, 1, 1, 1, 1], 2, 0.5, { lastRow: 6 })).toEqual([3, 3]);
    expect(await rowsByColumn([1, 1, 1, 1], 3, 0.5, { lastRow: 6 })).toEqual([2, 1, 1]);
    // A heavy bottom border of the table closes every column but the last,
    // whose row has a thin one of its own.
    expect(await rowsByColumn([1, 1, 1, 1, 1, 1], 2, 0.5, { table: 6, lastRow: 0.5 })).toEqual([3, 3]);
  });

  // Windows Word PDFs, mode 15 (WORD_SECTION_MARK_OUTSIDE_BALANCE).
  it('leaves the line of an empty section mark out of the balance', async () => {
    expect(await rowsByColumn([1, 1, 1, 1, 1, 1, 1, 1], 2, 0.5, { lastRow: 6 })).toEqual([4, 4]);
    expect(await rowsByColumn([1, 1, 1, 1, 1, 1], 2, 0.5, { lastRow: 6 }, { mark: '<w:r><w:t>m</w:t></w:r>' })).toEqual([4, 2]);
  });

  it('keeps rows kept with the mark in the first column', async () => {
    // keep-rows-balance control: a heading, the rows and the line of the mark are one block.
    expect(await rowsByColumn([1, 1, 1, 1], 2, 0.5, {}, { keepNext: true })).toEqual([4]);
  });

  it('counts the cell spacing below the row a column ends with', async () => {
    // The first column needs its two rows and the outer half of the spacing.
    expect(await rowsByColumn([1, 1, 1, 1], 2, 0, {}, { cellSpacingPt: 8 })).toEqual([2, 2]);
    expect(await rowsByColumn([1, 1, 1, 1], 2, 0.5, {}, { cellSpacingPt: 8 })).toEqual([2, 2]);
  });

  it('counts the cell spacing above the row a column starts with', async () => {
    expect(await rowsByColumn([1, 1, 1, 1, 1], 2, 0, {}, { cellSpacingPt: 8 })).toEqual([3, 2]);
    expect(await rowsByColumn([1, 1, 1, 1, 1, 1, 1, 1], 3, 6, {}, { cellSpacingPt: 8 })).toEqual([3, 3, 2]);
  });

  it('keeps the line of an empty section mark below a floating table', async () => {
    const { runs } = await paintedDocument(
      '<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="3000" w:tblpY="4000"/><w:tblW w:w="2600" w:type="dxa"/></w:tblPr>'
      + '<w:tblGrid><w:gridCol w:w="2600"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>'
      + `<w:p><w:pPr><w:sectPr>${page}<w:cols w:num="2" w:space="425"/></w:sectPr></w:pPr></w:p><w:p><w:r><w:t>n</w:t></w:r></w:p>`,
      { section: '<w:type w:val="continuous"/>' });
    expect(runs.find(({ text }) => text === 'n')!.y).toBeCloseTo(82, 5);
  });

  /** The text runs of 270 words over two columns, with a six-row table placed
   * after the first 180 by `anchors`. */
  async function wordsBesideTable(anchors: string) {
    const words = (from: number, count: number) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>${
      Array.from({ length: count }, (_, index) => `w${String(from + index).padStart(3, '0')}`).join(' ')}</w:t></w:r></w:p>`;
    const row = '<w:tr><w:trPr><w:trHeight w:val="240" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>';
    const { runs } = await paintedDocument(words(0, 90) + words(90, 90)
      + `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="100" w:rightFromText="100" ${anchors} w:tblpX="1"/><w:tblW w:w="1600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>`
      + `<w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid>${row.repeat(6)}</w:tbl>${words(180, 90)}`
      + `<w:p><w:pPr><w:sectPr>${page}<w:cols w:num="2" w:space="300"/></w:sectPr></w:pPr></w:p><w:p><w:r><w:t>n</w:t></w:r></w:p>`,
      { section: '<w:type w:val="continuous"/>' });
    return runs.filter(({ text }) => text.includes('w'));
  }

  it('counts the lines a page-positioned table narrows beside it in the last column', async () => {
    // Windows Word PDFs, mode 15: the table stands in the column of its anchor,
    // beside text that only the balance brings there.
    const runs = await wordsBesideTable('w:vertAnchor="page" w:horzAnchor="text" w:tblpY="3000"');
    const lines = [0, 1].map((column) => new Set(runs.filter(({ x }) => (x > 310) === (column === 1)).map(({ y }) => y)).size);
    expect(lines).toEqual([17, 17]);
  });

  it.each(['margin', 'page'])('wraps the first column around a margin table anchored in the second (%s)', async (vertical) => {
    // word-page-anchor-region-registration
    const runs = await wordsBesideTable(`w:vertAnchor="${vertical}" w:horzAnchor="margin" w:tblpY="${vertical === 'page' ? 2940 : 1500}"`);
    const columnLines = [0, 1].map((column) => {
      const starts = new Map<number, number>();
      for (const { x, y } of runs) if ((x > 310) === (column === 1)) starts.set(y, Math.min(x, starts.get(y) ?? x));
      return [...starts].sort(([a], [b]) => a - b).map(([, x]) => x);
    });
    // The word after the table starts the second column.
    expect(runs.find(({ text }) => text.includes('w180'))!.x).toBeGreaterThan(310);
    expect(columnLines.map((starts) => starts.length)).toEqual([17, 17]);
    // Left margin 72, table 80 and 5 beside it.
    expect(columnLines[0]!.filter((x) => x > 156)).toHaveLength(7);
    expect(new Set(columnLines[1]).size).toBe(1);
  });

  it('divides them alike with thick rules and without rules', async () => {
    expect(await rowsByColumn([1, 1, 1, 1, 1], 2, 3)).toEqual([3, 2]);
    expect(await rowsByColumn([1, 1, 1, 1, 1], 2, 0)).toEqual([3, 2]);
  });
});
