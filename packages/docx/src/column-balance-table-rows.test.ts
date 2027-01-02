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

  const words = (from: number, count: number) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>${
    Array.from({ length: count }, (_, index) => `w${String(from + index).padStart(3, '0')}`).join(' ')}</w:t></w:r></w:p>`;
  const floatingTable = (anchors: string) => {
    const row = '<w:tr><w:trPr><w:trHeight w:val="240" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>';
    return `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="100" w:rightFromText="100" ${anchors}/><w:tblW w:w="1600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>`
      + `<w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid>${row.repeat(6)}</w:tbl>`;
  };
  const sectionEnd = (columns: number, type = 'continuous') => `<w:p><w:pPr><w:sectPr><w:type w:val="${type}"/>${page}<w:cols w:num="${columns}" w:space="300"/></w:sectPr></w:pPr></w:p>`;
  /** The left edge of each text line on the first page, by column. */
  async function lineStarts(body: string, type = 'continuous') {
    const { runs } = await paintedDocument(`${body}<w:p><w:r><w:t>n</w:t></w:r></w:p>`, { section: `<w:type w:val="${type}"/>` });
    const text = runs.filter((run) => run.text.includes('w'));
    return { text, starts: [0, 1].map((column) => {
      const starts = new Map<number, number>();
      for (const { x, y } of text) if ((x > 310) === (column === 1)) starts.set(y, Math.min(x, starts.get(y) ?? x));
      return [...starts].sort(([a], [b]) => a - b).map(([, x]) => x);
    }) };
  }

  it('counts the lines a page-positioned table narrows beside it in the last column', async () => {
    // Windows Word PDFs, mode 15: the table stands in the column of its anchor,
    // beside text that only the balance brings there.
    const { starts } = await lineStarts(words(0, 90) + words(90, 90)
      + floatingTable('w:vertAnchor="page" w:horzAnchor="text" w:tblpX="1" w:tblpY="3000"') + words(180, 90) + sectionEnd(2));
    expect(starts.map((lines) => lines.length)).toEqual([17, 17]);
  });

  // word-page-table-page-registration. Left margin 72; the table is 80 wide
  // and keeps 5 from the text.
  const opening = '<w:p><w:r><w:t>s</w:t></w:r></w:p>';
  const marginTable = floatingTable('w:vertAnchor="margin" w:horzAnchor="margin" w:tblpX="1" w:tblpY="1500"');
  const fill = [0, 90, 180, 270, 360, 450].map((from) => words(from, 90)).join('');
  it.each([
    ['balanced', words(0, 90) + words(90, 90) + marginTable + words(180, 90) + sectionEnd(2), 'continuous', 'w180'],
    ['balanced, placed from the page', words(0, 90) + words(90, 90)
      + floatingTable('w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1441" w:tblpY="2940"') + words(180, 90) + sectionEnd(2), 'continuous', 'w180'],
    ['unbalanced', fill + marginTable + words(540, 90) + sectionEnd(2), 'nextPage', 'w540'],
    ['a section that starts on the page', opening + sectionEnd(1) + words(0, 90) + words(90, 90) + marginTable + words(180, 90) + sectionEnd(2), 'continuous', 'w180'],
  ])('wraps the first column around a page table anchored in the second: %s', async (_, body, type, afterTable) => {
    const { text, starts } = await lineStarts(body, type);
    expect(text.find((run) => run.text.includes(afterTable))!.x).toBeGreaterThan(310);
    expect(starts[0]!.filter((x) => x > 156)).toHaveLength(7);
    expect(new Set(starts[1]).size).toBe(1);
  });

  // Windows Word PDFs, mode 15: the margins are those of the table's section,
  // not of the one the page starts with.
  it('places a margin table from the margins of its own section and wraps there', async () => {
    const indented = page.replace('w:left="1440"', 'w:left="2880"');
    const { text } = await lineStarts(opening + sectionEnd(1) + words(0, 90) + words(90, 30) + marginTable + words(120, 30)
      + sectionEnd(1).replace(page, indented));
    const starts = [...new Set(text.map(({ x }) => Math.round(x)))].sort((a, b) => a - b);
    expect(starts[0]).toBe(144);
    expect(text.filter(({ x }) => x > 144 + 80).length).toBeGreaterThan(0);
    expect(text.filter(({ x, y }) => x < 144 + 80 && y > 72 + 75 + 12 && y < 72 + 75 + 72)).toEqual([]);
  });

  it('divides them alike with thick rules and without rules', async () => {
    expect(await rowsByColumn([1, 1, 1, 1, 1], 2, 3)).toEqual([3, 2]);
    expect(await rowsByColumn([1, 1, 1, 1, 1], 2, 0)).toEqual([3, 2]);
  });

  // word-page-table-page-registration, §17.18.77. Two columns of `above`
  // lines, `below` lines of one column, a table `topPt` below the top margin.
  it.each([
    ['stays where the balance above makes room for it', 30, 20, 360, [15, 15], 1],
    ['leaves the columns balanced without it when it moves on', 8, 46, 0, [4, 4], 2],
  ])('a margin table at the page end %s', async (_, above, below, topPt, columns, pages) => {
    const lines = (count: number) => Array.from({ length: count }, (__, index) => words(index, 1)).join('');
    const wide = floatingTable(`w:vertAnchor="margin" w:horzAnchor="margin" w:tblpX="1" w:tblpY="${topPt * 20 || 1}"`).replaceAll('1600', '9200');
    const { layout } = await paintedDocument(lines(above - 1) + sectionEnd(2).replace('<w:pPr>', '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>')
      .replace('</w:p>', '<w:r><w:t>m</w:t></w:r></w:p>') + lines(below) + wide + words(0, 1), { section: '<w:type w:val="continuous"/>' });
    const inColumn = (column: number) => layout.pages[0]!.layers.body.slice(0, above)
      .filter(({ flowDomainId }) => flowDomainId.endsWith(`column:${column}`)).length;
    expect([inColumn(0), inColumn(1)]).toEqual(columns);
    expect(layout.pages.length).toBe(pages);
  });
});
