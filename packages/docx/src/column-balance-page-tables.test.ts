import { beforeAll, expect, it, vi } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

let balances = 0;
vi.mock('./layout/column-balance-frontier.js', async (original) => {
  const actual = await original<typeof import('./layout/column-balance-frontier.js')>();
  const exactRetainedColumnBalanceTarget: typeof actual.exactRetainedColumnBalanceTarget = (...args) => {
    balances += 1;
    return actual.exactRetainedColumnBalanceTarget(...args);
  };
  return { ...actual, exactRetainedColumnBalanceTarget };
});
beforeAll(() => initParser());

const exact = '<w:pPr><w:spacing w:line="240" w:lineRule="exact"/>';
const line = (text: string) => `<w:p>${exact}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const end = (columns: number) => `<w:p>${exact}<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/>`
  + `<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="${columns}" w:space="300"/></w:sectPr></w:pPr></w:p>`;
const table = (index: number, vertical = 'margin', topTwips = 1200 + Math.floor(index / 8) * 800) => `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="${vertical}" w:horzAnchor="margin" w:tblpX="${1 + (index % 8) * 1000}" w:tblpY="${topTwips}"/>`
  + '<w:tblW w:w="600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/></w:tblGrid>'
  + '<w:tr><w:trPr><w:trHeight w:val="240" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="600" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
const sections = Array.from({ length: 4 }, () => line('h') + end(1)
  + Array.from({ length: 12 }, () => line('word word word')).join('') + end(2)).join('');

it('balances the columns beside page tables once the tables are settled, not after each one', async () => {
  const count = async (tables: number) => {
    balances = 0;
    const { layout } = await paintedDocument(
      sections + Array.from({ length: tables }, (_, index) => table(index) + line('t')).join('') + line('n'),
      { section: '<w:type w:val="continuous"/>' },
    );
    expect(layout.pages).toHaveLength(1);
    return balances;
  };
  const few = await count(5);
  expect(await count(15) - few).toBeLessThan(5);
});

it('wraps the columns above around every table placed from its paragraph', async () => {
  const { layout } = await paintedDocument(
    sections + [0, 1, 2].map((index) => table(index, 'text', -4000) + line('t')).join('') + line('n'),
    { section: '<w:type w:val="continuous"/>' },
  );
  const body = layout.pages[0]!.layers.body;
  const tables = body.filter((node) => node.kind === 'table').map(({ flowBounds }) => flowBounds);
  expect(tables).toHaveLength(3);
  // A word can end with a space that reaches under the table.
  const spacePt = 6;
  const covered = body.flatMap((node) => (node.kind === 'paragraph' ? node.lines : [])).flatMap((laidOut) => (
    laidOut.placements.filter((placement) => placement.kind === 'text' && tables.some((box) => (
      laidOut.bounds.yPt + 1 < box.yPt + box.heightPt && laidOut.bounds.yPt + laidOut.bounds.heightPt - 1 > box.yPt
      && placement.bounds.xPt + 1 < box.xPt + box.widthPt && placement.bounds.xPt + placement.bounds.widthPt - spacePt > box.xPt)))));
  expect(covered).toEqual([]);
});
