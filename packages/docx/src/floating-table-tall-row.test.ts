import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// Rows of a floating table (§17.4.57) go on over the page end like any other
// (§17.4.6): a page of 100pt of text, lines of 10pt, by default a row of 25 lines.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const names = (prefix: string, from: number, to: number) => (
  Array.from({ length: to - from }, (_, index) => `${prefix}${from + index}`));
const context = {
  font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => ({
    width: text.length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
  }),
} as unknown as CanvasRenderingContext2D;

/** The body of each page: the row, with `trPr`, below `before` lines of text. */
function bodies(before: number, vertAnchor: string, tblpY: number, mode: number | 'plain', trPr = '', vMerge = '', content = names('L', 0, 25).map(para).join('')): string[] {
  return tableBodies(before, vertAnchor, tblpY, mode, `<w:tr><w:trPr>${trPr}</w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${vMerge}</w:tcPr>${content}</w:tc></w:tr>`);
}
const cell = (lines: string[], vMerge = '') => (
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${vMerge}</w:tcPr>${lines.map(para).join('')}</w:tc>`);
function tableBodies(before: number, vertAnchor: string, tblpY: number, mode: number | 'plain', rows: string, note?: string): string[] {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="t" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>${note === undefined ? '' : '<Relationship Id="f" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'}</Relationships>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${w}"><w:footnote w:id="1">${note ?? ''}</w:footnote></w:footnotes>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${names('B', 0, before).map(para).join('')}<w:tbl><w:tblPr>
      <w:tblpPr w:vertAnchor="${vertAnchor}" w:horzAnchor="margin" w:tblpX="0" w:tblpY="${tblpY}"/><w:tblW w:w="2000" w:type="dxa"/><w:tblLayout w:type="fixed"/>
      </w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>${note === undefined ? para('AFTER') : '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'}
      <w:sectPr><w:pgSz w:w="6000" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode === 'plain' ? 15 : mode}"/></w:compat></w:settings>`],
  ]);
  const parsed = JSON.parse(new TextDecoder().decode(parse_docx(bytes)));
  if (mode === 'plain') parsed.settings.__plainTableRowPagination = true;
  const { document } = normalizeInternalDocumentModel(parsed);
  const { pages } = layoutDocument(document, createLayoutServices(document, { measureContext: context, allowFootnoteContinuation: note !== undefined }), { currentDateMs: 0 });
  return pages.map((page) => JSON.stringify(note === undefined ? page.layers.body : page.layers.notes));
}
const linesOf = (body: string) => [...body.matchAll(/"kind":"text"[^{}]*?"text":"(L\d+)"/g)].map((match) => match[1]!);
const rowLines = (...args: Parameters<typeof bodies>) => bodies(...args).map(linesOf);

it.each([14, 15].flatMap((mode) => [
  [mode, 'at the page top', 0, 'text', 0, [10, 20]],
  [mode, 'below six lines', 6, 'text', 0, [4, 14, 24]],
  [mode, '60pt down the page', 1, 'page', 1200, [6, 16]],
] as const))('goes on over the pages once (mode %s, %s)', (mode, _name, before, anchor, y, cuts) => {
  const edges = [0, ...cuts, 25];
  expect(rowLines(before, anchor, y, mode).slice(0, edges.length - 1))
    .toEqual(cuts.map((cut, index) => names('L', edges[index]!, cut)).concat([names('L', cuts.at(-1)!, 25)]));
});

const height = (rule: string, pt: number) => `<w:trHeight w:val="${pt * 20}" w:hRule="${rule}"/>`;
/** The lines per page and the top of the page's table. */
const placed = (...args: Parameters<typeof bodies>) => bodies(...args).map((body) => {
  const table = (JSON.parse(body) as { kind: string; flowBounds: { yPt: number } }[]).find((node) => node.kind === 'table');
  return [linesOf(body).length, table ? Math.round(table.flowBounds.yPt) : null];
});

// WORD_FLOATING_TABLE_TALL_ROW: six lines of text on a page of 20-120pt, 140pt tall.
it.each([
  ['cantSplit', 15, '<w:cantSplit/>', [[4, 80], [10, 20], [10, 20], [1, 20]]],
  ['cantSplit', 14, '<w:cantSplit/>', [[0, null], [25, 20]]],
  ['atLeast', 15, height('atLeast', 250), [[0, null], [10, 20], [10, 20], [5, 20]]],
  ['atLeast', 14, height('atLeast', 250), [[0, null], [25, 20]]],
  ['exact', 15, height('exact', 130), [[0, null], [25, 10]]],
  ['exact', 15, height('exact', 250), [[0, null], [25, 0]]],
  ['exact', 14, height('exact', 130), [[0, null], [25, 20]]],
] as const)('places a tall %s row by mode %s', (_name, mode, trPr, expected) => {
  expect(placed(6, 'text', 0, mode, trPr)).toEqual(expected);
});

// The setting of a producer without Word's row rules.
it.each([
  ['cantSplit', '<w:cantSplit/>', [[0, null], [25, 20]]],
  ['atLeast', height('atLeast', 250), [[4, 80], [10, 20], [10, 20], [1, 20]]],
  ['exact', height('exact', 250), [[4, 80], [10, 20], [10, 20], [1, 20]]],
] as const)('places a tall %s row under the producer setting as before', (_name, trPr, expected) => {
  expect(placed(6, 'text', 0, 'plain', trPr)).toEqual(expected);
});

it('raises a page-anchored cantSplit row before mode 15 and cuts it in mode 15', () => {
  expect(placed(1, 'page', 1200, 14, '<w:cantSplit/>')).toEqual([[25, 0]]);
  expect(placed(1, 'page', 1200, 15, '<w:cantSplit/>').map(([lines]) => lines)).toEqual([6, 10, 9]);
});

it('cuts a tall cantSplit row that opens a vertical merge', () => {
  expect(rowLines(0, 'text', 0, 14, '<w:cantSplit/>', '<w:vMerge w:val="restart"/>').map((lines) => lines.length)).toEqual([10, 10, 5]);
});

// WORD_MERGED_CELL_PAGE_CUT and WORD_FLOATING_TABLE_CANT_SPLIT: five lines left.
const mergedRows = (trPr: string) => [1, 2, 3].map((row) => `<w:tr><w:trPr>${trPr}</w:trPr>${
  row === 1 ? cell(names('L', 0, 8), '<w:vMerge w:val="restart"/>') : cell([''], '<w:vMerge/>')}${cell([`R${row}`])}</w:tr>`).join('');
it.each([
  ['', 14, ['L0 R1 L1 R2 L2 R3 L3 L4', 'L5 L6 L7']],
  ['', 15, ['L0 R1 L1 R2 L2 R3 L3 L4', 'L5 L6 L7']],
  ['<w:cantSplit/>', 14, ['L0 R1 L1 R2', 'L2 R3 L3 L4 L5 L6 L7']],
  ['<w:cantSplit/>', 15, ['L0 R1 L1 R2 L2 R3 L3 L4', 'L5 L6 L7']],
])('cuts a merged cell beside its rows (%s, mode %s)', (trPr, mode, expected) => {
  const shown = tableBodies(5, 'text', 0, mode, mergedRows(trPr)).map((body) => (
    [...body.matchAll(/"kind":"text"[^{}]*?"text":"([LR]\d+)"/g)].map((match) => match[1]!).sort()));
  expect(shown).toEqual(expected.map((page) => page.split(' ').sort()));
});

it.each([
  [14, [0, 8]],
  [15, [5, 3]],
])('keeps a cantSplit row of eight lines whole before mode 15 only (mode %s)', (mode, expected) => {
  const row = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(names('L', 0, 8))}</w:tr>`;
  expect(tableBodies(5, 'text', 0, mode, row).map((body) => linesOf(body).length)).toEqual(expected);
});

// WORD_FLOATING_TABLE_MOVES_WITH_OFFSET: a page of 20-120pt.
const line = (text: string) => `<w:tr>${cell([text])}</w:tr>`;
it.each([
  ['moves with its offset', 10, 30, [null, 50]],
  ['is cut and goes on at the text top', 6, 30, [110, 20]],
  ['starts at the text top where the offset leaves no room', 10, 200, [null, 20]],
])('a table with text above it %s', (_name, before, offset, tops) => {
  const pages = tableBodies(before, 'text', offset * 20, 15, line('L0') + line('L1')).map((body) => (
    (JSON.parse(body) as { kind: string; flowBounds: { yPt: number } }[]).find((node) => node.kind === 'table')?.flowBounds.yPt ?? null));
  expect(pages.slice(0, 2)).toEqual(tops);
});

// The nested floating table fills the cell, so the text after it goes below
// it, past the page end: the row is cut above that text, which takes the
// nested table to the next page with it.
it.each([14, 15].flatMap((mode) => [[mode, 0], [mode, 6]] as const))(
  'cuts a row above a nested floating table taller than the page (mode %s, below %s lines)', (mode, before) => {
    const nested = `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="0" w:tblpY="0"/><w:tblW w:w="2000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${names('N', 0, 12).map(para).join('')}</w:tc></w:tr></w:tbl>`;
    const content = `${para('L0')}${para('L1')}${nested}${para('L2')}${para('L3')}`;
    const pages = bodies(before, 'text', 0, mode, '', '', content);
    expect(pages.map(linesOf)).toEqual([['L0', 'L1'], ['L2'], ['L3']]);
    expect(pages.map((body) => body.includes('"text":"N0"'))).toEqual([false, true, false]);
  });

// WORD_ROTATED_CELL_BROKEN_ROW: rotated lines run along the part of the row on their page.
const rotated = cell(['w0 w1 w2 w3 w4 w5 w6 w7'], '<w:textDirection w:val="btLr"/>');
/** The line length and the cell height of each rotated cell with text. */
const rotatedCells = (body: string) => {
  const found: number[][] = [];
  JSON.parse(body, (_key, value) => {
    if (value?.verticalText && value.blocks?.length > 0) found.push([value.contentBounds.widthPt, value.flowBounds.heightPt]);
    return value;
  });
  return found;
};
it.each([
  ['a cantSplit row cut in mode 15', 8,
    `<w:tr><w:trPr><w:cantSplit/></w:trPr>${rotated}${cell(names('L', 0, 8))}</w:tr>`, [[[20, 20]], []]],
  ['a row below a merged cell that goes on', 7,
    `<w:tr>${cell(names('L', 0, 8), '<w:vMerge w:val="restart"/>')}${cell(['x'])}</w:tr><w:tr>${cell([''], '<w:vMerge/>')}${cell(['x'])}</w:tr>
     <w:tr>${rotated}${cell(names('L', 10, 20))}</w:tr>`, [[], [[50, 50]], []]],
])('lays rotated text along %s', (_name, before, rows, expected) => {
  expect(tableBodies(before, 'text', 0, 15, rows).map(rotatedCells)).toEqual(expected);
});

it('lays rotated text along the part of a footnote table row', () => {
  const note = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
    <w:tr>${rotated}${cell(names('N', 0, 14))}</w:tr></w:tbl>${para('END')}`;
  const parts = tableBodies(0, 'text', 0, 15, `<w:tr>${cell(['x'])}</w:tr>`, note).flatMap(rotatedCells);
  expect(parts).toEqual([[80, 80]]);
});
