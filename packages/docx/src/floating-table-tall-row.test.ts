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
function tableBodies(before: number, vertAnchor: string, tblpY: number, mode: number | 'plain', rows: string, note?: string, section = ''): string[] {
  return documentBodies(`${names('B', 0, before).map(para).join('')}<w:tbl><w:tblPr>
      <w:tblpPr w:vertAnchor="${vertAnchor}" w:horzAnchor="margin" w:tblpX="0" w:tblpY="${tblpY}"/><w:tblW w:w="2000" w:type="dxa"/><w:tblLayout w:type="fixed"/>
      </w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>${note === undefined ? para('AFTER') : '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'}
      <w:sectPr><w:pgSz w:w="6000" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>${section}</w:sectPr>`, mode, note);
}
function documentBodies(content: string, mode: number | 'plain', note?: string, layer: 'body' | 'notes' = note === undefined ? 'body' : 'notes'): string[] {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="t" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>${note === undefined ? '' : '<Relationship Id="f" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'}</Relationships>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${w}"><w:footnote w:id="1">${note ?? ''}</w:footnote></w:footnotes>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${content}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode === 'plain' ? 15 : mode}"/></w:compat></w:settings>`],
  ]);
  const parsed = JSON.parse(new TextDecoder().decode(parse_docx(bytes)));
  if (mode === 'plain') parsed.settings.__plainTableRowPagination = true;
  const { document } = normalizeInternalDocumentModel(parsed);
  const { pages } = layoutDocument(document, createLayoutServices(document, { measureContext: context, allowFootnoteContinuation: note !== undefined }), { currentDateMs: 0 });
  return pages.map((page) => JSON.stringify(page.layers[layer]));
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

/** A nested floating table `width` twips wide and at least `heightPt` high. */
const nestedFloat = (anchor: string, y: number, width: number, heightPt: number) => `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="${anchor}" w:horzAnchor="text" w:tblpX="1" w:tblpY="${y}"/><w:tblW w:w="${width}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
  <w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid><w:tr><w:trPr>${height('atLeast', heightPt)}</w:trPr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${para('N0')}</w:tc></w:tr></w:tbl>`;
const wordsOf = (body: string) => [...body.matchAll(/"kind":"text"[^{}]*?"text":"([^"]*)"/g)]
  .flatMap((match) => match[1]!.match(/L\d+/g) ?? []);

// The lines beside the nested table are short. Counted on in the lines the
// paragraph has without it, as the next page has them, they skipped text or
// were past the end.
it.each([40, 60])('goes on with a paragraph of %s words cut beside a nested floating table', (count) => {
  const text = names('L', 10, 10 + count);
  const pages = bodies(0, 'margin', 1, 15, '', '<w:gridSpan w:val="2"/>', `${nestedFloat('page', 300, 1000, 100)}${para(text.join(' '))}`).map(wordsOf);
  expect(pages[0]!.length).toBeLessThan(count);
  expect(pages.flat()).toEqual(text);
});

// On page viii the paragraph has more lines than on page ix.
it('goes on with a paragraph whose PAGE fields give it fewer lines on the next page', () => {
  const text = names('L', 10, 40);
  const fields = text.map((word) => `<w:r><w:t xml:space="preserve">${word} </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> </w:t></w:r>`).join('');
  const pages = tableBodies(0, 'text', 0, 15, `<w:tr><w:tc><w:tcPr><w:tcW w:w="1100" w:type="dxa"/></w:tcPr><w:p>${fields}</w:p></w:tc></w:tr>`,
    undefined, '<w:pgNumType w:fmt="lowerRoman" w:start="8"/>').map(wordsOf);
  expect(pages.flat()).toEqual(text);
});

// On page ix the paragraph has as many lines as on page viii, broken elsewhere.
it('goes on with a paragraph whose PAGE field breaks as many lines elsewhere on the next page', () => {
  const text = names('L', 10, 90);
  const p = `<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> ${text.join(' ')}</w:t></w:r></w:p>`;
  const pages = tableBodies(0, 'text', 0, 15, `<w:tr><w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/></w:tcPr>${p}</w:tc></w:tr>`,
    undefined, '<w:pgNumType w:fmt="lowerRoman" w:start="8"/>').map(wordsOf);
  expect(pages.flat()).toEqual(text);
});

// The columns are resolved again for every page: viii is wider than ix, so the
// text beside the field has fewer lines on the next page although it holds no
// field itself. The last count is past the end of the lines of page ix.
it.each([
  ['a row', 1, 0], ['a merged cell the page cuts inside its first row', 3, 0],
  ['a merged cell the page cuts between its rows', 8, 2],
] as const)('goes on with the text beside a PAGE field that changes the column widths (%s)', (_name, rows, lines) => {
  for (const count of [20, 60, 100]) {
    const text = names('L', 100, 100 + count);
    const merge = (restart: boolean) => (rows === 1 ? '' : `<w:vMerge${restart ? ' w:val="restart"' : ''}/>`);
    const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="600"/><w:gridCol w:w="600"/></w:tblGrid>${Array.from({ length: rows }, (_, row) => `<w:tr>
      <w:tc><w:tcPr>${merge(row === 0)}</w:tcPr>${row === 0 ? para(text.join(' ')) : '<w:p/>'}</w:tc>
      <w:tc>${row === 0 ? '<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>' : ''}${'<w:p/>'.repeat(row === 0 ? lines : Math.max(1, lines))}</w:tc></w:tr>`).join('')}</w:tbl>`;
    const pages = documentBodies(`${table}${para('AFTER')}<w:sectPr><w:pgSz w:w="2000" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/><w:pgNumType w:fmt="lowerRoman" w:start="8"/></w:sectPr>`, 15).map(wordsOf);
    expect(pages.flat(), `${count} words`).toEqual(text);
  }
});

// A table that goes on in a wider column (§17.6.3) has fewer lines there. The
// row beside the merged cell is cut inside a paragraph of its own.
it.each([[10, ''], [60, ''], [60, '<w:vMerge w:val="restart"/>']] as const)('goes on with %s words of a table cell in a column of another width (%s)', (count, merge) => {
  const text = names('L', 100, 100 + count);
  const beside = merge && `<w:tc>${para(names('K', 100, 130).join(' '))}</w:tc>`;
  const pages = documentBodies(`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/>${merge && '<w:gridCol w:w="600"/>'}</w:tblGrid>
    <w:tr><w:tc><w:tcPr>${merge}</w:tcPr>${para(text.join(' '))}</w:tc>${beside}</w:tr>${merge && '<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>'}</w:tbl><w:p/>
    <w:sectPr><w:pgSz w:w="3800" w:h="1800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="2" w:equalWidth="0"><w:col w:w="${merge ? 1200 : 600}" w:space="0"/><w:col w:w="${merge ? 1800 : 2400}"/></w:cols></w:sectPr>`, 15).map(wordsOf);
  expect(pages.flat()).toEqual(text);
});

// The pieces of a line stand in visual order: the last lines of both widths end
// with the same right-to-left word and do not start at the same one.
it.each([[1500, 1900], [2000, 1700]])('goes on with right-to-left text of a table cell cut in a column of %s in one of %s', (first, second) => {
  const text = names('L', 100, 109);
  const pages = documentBodies(`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/></w:tblGrid><w:tr><w:tc><w:p><w:pPr><w:widowControl w:val="0"/><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${text.join(' ')} </w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>
    <w:sectPr><w:pgSz w:w="${800 + first + second}" w:h="1200"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="2" w:equalWidth="0"><w:col w:w="${first}" w:space="0"/><w:col w:w="${second}"/></w:cols></w:sectPr>`, 15).map(wordsOf);
  expect(pages.flat()).toEqual(text);
});

// The rest of a cut paragraph is laid out in the width of the column it goes on
// in (§17.6.3), wider or narrower: once, with no first border, inside its cell.
const wrapsInColumns = (table: string, twips: readonly number[]) => documentBodies(`${table}<w:p/>
  <w:sectPr><w:pgSz w:w="${800 + twips.reduce((sum, width) => sum + width, 0)}" w:h="1800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/><w:pgNumType w:fmt="lowerRoman" w:start="8"/>
  <w:cols w:num="${twips.length}" w:equalWidth="0">${twips.map((width) => `<w:col w:w="${width}" w:space="0"/>`).join('')}</w:cols></w:sectPr>`, 15);
interface Node { readonly [key: string]: unknown }
const nodesOf = (value: unknown, kind: string): Node[] => {
  if (value === null || typeof value !== 'object') return [];
  const below = Object.values(value).flatMap((child) => nodesOf(child, kind));
  return (value as Node).kind === kind ? [value as Node, ...below] : below;
};
const percentTable = (rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/></w:tblGrid>${rows}</w:tbl>`;
it.each([
  ['a paragraph', '', '', ''],
  ['a paragraph with borders and space', '<w:pBdr><w:top w:val="single" w:sz="8"/><w:bottom w:val="single" w:sz="8"/></w:pBdr><w:spacing w:before="60" w:after="60"/><w:ind w:firstLine="100"/>', '', ''],
  ['a paragraph with a PAGE field', '', '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', ''],
  ['a merged cell', '', '', 'merged'], ['a nested table', '', '', 'nested'],
])('lays the rest of %s out in the width of the next column', (_name, format, field, shape) => {
  const text = names('L', 100, 170);
  const row = (merge: string, content: string) => `<w:tr><w:tc><w:tcPr>${merge}</w:tcPr>${content}</w:tc></w:tr>`;
  const cut = `<w:p><w:pPr>${format}</w:pPr>${field}<w:r><w:t xml:space="preserve"> ${text.join(' ')}</w:t></w:r></w:p>`;
  const table = percentTable(shape === 'merged'
    ? row('<w:vMerge w:val="restart"/>', cut) + row('<w:vMerge/>', '<w:p/>')
    : row('', shape === 'nested' ? `${percentTable(row('', cut))}<w:p/>` : cut));
  for (const widths of [[2400, 1200], [1200, 2400, 900], [900, 1300]]) {
    const pages = wrapsInColumns(table, widths);
    expect(pages.flatMap(wordsOf), `${widths}`).toEqual(text);
    const paragraphs = pages.flatMap((page) => nodesOf(JSON.parse(page), 'paragraph'));
    const fragments = paragraphs.filter((paragraph) => JSON.stringify(paragraph).includes('"text":"L1'));
    expect(fragments.length, `${widths}`).toBeGreaterThan(1);
    const lineWidths = fragments.map((paragraph) => ({
      cell: (paragraph.flowBounds as { widthPt: number }).widthPt,
      line: Math.max(...(paragraph.lines as { bounds: { widthPt: number } }[]).map((line) => line.bounds.widthPt)),
    }));
    // No line is wider than its cell, and each column is filled.
    for (const { cell, line } of lineWidths.slice(0, -1)) {
      expect(line, `${widths}`).toBeLessThanOrEqual(cell + 5);
      expect(line, `${widths}`).toBeGreaterThan(cell - 25 - 5);
    }
    expect(new Set(lineWidths.map(({ cell }) => Math.round(cell * 20))).size, `${widths}`).toBe(widths.length);
    expect(fragments.flatMap((paragraph) => (paragraph.borders as { edge: string }[]).map((border) => border.edge)))
      .toEqual(format ? ['top', 'bottom'] : []);
  }
});

// A picture beside the text above the cut stays in its column: the rest of the
// paragraph starts at the edge of its cell.
it.each([[2400, 1800], [1800, 2400]])('does not wrap the rest of a cell paragraph around a picture of the column before (%s, %s)', (...widths) => {
  const text = names('L', 100, 170);
  const extent = 'cx="508000" cy="762000"';
  const picture = `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent ${extent}/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="S"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  const pages = wrapsInColumns(percentTable(`<w:tr><w:tc><w:p>${picture}</w:p>${para(text.join(' '))}</w:tc></w:tr>`), widths);
  expect(pages.flatMap(wordsOf)).toEqual(text);
  const fragments = pages.flatMap((page) => nodesOf(JSON.parse(page), 'paragraph'))
    .filter((paragraph) => JSON.stringify(paragraph).includes('"text":"L1'));
  const firstLineLeft = fragments.map((paragraph) => (
    (paragraph.lines as { bounds: { xPt: number } }[])[0]!.bounds.xPt - (paragraph.flowBounds as { xPt: number }).xPt));
  expect(fragments.length).toBeGreaterThan(1);
  expect(firstLineLeft[0]).toBeCloseTo(40);
  for (const left of firstLineLeft.slice(1)) expect(left).toBeCloseTo(0);
});

// The second column holds only a row lower than a line: the merged cell is still
// cut where the first column cut it.
it('goes on with a merged cell after a column that holds none of its lines', () => {
  const text = names('L', 100, 124);
  const low = '<w:p><w:pPr><w:spacing w:line="40" w:lineRule="exact"/></w:pPr></w:p>';
  const rows = [95, 8, 95, 95].map((pt, index) => `<w:tr><w:trPr>${height('atLeast', pt)}</w:trPr>
    <w:tc><w:tcPr><w:vMerge${index ? '' : ' w:val="restart"'}/></w:tcPr>${index ? low : para(text.join(' '))}</w:tc><w:tc>${low}</w:tc></w:tr>`).join('');
  const pages = documentBodies(`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/><w:gridCol w:w="600"/></w:tblGrid>${rows}</w:tbl><w:p/>
    <w:sectPr><w:pgSz w:w="5600" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="3" w:equalWidth="0"><w:col w:w="1200" w:space="0"/><w:col w:w="1200" w:space="0"/><w:col w:w="2400"/></w:cols></w:sectPr>`, 15).map(wordsOf);
  expect(pages.flat()).toEqual(text);
});

// The second table is cut two lines high at the page end, moves above the
// nested table that lies over its place, is cut longer there, no longer fits
// above it and moves back. It settles on the cut that stays on the page.
it('settles a floating table that moves between two places on the page', () => {
  const words = (prefix: string, count: number, format = '') => `<w:p><w:pPr>${format}</w:pPr><w:r><w:t>${names(prefix, 10000, 10000 + count).join(' ')}</w:t></w:r></w:p>`;
  const tableOf = (position: string, columns: number, width: number, rows: readonly string[][]) => `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" ${position}<w:tblW w:w="${columns * width}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${width}"/>`.repeat(columns)}</w:tblGrid>${
    rows.map(([format = '', ...cells]) => `<w:tr><w:trPr>${format}</w:trPr>${Array.from({ length: columns }, (_, index) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${cells[index] || '<w:p/>'}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
  const nested = tableOf('w:horzAnchor="text" w:tblpX="163" w:tblpY="130"/><w:tblOverlap w:val="never"/>', 1, 2015, [
    ['', words('N', 10)], [height('atLeast', 239)], ['', words('N', 22)], ['', words('N', 28)]]);
  const pages = documentBodies(`<w:p/>${tableOf('w:horzAnchor="text" w:tblpX="103" w:tblpY="19"/>', 3, 3120, [
    ['', '', [33, 0, 29, 17, 25, 29, 21, 17].map((count) => words('A', count)).join('')],
    ['', words('A', 21)], ['', nested + words('K', 35, '<w:keepLines/><w:spacing w:after="120"/>')], ['']])}<w:p/>${
    tableOf('w:horzAnchor="margin" w:tblpX="95" w:tblpY="99"/>', 3, 3120, [['', words('L', 29)]])}
    <w:sectPr><w:pgSz w:w="12240" w:h="12000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`, 14).map(wordsOf);
  expect(pages.flat()).toEqual(names('L', 10000, 10029));
});

// The second table lies over the first. Each place nearer to the page end
// leaves it fewer rows, until it fits above the first table and is cut longer
// again: more places than are tried.
// Beside columns, a table taller than the page lies over the one before it.
// Each cut stands lower, as it ends at the page end, and so holds fewer rows,
// until it fits above the other table and starts again: more places than are
// tried.
it('settles a long floating table that moves between many places on the page', () => {
  const table = (x: number, y: number, width: number, rows: number, letter: string) => `<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="text" w:vertAnchor="margin" w:tblpX="${x}" w:tblpY="${y}"/><w:tblOverlap w:val="never"/><w:tblW w:w="${width}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>${
    names(letter, 100, 100 + rows).map((name) => `<w:tr><w:trPr>${height('exact', 12)}</w:trPr>${cell([name])}</w:tr>`).join('')}</w:tbl>`;
  const pages = documentBodies(`${table(6000, 3000, 2400, 40, 'A')}${para('x')}${table(4000, 13000, 3600, 70, 'B')}${para('x')}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1135" w:bottom="1304" w:left="1417" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="2" w:space="300" w:equalWidth="0"><w:col w:w="6000" w:space="300"/><w:col w:w="3054"/></w:cols></w:sectPr>`, 15);
  expect(pages.flatMap((body) => [...new Set(body.match(/B1\d\d/g) ?? [])])).toEqual(names('B', 100, 170));
});

// The row, or the header row with the merged row below it, is taller than a
// page and is not cut. A note in another column leaves it less room still.
const beside = (columns: number, rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="1400" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="700"/><w:gridCol w:w="700"/></w:tblGrid>${rows}</w:tbl>
  <w:p/><w:sectPr><w:pgSz w:w="6000" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="${columns}" w:space="400"/></w:sectPr>`;
const noted = (lines: string[]) => `<w:tc>${lines.map(para).join('')}</w:tc>`.replace(/<\/w:p><\/w:tc>$/, '<w:r><w:footnoteReference w:id="1"/></w:r></w:p></w:tc>');
const bodyLines = (columns: number, mode: number, words: number, rows: string) =>
  documentBodies(beside(columns, rows), mode, para(names('N', 10, 10 + words).join(' ')), 'body').map(linesOf);

it.each([14, 15])('places a tall row with rotated text beside a note of another column (mode %s)', (mode) => {
  const pages = bodyLines(2, mode, 60, `<w:tr>${noted(['R'])}${cell(['S'])}</w:tr><w:tr><w:trPr>${height('atLeast', 120)}</w:trPr>
    <w:tc><w:tcPr><w:textDirection w:val="btLr"/></w:tcPr>${para('T')}</w:tc>${cell(names('L', 10, 18))}</w:tr>`);
  expect(pages.flat()).toEqual(names('L', 10, 18));
});

it.each([[14, 1], [15, 7]] as const)('places a row below a header row whose merged text makes both taller than the page (mode %s)', (mode, count) => {
  const pages = bodyLines(3, mode, 1, `<w:tr><w:trPr><w:tblHeader/>${height('exact', 30)}</w:trPr>${cell(['H'])}${cell(names('M', 10, 28), '<w:vMerge w:val="restart"/>')}</w:tr>
    <w:tr>${noted(names('L', 10, 10 + count))}${cell(['X'], '<w:vMerge/>')}</w:tr>`);
  expect(pages.flat()).toEqual(names('L', 10, 10 + count));
});
