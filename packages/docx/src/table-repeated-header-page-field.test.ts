import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { TableLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_REPEATED_HEADER_ROW_FIELD_COPY: a header row (§17.4.49) repeated on a
// later page shows the PAGE field (§17.16.5.44) result of the page the table
// started on, so its height is the same on every page.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

// 200 x 140 pt page with 20 pt margins: a 100 pt body band of 10 pt lines.
// The measurer below gives every character 4 pt, so "Pg 9" (16 pt) fits the
// 18 pt first column and "Pg 10" (20 pt) would wrap to a second line.
const para = (content: string) => `<w:p>${content}</w:p>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const PAGE = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
const cell = (widthTwips: number, content: string) => `<w:tc><w:tcPr><w:tcW w:w="${widthTwips}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const row = (first: string, second: string, header = false) => `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${
  cell(360, first)}${cell(2840, second)}</w:tr>`;
const table = (rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="360"/><w:gridCol w:w="2840"/></w:tblGrid>${rows}</w:tbl>`;
const bodyRows = (count: number) => Array.from({ length: count }, (_, i) => row(para(''), para(text(`R${i + 1}`)))).join('');

function layout(body: string, compatibilityMode?: 15, plainTableRowPagination = false) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${compatibilityMode ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}<w:sectPr>
      <w:pgSz w:w="4000" w:h="2800"/>
      <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>
      <w:pgNumType w:start="9"/>
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults><w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/></w:style></w:styles>`],
    ...(compatibilityMode ? [['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${compatibilityMode}"/>
    </w:compat></w:settings>`] as [string, string]] : []),
  ]);
  const { document } = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes))));
  // The producer setting of the OpenDocument reader.
  if (plainTableRowPagination) Object.assign(document, { settings: { ...document.settings, __plainTableRowPagination: true } });
  const measureContext = {
    font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
    measureText(this: { font: string }, value: string) {
      const em = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
      return {
        width: [...value].length * em / 2,
        fontBoundingBoxAscent: em * 0.8, fontBoundingBoxDescent: em * 0.2,
        actualBoundingBoxAscent: em * 0.8, actualBoundingBoxDescent: em * 0.2,
      };
    },
  } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(document, { measureContext, allowFootnoteContinuation: true });
  return layoutDocument(document, services, { currentDateMs: 0 }).pages;
}

type Pages = ReturnType<typeof layout>;
const tableOf = (page: Pages[number]) => page.layers.body.find((node): node is TableLayout => node.kind === 'table');
/** The text and height of the first row of the page's table fragment. */
const firstRowOf = (page: Pages[number]) => {
  const first = tableOf(page)?.rows[0];
  if (!first) return null;
  const texts: string[] = [];
  JSON.stringify(first, (_key, value) => {
    if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
    return value;
  });
  return { text: texts.join(''), heightPt: first.heightPt };
};

it.each([
  ['before mode 15', undefined],
  ['mode 15', 15 as const],
])('repeats a header row with the PAGE result of its first page (%s)', (_name, mode) => {
  // Constant 10 pt header: nine rows a page, so 20 rows take three pages.
  // Re-evaluated, pages 10 and 11 would give a 20 pt header.
  const pages = layout(`${table(row(para(`${text('Pg ')}${PAGE}`), para(text('Header')), true) + bodyRows(20))}`, mode);
  expect(pages.map((page) => page.pageNumber.displayNumber)).toEqual([9, 10, 11]);
  expect(pages.map(firstRowOf)).toEqual([
    { text: 'Pg 9Header', heightPt: 10 },
    { text: 'Pg 9Header', heightPt: 10 },
    { text: 'Pg 9Header', heightPt: 10 },
  ]);
});

it('still evaluates PAGE in an ordinary row on the page that holds it', () => {
  const pages = layout(table(
    row(para(''), para(text('Header')), true)
    + bodyRows(9)
    + row(para(PAGE), para(text('Body row with PAGE'))),
  ));
  expect(pages).toHaveLength(2);
  const rows = tableOf(pages[1]!)!.rows;
  expect(JSON.stringify(rows[0])).toContain('"text":"Header"');
  expect(JSON.stringify(rows[1])).toContain('"text":"10"');
});

it('takes the first page of the table, not of the document', () => {
  // The table starts on the second page (number 10) and continues on the third.
  const filler = Array.from({ length: 10 }, (_, i) => para(text(`P${i + 1}`))).join('');
  const pages = layout(`${filler}${table(row(para(PAGE), para(text('Header')), true) + bodyRows(12))}`);
  expect(pages).toHaveLength(3);
  expect(firstRowOf(pages[1]!)).toEqual({ text: '10Header', heightPt: 10 });
  expect(firstRowOf(pages[2]!)).toEqual({ text: '10Header', heightPt: 10 });
});

const nestedTable = (content: string) => `<w:tbl><w:tblPr><w:tblW w:w="360" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="360" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

it.each([
  ['before mode 15', undefined, 1],
  ['mode 15', 15 as const, 1],
  ['mode 15, two levels deep', 15 as const, 2],
])('copies PAGE in a table nested in a repeated header row (%s)', (_name, mode, depth) => {
  // Word controls: PAGE in a table nested in a header row shows the first
  // page's result on every repetition, in both modes.
  let content = para(`${text('Pg ')}${PAGE}`);
  for (let level = 0; level < depth; level += 1) content = `${nestedTable(content)}${para('')}`;
  const pages = layout(table(row(content, para(text('Header')), true) + bodyRows(20)), mode);
  expect(pages.length).toBeGreaterThan(2);
  const first = firstRowOf(pages[0]!);
  expect(first?.text).toBe('Pg 9Header');
  expect(pages.map(firstRowOf)).toEqual(pages.map(() => first));
});

it('evaluates PAGE on each page under the OpenDocument producer setting', () => {
  // OpenDocument 1.3 states no copy of repeated header rows (part 3 §9.1.7,
  // the page number field §7.3.4): the row is laid out for each page.
  const pages = layout(table(row(para(`${text('Pg ')}${PAGE}`), para(text('Header')), true) + bodyRows(20)), 15, true);
  expect(pages.map(firstRowOf).map((first) => first?.text)).toEqual(
    pages.map((page) => `Pg ${page.pageNumber.displayNumber}Header`),
  );
  expect(firstRowOf(pages[1]!)?.heightPt).toBe(20);
});

const textOf = (item: unknown) => {
  const texts: string[] = [];
  JSON.stringify(item, (_key, value) => {
    if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
    return value;
  });
  return texts.join('');
};

it.each([
  ['before mode 15', undefined, '9'],
  ['mode 15', 15 as const, '10'],
])('repeats each header row with the PAGE result of its own first page (%s)', (_name, mode, first) => {
  // Eight filler lines leave 20 pt on page 9: the first 20 pt header row
  // lands there, the second starts page 10, in mode 15 with the first
  // (word-header-row-kept-whole). Each repeats with the page it first showed.
  const filler = Array.from({ length: 8 }, () => para(text('filler'))).join('');
  const header = (label: string) => row(para(PAGE), para(text(label)) + para(text(' second line')), true);
  const pages = layout(filler + table(header('H1') + header('H2') + bodyRows(20)), mode);
  const leading = pages.map((page) => tableOf(page)?.rows.slice(0, 2).map((laidOut) => [textOf(laidOut), (laidOut as { ownership?: string }).ownership]));
  expect(leading[0]).toEqual(mode ? undefined : [['9H1 second line', 'source']]);
  expect(leading[1]![mode ? 1 : 0]).toEqual(['10H2 second line', 'source']);
  expect(leading.length).toBeGreaterThan(2);
  for (const later of leading.slice(2)) {
    expect(later).toEqual([[`${first}H1 second line`, 'repeated-header'], ['10H2 second line', 'repeated-header']]);
  }
});

it('repeats a header row of an adjacent-table group with the PAGE result of its first page', () => {
  // Two adjacent tables of one table style form one logical table (§17.4.37).
  const styled = (xml: string) => xml.replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="Grid"/>');
  const pages = layout(styled(table(row(para(PAGE), para(text('Header')), true) + bodyRows(5))) + styled(table(bodyRows(20))), 15);
  expect(tableOf(pages[0]!)!.rows.some((laidOut) => laidOut.source.path[0] === 1)).toBe(true);
  expect(pages.map(firstRowOf).map((first) => first?.text)).toEqual(pages.map(() => '9Header'));
});

it('keeps the copied PAGE result in a rotated cell laid out again at its fragment length', () => {
  // A 30 pt exact header row whose tbRl cell is merged into the next 30 pt
  // row: each fragment lays the rotated lines out again at its own length.
  const height = '<w:trHeight w:val="600" w:hRule="exact"/>';
  const rotated = (first: boolean) => `<w:tc><w:tcPr><w:tcW w:w="360" w:type="dxa"/><w:textDirection w:val="tbRl"/><w:vMerge${
    first ? ' w:val="restart"' : ''}/></w:tcPr>${first ? para(PAGE) : para('')}</w:tc>`;
  const header = `<w:tr><w:trPr><w:tblHeader/>${height}</w:trPr>${rotated(true)}${cell(2840, para(text('Header')))}</w:tr>`;
  const merged = `<w:tr><w:trPr>${height}</w:trPr>${rotated(false)}${cell(2840, para(text('Merged')))}</w:tr>`;
  const pages = layout(table(header + merged + bodyRows(20)), 15);
  expect(pages.length).toBeGreaterThan(2);
  expect(pages.map(firstRowOf).map((first) => first?.text)).toEqual(pages.map(() => '9Header'));
});

it('keeps per-page PAGE results in a positioned table directly in a repeated header row', () => {
  // Not measured in Word: a §17.4.57 positioned child of a repeated header
  // row is resolved by its final frame for the page of the repetition and
  // shows that page's number, as before WORD_REPEATED_HEADER_ROW_FIELD_COPY.
  const floating = nestedTable(para(PAGE)).replace('<w:tblPr>',
    '<w:tblPr><w:tblpPr w:horzAnchor="text" w:vertAnchor="text" w:tblpX="0" w:tblpY="0"/>');
  const pages = layout(table(row(floating + para(''), para(text('Header')), true) + bodyRows(20)), 15);
  const numbers = pages.map((page) => {
    const found: string[] = [];
    JSON.stringify(tableOf(page), (_key, value) => {
      if (value?.kind === 'text' && /^\d+$/.test(value.text)) found.push(value.text);
      return value;
    });
    return found;
  });
  expect(pages.length).toBeGreaterThan(2);
  expect(numbers.map((found) => [...new Set(found)])).toEqual(pages.map((page) => [String(page.pageNumber.displayNumber)]));
});
