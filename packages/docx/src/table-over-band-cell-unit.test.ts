import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { cellUnitMinimumPt } from './layout/table-pagination.js';
import type { TableLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_OVER_BAND_CELL_UNIT: a row whose next unit no fresh band holds is not
// clipped at the band end. Each case is the synthetic shape of a Windows
// Word PDF control of #2505: a 200x140pt page of exact 10pt lines, with a
// 100pt band (20pt margins) or a 4pt band (76pt top and 60pt bottom
// margins; Word places a band its margins narrow as one its stories narrow).

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const NOTE_REF = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
const para = (text: string, reference = false) =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r>${reference ? NOTE_REF : ''}</w:p>`;
const lines = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => (
  para(`${prefix}${String(i + 1).padStart(2, '0')}`))).join('');
const HEADER = '<w:tblHeader/>';
const cell = (content: string, tcPr = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
const row = (content: string, trPr = '', tcPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cell(content, tcPr)}</w:tr>`;
const table = (rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>${rows}</w:tbl>`;
const nestedRow = (rows: string) => row(`${table(rows)}<w:p/>`);

const stubMeasure = {
  font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
  measureText(this: { font: string }, text: string) {
    const em = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
    return {
      width: [...text].length * em / 2,
      fontBoundingBoxAscent: em * 0.8, fontBoundingBoxDescent: em * 0.2,
      actualBoundingBoxAscent: em * 0.8, actualBoundingBoxDescent: em * 0.2,
    };
  },
} as unknown as CanvasRenderingContext2D;

type Options = Readonly<{
  mode?: 11 | 12 | 14 | 15; narrow?: boolean; plain?: boolean; footnote?: boolean; columns?: number;
  /** Top and bottom page margins in twips, in place of the 100pt or 4pt band. */
  margins?: readonly [number, number];
}>;
function layout(body: string, { mode, narrow = false, plain = false, footnote = false, columns = 1, margins }: Options = {}) {
  const [top, bottom] = margins ?? (narrow ? [1520, 1200] : [400, 400]);
  // The two-column page is twice as wide, so each column is as wide as the
  // one-column page's.
  const separator = (role: string, id: number) =>
    `<w:footnote w:type="${role}" w:id="${id}"><w:p><w:r><w:${role}/></w:r></w:p></w:footnote>`;
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${mode ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
      ${footnote ? `<Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/>` : ''}
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}<w:sectPr>
      <w:pgSz w:w="${columns > 1 ? 7200 : 4000}" w:h="2800"/>
      <w:pgMar w:top="${top}" w:right="400" w:bottom="${bottom}" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>
      ${columns > 1 ? `<w:cols w:num="${columns}" w:space="0"/>` : ''}
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults></w:styles>`],
    ...(footnote ? [['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">${separator('separator', -1)}${separator('continuationSeparator', 0)}<w:footnote w:id="1">${para('NOTE')}</w:footnote></w:footnotes>`] as [string, string]] : []),
    ...(mode ? [['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>
    </w:compat></w:settings>`] as [string, string]] : []),
  ]);
  const parsed = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
  const document = plain ? { ...parsed, settings: { ...parsed.settings, __plainTableRowPagination: true } } : parsed;
  const services = createLayoutServices(document, { measureContext: stubMeasure, allowFootnoteContinuation: true });
  return layoutDocument(document, services, { currentDateMs: 0 }).pages;
}

type Pages = ReturnType<typeof layout>;
const textsOf = (pages: Pages) => pages.map((page) => {
  const texts: string[] = [];
  JSON.stringify(page.layers.body, (_key, value) => {
    if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
    return value;
  });
  return texts.join(',');
});
const tablesOf = (pages: Pages) => pages.flatMap((page) => page.layers.body.filter((node): node is TableLayout => node.kind === 'table'));
/** [charged extent, painted ink extent, clipped] of every body table fragment. */
const extentsOf = (pages: Pages) => tablesOf(pages).map((placed) => [
  placed.flowBounds.heightPt, placed.inkBounds.heightPt, placed.clipBounds !== undefined,
]);

describe('mode 15: a unit no band holds is retained alone, unclipped', () => {
  it('places one-line rows one a page in a 4pt band, the paragraph after the last', () => {
    const pages = layout(`${table(row(para('R1')) + row(para('R2')) + row(para('R3')))}${para('AFTER')}`, { mode: 15, narrow: true });
    expect(textsOf(pages)).toEqual(['R1', 'R2', 'R3', 'AFTER']);
    expect(extentsOf(pages)).toEqual(Array(3).fill([4, 10, false]));
  });

  it('places a row one line a page, its bottom cell margin on every fragment', () => {
    // A 5pt bottom cell margin: each one-line fragment is 15pt.
    const margin = '<w:tcMar><w:bottom w:w="100" w:type="dxa"/></w:tcMar>';
    const pages = layout(`${table(row(lines('L', 3), '', margin) + row(para('R2')))}${para('AFTER')}`, { mode: 15, narrow: true });
    expect(textsOf(pages)).toEqual(['L01', 'L02', 'L03', 'R2', 'AFTER']);
    expect(extentsOf(pages)).toEqual([[4, 15, false], [4, 15, false], [4, 15, false], [4, 10, false]]);
  });

  it('places nested rows one a page, the paragraph that ends the outer cell on a page of its own', () => {
    const pages = layout(`${table(nestedRow(row(para('N1')) + row(para('N2')) + row(para('N3'))) + row(para('R2')))}${para('AFTER')}`, { mode: 15, narrow: true });
    expect(textsOf(pages)).toEqual(['N1', 'N2', 'N3', '', 'R2', 'AFTER']);
    expect(tablesOf(pages).every((placed) => placed.clipBounds === undefined)).toBe(true);
  });

  it('paints a line taller than a 100pt band to its end, the next row on page 2', () => {
    const tall = '<w:p><w:pPr><w:spacing w:line="3000" w:lineRule="exact"/></w:pPr><w:r><w:t>T</w:t></w:r></w:p>';
    const pages = layout(`${table(row(tall) + row(para('R2')))}${para('AFTER')}`, { mode: 15 });
    expect(textsOf(pages)).toEqual(['T', 'R2,AFTER']);
    expect(extentsOf(pages)[0]).toEqual([100, 150, false]);
  });
});

describe('before mode 15: a row whose first unit no band holds is placed whole', () => {
  it('places a one-line row whole in a 4pt band', () => {
    const pages = layout(`${table(row(para('L01')) + row(para('R2')))}${para('AFTER')}`, { narrow: true });
    expect(textsOf(pages)).toEqual(['L01', 'R2', 'AFTER']);
    expect(extentsOf(pages)).toEqual([[4, 10, false], [4, 10, false]]);
  });

  // Several lines without repeated header rows are not one of the measured
  // shapes (the three-line r6 controls 008-012 put the row whole on page 1;
  // two exact 110pt lines on a 100pt band, whose second line would lie past
  // the page edge, are unmeasured): such a row keeps the band-end clip.
  // (R2, one line, is the measured shape and is placed whole.)
  it('keeps the earlier split of a row of three lines in a 4pt band', () => {
    const pages = layout(`${table(row(lines('L', 3)) + row(para('R2')))}${para('AFTER')}`, { narrow: true });
    expect(textsOf(pages)).toEqual(['L01', '', 'L02', '', 'L03', '', 'R2', 'AFTER']);
  });
  it('keeps the earlier split of a row of two 110pt lines on a 100pt band', () => {
    const line110 = (text: string) => para(text).replace('<w:p>', '<w:p><w:pPr><w:spacing w:line="2200" w:lineRule="exact"/></w:pPr>');
    const pages = layout(`${table(row(line110('A') + line110('B')))}${para('AFTER')}`);
    expect(textsOf(pages)[0]).toBe('A');
    expect(textsOf(pages)[1]).toMatch(/^B/);
  });

  // A 101pt exact header row no band holds is not repeated: the pages after
  // the first lay the table out without header rows, so the body row there
  // is a headerless row of two lines (150pt, 10pt) and keeps the earlier
  // split, the 10pt line on a page of its own.
  it('treats a row as headerless where its fragment leaves the header rows out', () => {
    const tallLine = '<w:p><w:pPr><w:spacing w:line="3000" w:lineRule="exact"/></w:pPr><w:r><w:t>T</w:t></w:r></w:p>';
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="2020" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(tallLine + para('S')))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H', 'T', 'S,AFTER']);
  });

  // A 95pt exact header row on a band of y39..139 (page 140pt), above a
  // one-line row whose cell has an 8pt top border: the line would start at
  // y142, past the page edge. The controls had no rules (rowWithoutRules),
  // and no row is placed whole where none of its content is on the page:
  // the row takes the earlier path, which leaves the header row out.
  it('keeps the earlier path for a row whose content would start past the page edge', () => {
    const border = '<w:tcBorders><w:top w:val="single" w:sz="64" w:space="0" w:color="000000"/></w:tcBorders>';
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="1900" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(para('R1'), '', border))}${para('AFTER')}`, { margins: [780, 20] });
    expect(textsOf(pages)).toEqual(['H', 'R1,AFTER']);
  });

  // Without rules: a 100pt exact header row fills a band that ends at the
  // page edge (y40..140), so the row below it would start on no page.
  it('keeps the earlier path for a row that would start at the page edge', () => {
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="2000" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(para('R1')))}${para('AFTER')}`, { margins: [800, 0] });
    expect(textsOf(pages)).toEqual(['H', 'R1,AFTER']);
  });

  // A 60pt repeated header row above one-line rows whose cells have a 91pt
  // top margin (9pt of content band on a fresh page): not the measured cell
  // geometry, so the header row is left out and the line painted, as before.
  it('keeps the earlier path below a header row for a cell with a 91pt top margin', () => {
    const mar = '<w:tcMar><w:top w:w="1820" w:type="dxa"/></w:tcMar>';
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="1200" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(para('R1'), '', mar) + row(para('R2'), '', mar))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H', 'R1', 'R2', 'AFTER']);
    expect(extentsOf(pages)).toEqual([[60, 60, false], [100, 100, true], [100, 100, true]]);
  });

  // A 100pt auto header row above rows of 2, 4 and 1 lines (control 006):
  // the band below the repeated header row holds none of their lines, so
  // each row is placed whole below it, one a page, its lines past the band.
  it('places each row whole below a header row as tall as the band', () => {
    const body = `${table(row(lines('H', 10), HEADER) + row(lines('A', 2)) + row(lines('B', 4)) + row(para('C')))}${para('AFTER')}`;
    const pages = layout(body);
    const header = lines('H', 10).replace(/<[^>]+>/g, ' ').trim().split(/\s+/).join(',');
    expect(textsOf(pages)).toEqual([header, `${header},A01,A02`, `${header},B01,B02,B03,B04`, `${header},C`, 'AFTER']);
    expect(tablesOf(pages).every((placed) => placed.clipBounds === undefined)).toBe(true);
  });
});

describe('inputs that keep the band-end clip', () => {
  it.each([
    ['a plain producer', { mode: 15, narrow: true, plain: true }],
    ['a page of two columns', { mode: 15, narrow: true, columns: 2 }],
  ] as const)('%s', (_name, options) => {
    const pages = layout(`${table(row(para('R1')) + row(para('R2')))}${para('AFTER')}`, options);
    expect(tablesOf(pages)[0]!.clipBounds).toBeDefined();
  });

  // Rows of several cells and rows with cell spacing are not measured.
  it.each([
    ['a row of two cells', ''],
    ['a row with cell spacing', '<w:tblCellSpacing w:w="40" w:type="dxa"/>'],
  ] as const)('%s', (name, tblPr) => {
    const half = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
    const rowXml = name === 'a row of two cells' ? `<w:tr>${half('A1')}${half('B1')}</w:tr>` : row(para('R1'));
    const grid = name === 'a row of two cells' ? '<w:gridCol w:w="1600"/><w:gridCol w:w="1600"/>' : '<w:gridCol w:w="3200"/>';
    const body = `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>${tblPr}</w:tblPr>`
      + `<w:tblGrid>${grid}</w:tblGrid>${rowXml}${row(para('R2'))}</w:tbl>${para('AFTER')}`;
    const pages = layout(body, { mode: 15, narrow: true });
    expect(tablesOf(pages)[0]!.clipBounds).toBeDefined();
  });

  it.each([[undefined], [15 as const]])('a row that refers to a footnote (mode %s)', (mode) => {
    const pages = layout(`${table(row(para('R1', true)) + row(para('R2')))}${para('AFTER')}`, { mode, narrow: true, footnote: true });
    expect(tablesOf(pages)[0]!.clipBounds).toBeDefined();
  });
});

describe('unmeasured shapes keep the earlier path', () => {
  const tall = '<w:p><w:pPr><w:spacing w:line="3000" w:lineRule="exact"/></w:pPr><w:r><w:t>T</w:t></w:r></w:p>';
  // The mixed-height controls all have repeated header rows. Without them a
  // 150pt line followed by 10pt lines the band holds keeps the band-end clip
  // of the tall line and the continuation of the others, in both modes.
  it.each([[undefined], [15 as const]])('a row of a line taller than the band and lines it holds (mode %s)', (mode) => {
    const pages = layout(`${table(row(tall + lines('L', 5)) + row(para('R2')))}${para('AFTER')}`, { mode });
    expect(textsOf(pages)).toEqual(['T', 'L01,L02,L03,L04,L05,R2,AFTER']);
    expect(extentsOf(pages)).toEqual([[100, 100, true], [60, 60, false]]);
  });
  it('a row of a 150pt line and two 10pt lines, no compatibilityMode: the short lines on page 2', () => {
    const pages = layout(`${table(row(tall + lines('L', 2)))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['T', 'L01,L02,AFTER']);
  });

  // A page of two columns is not measured: a nested exact row painted past
  // the band does not end its outer cell there, and the next outer row
  // takes the second column as before.
  it('a nested exact row on a page of two columns, then an outer row', () => {
    const top = '<w:tcMar><w:top w:w="200" w:type="dxa"/></w:tcMar>';
    const exactRow = '<w:trHeight w:val="2400" w:hRule="exact"/>';
    const outer95 = '<w:trHeight w:val="1900" w:hRule="exact"/>';
    const body = `${table(row(`${table(row(lines('N', 12), exactRow))}<w:p/>`, '', top) + row(para('R2'), outer95))}${para('AFTER')}`;
    const pages = layout(body, { mode: 15, columns: 2 });
    expect(textsOf(pages)).toEqual([`${Array.from({ length: 12 }, (_, i) => `N${String(i + 1).padStart(2, '0')}`).join(',')},R2`, 'AFTER']);
    expect(tablesOf(pages).map((placed) => [placed.flowBounds.xPt, placed.flowBounds.heightPt])).toEqual([[20, 100], [180, 95]]);
  });
});

describe('the row decision governs everything nested in it', () => {
  const tall = '<w:p><w:pPr><w:spacing w:line="3000" w:lineRule="exact"/></w:pPr><w:r><w:t>T</w:t></w:r></w:p>';
  // A nested exact row in the first of two outer cells: the outer row does
  // not take the rule (several cells), so the nested row does not end its
  // cell, and the 95pt outer row follows on page 2 as before.
  it('a nested exact row in the first of two cells (mode 15)', () => {
    const top = '<w:tcMar><w:top w:w="200" w:type="dxa"/></w:tcMar>';
    const half = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/>${top}</w:tcPr>${content}</w:tc>`;
    const nested = `<w:tbl><w:tblPr><w:tblW w:w="1500" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid>`
      + `<w:tr><w:trPr><w:trHeight w:val="2400" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${lines('N', 12)}</w:tc></w:tr></w:tbl>`;
    const body = `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>`
      + '<w:tblGrid><w:gridCol w:w="1600"/><w:gridCol w:w="1600"/></w:tblGrid>'
      + `<w:tr>${half(`${nested}<w:p/>`)}${half(para('B1'))}</w:tr>`
      + `${row(para('R2'), '<w:trHeight w:val="1900" w:hRule="exact"/>')}</w:tbl>${para('AFTER')}`;
    const texts = textsOf(layout(body, { mode: 15 }));
    expect(texts[1]).toMatch(/^R2/);
  });

  // A nested row of one 150pt line, then a 10pt paragraph in the same outer
  // cell, which a fresh band holds: the outer row does not take the rule, so
  // neither does the nested table, whose line is clipped at the band end.
  it('a nested line taller than the band before a paragraph the band holds (mode 15)', () => {
    const pages = layout(`${table(row(`${table(row(tall))}${para('P')}`) + row(para('R2')))}${para('AFTER')}`, { mode: 15 });
    const nested = tablesOf(pages)[0]!.rows[0]!.cells[0]!.blocks.find((block) => block.layout.kind === 'table')!.layout as TableLayout;
    expect(tablesOf(pages)[0]!.clipBounds !== undefined || nested.clipBounds !== undefined).toBe(true);
  });
});

describe('unit bounds', () => {
  // The row decision reads one bound per cell: the cell is scanned once
  // however many fragments ask.
  it('reads each line once however many fragments ask', () => {
    let reads = 0;
    const count = 128;
    const lineList = Array.from({ length: count }, () => ({ get advancePt() { reads += 1; return 10; } }));
    const cell = {
      verticalMerge: 'none', vAlign: 'top',
      blocks: [{ sourceBlockIndex: 0, layout: { kind: 'paragraph', lines: lineList } }],
    } as unknown as Parameters<typeof cellUnitMinimumPt>[1];
    const source = { nestedById: {} } as unknown as Parameters<typeof cellUnitMinimumPt>[0];
    for (let fragment = 0; fragment < count; fragment += 1) expect(cellUnitMinimumPt(source, cell)).toBe(10);
    expect(reads).toBe(count);
  });
});

describe('rows of mixed lines below repeated header rows (r6 controls)', () => {
  const sized = (text: string, linePt: number) => para(text).replace('<w:p>', `<w:p><w:pPr><w:spacing w:line="${linePt * 20}" w:lineRule="exact"/></w:pPr>`);
  const header = (heightPt: number) => row(para('H'), `<w:tblHeader/><w:trHeight w:val="${heightPt * 20}" w:hRule="exact"/>`);
  const mixed = row(sized('A', 10) + sized('B', 150) + sized('C', 10)) + row(para('R2'));
  // 95pt and 100pt header rows (controls 018 and 022): no line fits below
  // the repeated header row, so the row is placed there whole, B and C past
  // the page on no page, and R2 below the header row on the next page.
  it.each([[95], [100]])('a %ipt header row, no compatibilityMode: the row whole below it', (heightPt) => {
    const pages = layout(`${table(header(heightPt) + mixed)}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H', 'H,A,B,C', 'H,R2', 'AFTER']);
    expect(tablesOf(pages).every((placed) => placed.clipBounds === undefined)).toBe(true);
  });

  // A 60pt header row (control 024): A fits below it on page 1; B, which
  // no band holds, and C are placed together below the repeated header row
  // on page 2, and R2 follows on page 3.
  it('a 60pt header row, no compatibilityMode: the rest of the row whole after a line that fits', () => {
    const pages = layout(`${table(header(60) + mixed)}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H,A', 'H,B,C', 'H,R2,AFTER']);
    expect(tablesOf(pages).every((placed) => placed.clipBounds === undefined)).toBe(true);
  });

  // Mode 15 (controls 017 and 023): each line on its own; B painted alone
  // past the band, unclipped, without the header row that it does not fit
  // below (word-repeated-header-row-admission).
  it('a 95pt header row, mode 15: B alone and unclipped', () => {
    const pages = layout(`${table(header(95) + mixed)}${para('AFTER')}`, { mode: 15 });
    // (Word puts AFTER on a page of its own after C and R2, as main does not.)
    expect(textsOf(pages).slice(0, 3)).toEqual(['H', 'A', 'B']);
    expect(textsOf(pages)[3]).toMatch(/^C,R2/);
    expect(tablesOf(pages).every((placed) => placed.clipBounds === undefined)).toBe(true);
  });
  it('a 60pt header row, mode 15: B alone and unclipped between pages with the header row', () => {
    const pages = layout(`${table(header(60) + mixed)}${para('AFTER')}`, { mode: 15 });
    expect(textsOf(pages)).toEqual(['H,A', 'B', 'H,C,R2,AFTER']);
    expect(tablesOf(pages).every((placed) => placed.clipBounds === undefined)).toBe(true);
  });
});

describe('authored modes and page breaks', () => {
  // Measured only with no compatibilityMode authored and with mode 15: an
  // authored mode 11, 12 or 14 keeps the band-end clip, each line clipped
  // at the 4pt band and its hidden overflow charged as before.
  it.each([[11 as const], [12 as const], [14 as const]])('mode %i keeps the clip', (mode) => {
    const pages = layout(`${table(row(lines('L', 3)) + row(para('R2')))}${para('AFTER')}`, { mode, narrow: true });
    expect(tablesOf(pages).every((placed) => placed.clipBounds !== undefined)).toBe(true);
    expect(pages.length).toBeGreaterThan(5);
  });

  // The unit's overflow (6pt past a 4pt band) counts one continuation page,
  // also before an authored page break: the break paragraph is on page 2
  // and the text after it on page 3 (word-over-band-cell-unit, which cites
  // the controls that bracket it).
  it('counts one continuation page before an authored page break (mode 15)', () => {
    const pages = layout(`${table(row(para('R1')))}<w:p><w:r><w:br w:type="page"/></w:r></w:p>${para('TEXT')}`, { mode: 15, narrow: true });
    expect(textsOf(pages)).toEqual(['R1', '', 'TEXT']);
  });

  // The r6 controls 001-016: a one-line row (4pt band), a three-line row
  // (4pt band) or a 150pt line (100pt band), then w:br, pageBreakBefore or
  // an empty paragraph ending a nextPage section, then TEXT. The page TEXT
  // starts after the last page of the row:
  //            w:br  pageBreakBefore  nextPage section
  //   mode 15   +2         +1               +2
  //   none      +2         +1               +1
  const brk = {
    br: '<w:p><w:r><w:br w:type="page"/></w:r></w:p>',
    pbb: '',
    sect: `<w:p><w:pPr><w:sectPr><w:pgSz w:w="4000" w:h="2800"/>
      <w:pgMar w:top="1520" w:right="400" w:bottom="1200" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:pPr></w:p>`,
  } as const;
  const text = (kind: keyof typeof brk) => (kind === 'pbb'
    ? '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>' : `${brk[kind]}${para('TEXT')}`);
  const pageOfText = (pages: Pages) => textsOf(pages).findIndex((texts) => texts.includes('TEXT')) + 1;
  it.each([
    ['br', 15, 3], ['pbb', 15, 2], ['sect', 15, 3],
    ['br', undefined, 3], ['pbb', undefined, 2], ['sect', undefined, 2],
  ] as const)('a one-line row in a 4pt band, then %s (mode %s): TEXT on page %i', (kind, mode, page) => {
    const pages = layout(`${table(row(para('R1')))}${text(kind)}`, { mode, narrow: true });
    expect(pageOfText(pages)).toBe(page);
  });
  // Unmeasured: a section paragraph that is not empty. The section rule is
  // for the measured empty paragraph only; one with text keeps the row's
  // continuation page, the text at its top.
  it('a whole row, then a paragraph with text that ends a nextPage section (no compatibilityMode)', () => {
    const withText = brk.sect.replace('</w:pPr></w:p>', '</w:pPr><w:r><w:t>S</w:t></w:r></w:p>');
    const pages = layout(`${table(row(para('R1')))}${withText}${para('TEXT')}`, { narrow: true });
    expect(textsOf(pages)).toEqual(['R1', 'S', 'TEXT']);
  });
  // A paragraph holding both a w:br and the section end takes the w:br
  // result (TEXT on page 3, r6): the section mark after the break adds no
  // page, on main as here, and the section rule above does not apply.
  it('a whole row, then a paragraph with both a w:br and the section end (no compatibilityMode)', () => {
    const both = brk.sect.replace('</w:pPr></w:p>', '</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>');
    const pages = layout(`${table(row(para('R1')))}${both}${para('TEXT')}`, { narrow: true });
    expect(pageOfText(pages)).toBe(pageOfText(layout(`${table(row(para('R1')))}${brk.br}${para('TEXT')}`, { narrow: true })));
  });
  // Unmeasured (a paragraph between the table and the w:br paragraph): the
  // nextPage section rule does not apply, and the row's hidden rest keeps
  // its one continuation page, the empty paragraph at its top.
  it('an empty paragraph between a whole row and the w:br paragraph (no compatibilityMode)', () => {
    const pages = layout(`${table(row(para('R1')))}<w:p/>${brk.br}${para('TEXT')}`, { narrow: true });
    expect(pageOfText(pages)).toBe(3);
  });
  it.each([
    ['br', 15, 5], ['pbb', 15, 4], ['sect', 15, 5],
  ] as const)('a three-line row in a 4pt band, then %s (mode %s): TEXT on page %i', (kind, mode, page) => {
    const pages = layout(`${table(row(lines('U', 3)))}${text(kind)}`, { mode, narrow: true });
    expect(pageOfText(pages)).toBe(page);
  });
});
