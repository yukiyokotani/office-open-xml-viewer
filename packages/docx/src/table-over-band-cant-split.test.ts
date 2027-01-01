import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { tableRowHasSelectableUnits, type TableFragmentLayout } from './layout/table-pagination.js';
import type { TableLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_OVER_PAGE_CANT_SPLIT_CLIP: a cantSplit row (§17.4.6) of automatic
// height that no page band holds. Compatibility mode 15 fragments it like a
// row without cantSplit; an earlier or omitted mode places it whole, once,
// past the band end, and what the page does not show is on no page.

// Counts the over-band cantSplit admissions, one for each selection pass
// that reaches such a row. `clips`: every such row keeps the band-end clip
// it had before word-over-page-cant-split-clip decided by mode.
const admissions = vi.hoisted(() => ({ count: 0, clips: false }));
vi.mock('./layout/table-compatibility.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/table-compatibility.js')>();
  return {
    ...actual,
    wordOverPageCantSplitRow: (...args: Parameters<typeof actual.wordOverPageCantSplitRow>) => {
      admissions.count += 1;
      return actual.wordOverPageCantSplitRow(admissions.clips ? { ...args[0], policy: undefined } : args[0]);
    },
  };
});

const groupBuilds = vi.hoisted(() => ({ count: 0 }));
vi.mock('./layout/adjacent-table-layout-input.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/adjacent-table-layout-input.js')>();
  return {
    ...actual,
    combineAdjacentTableLayoutInputs: (...args: Parameters<typeof actual.combineAdjacentTableLayoutInputs>) => {
      groupBuilds.count += 1;
      return actual.combineAdjacentTableLayoutInputs(...args);
    },
  };
});

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

// 200 x 140 pt page with 20 pt margins: a 100 pt body band of 10 pt lines.
const BAND_PT = 100;
const para = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const lines = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => para(`${prefix}${String(i + 1).padStart(2, '0')}`)).join('');
const row = (content: string, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
/** `grouped`: the tables share a table style, so adjacent ones with no
 * paragraph between them are one table (§17.4.37). */
const table = (rows: string, grouped = false) => `<w:tbl><w:tblPr>${grouped ? '<w:tblStyle w:val="Grouped"/>' : ''}<w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>${rows}</w:tbl>`;
const CANT_SPLIT = '<w:cantSplit/>';
/** A one-row table of two cells side by side, each holding `left` and
 * `right` (tables of half the width, and the end-of-cell paragraph). */
const half = (rows: string) => table(rows).replaceAll('w:w="3200"', 'w:w="1600"');
const sideBySide = (left: string, right: string, trPr = '') => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="1600"/><w:gridCol w:w="1600"/></w:tblGrid><w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${[left, right].map((content) => (
    `<w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr>${half(content)}<w:p/></w:tc>`
  )).join('')}</w:tr></w:tbl>`;

/** `narrowed`: a five-line header from 26pt and a five-line footer ending
 * 10pt above the page edge leave the body 4pt (76pt to 80pt) of its band.
 * `plain`: the row pagination of a producer that states no Word mode rules
 * (ProducerDocumentSettings.__plainTableRowPagination), the one every table
 * had before the mode rules. */
function layout(
  body: string, compatibilityMode?: 15, narrowed = false,
  { plain = false, evenHeader, footnotes }: { plain?: boolean; evenHeader?: string; footnotes?: string } = {},
) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${compatibilityMode || evenHeader ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
      ${evenHeader ? `<Relationship Id="even" Type="${rel}/header" Target="header2.xml"/>` : ''}
      ${footnotes ? `<Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/>` : ''}
      ${narrowed ? `<Relationship Id="header" Type="${rel}/header" Target="header1.xml"/><Relationship Id="footer" Type="${rel}/footer" Target="footer1.xml"/>` : ''}
    </Relationships>`],
    ...(narrowed ? [
      ['word/header1.xml', `<w:hdr xmlns:w="${w}">${lines('HD', 5)}</w:hdr>`] as [string, string],
      ['word/footer1.xml', `<w:ftr xmlns:w="${w}">${lines('FT', 5)}</w:ftr>`] as [string, string],
    ] : []),
    ...(footnotes ? [['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">${footnotes}</w:footnotes>`] as [string, string]] : []),
    ...(evenHeader ? [['word/header2.xml', `<w:hdr xmlns:w="${w}">${evenHeader}</w:hdr>`] as [string, string]] : []),
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}<w:sectPr>
      ${narrowed ? '<w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/>' : ''}
      ${evenHeader ? '<w:headerReference w:type="even" r:id="even"/>' : ''}
      <w:pgSz w:w="4000" w:h="2800"/>
      <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="${narrowed ? 520 : 0}" w:footer="${narrowed ? 200 : 0}" w:gutter="0"/>
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults><w:style w:type="table" w:styleId="Grouped"><w:name w:val="Grouped"/></w:style></w:styles>`],
    ...(compatibilityMode || evenHeader ? [['word/settings.xml', `<w:settings xmlns:w="${w}">${evenHeader ? '<w:evenAndOddHeaders/>' : ''}${compatibilityMode ? `<w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${compatibilityMode}"/>
    </w:compat>` : ''}</w:settings>`] as [string, string]] : []),
  ]);
  const parsed = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
  const document = plain
    ? { ...parsed, settings: { ...parsed.settings, __plainTableRowPagination: true } }
    : parsed;
  const measureContext = {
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
  const services = createLayoutServices(document, { measureContext, allowFootnoteContinuation: true });
  return layoutDocument(document, services, { currentDateMs: 0 }).pages;
}

type Pages = ReturnType<typeof layout>;
/** The texts laid out on each page, in order. */
const textsOf = (pages: Pages) => pages.map((page) => {
  const texts: string[] = [];
  JSON.stringify(page.layers.body, (_key, value) => {
    if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
    return value;
  });
  return texts.join(',');
});
const tableOf = (page: Pages[number]) => page.layers.body.find((node): node is TableLayout => node.kind === 'table');
const range = (prefix: string, from: number, to: number) => Array.from({ length: to - from + 1 }, (_, i) => `${prefix}${String(from + i).padStart(2, '0')}`).join(',');

describe('compatibility mode 15', () => {
  it.each([[11, [10, 11]], [25, [10, 20, 25]]])('continues a cantSplit row of %i lines like a row without cantSplit', (count, ends) => {
    const body = (trPr: string) => `${table(row(lines('L', count), trPr) + row(para('R2')))}${para('AFTER')}`;
    const pages = layout(body(CANT_SPLIT), 15);
    expect(textsOf(pages)).toEqual(textsOf(layout(body(''), 15)));
    expect(textsOf(pages)).toEqual(ends.map((end, index) => (
      range('L', (ends[index - 1] ?? 0) + 1, end) + (index === ends.length - 1 ? ',R2,AFTER' : ''))));
    for (const page of pages) expect(tableOf(page)!.clipBounds).toBeUndefined();
  });

  it('starts the row on a fresh page before fragmenting it', () => {
    const pages = layout(`${para('BEFORE')}${table(row(lines('L', 11), CANT_SPLIT))}${para('AFTER')}`, 15);
    expect(textsOf(pages)).toEqual(['BEFORE', range('L', 1, 10), 'L11,AFTER']);
  });

  it('continues a nested cantSplit row', () => {
    const nested = `${table(row(lines('N', 12), CANT_SPLIT) + row(para('N2')))}<w:p/>`;
    const pages = layout(`${table(row(nested) + row(para('R2')))}${para('AFTER')}`, 15);
    expect(textsOf(pages)[0]).toBe(range('N', 1, 10));
    expect(textsOf(pages).join(',')).toBe(`${range('N', 1, 12)},N2,R2,AFTER`);
  });
});

describe('before compatibility mode 15', () => {
  it.each([11, 25])('places a cantSplit row of %i lines whole, once, past the band', (count) => {
    const pages = layout(`${table(row(lines('L', count), CANT_SPLIT) + row(para('R2')))}${para('AFTER')}`);
    // Every line is laid out on page 1; those below the page edge are on no
    // page. The fragment charges the band, takes no further page and is not
    // clipped at the band end.
    expect(textsOf(pages)).toEqual([range('L', 1, count), 'R2,AFTER']);
    const fragment = tableOf(pages[0]!)!;
    expect(fragment.flowBounds.heightPt).toBe(BAND_PT);
    expect(fragment.clipBounds).toBeUndefined();
    expect(fragment.inkBounds.heightPt).toBeGreaterThanOrEqual(count * 10);
  });

  it('places it below the repeated header rows', () => {
    const header = row(lines('H', 2), '<w:tblHeader/>');
    const pages = layout(`${table(header + row(lines('L', 25), CANT_SPLIT) + row(para('R2')))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H01,H02', `H01,H02,${range('L', 1, 25)}`, 'H01,H02,R2,AFTER']);
    expect(tableOf(pages[1]!)!.flowBounds.heightPt).toBe(BAND_PT);
  });

  it('places the row that holds a nested cantSplit row whole as well', () => {
    const nested = `${table(row(lines('N', 12), CANT_SPLIT) + row(para('N2')))}<w:p/>`;
    const pages = layout(`${table(row(nested) + row(para('R2')))}${para('AFTER')}`);
    // The nested second row is laid out below the first, past the page edge.
    expect(textsOf(pages)).toEqual([`${range('N', 1, 12)},N2`, 'R2,AFTER']);
    expect(tableOf(pages[0]!)!.flowBounds.heightPt).toBe(BAND_PT);
  });

  it('still moves a cantSplit row that fits a fresh page', () => {
    const pages = layout(`${lines('P', 5)}${table(row(lines('L', 8), CANT_SPLIT))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual([range('P', 1, 5), `${range('L', 1, 8)},AFTER`]);
  });
});

// Rows of exact height are decided by word-over-band-exact-row, not by
// this rule, cantSplit or not: one fragment, clipped at the band end before
// mode 15 and painted whole to its 120pt in mode 15.
it.each([['before mode 15', undefined], ['mode 15', 15 as const]])('places an exact cantSplit row as one fragment (%s)', (_name, mode) => {
  const exact = '<w:cantSplit/><w:trHeight w:val="2400" w:hRule="exact"/>';
  const pages = layout(`${table(row(lines('L', 12), exact) + row(para('R2')))}${para('AFTER')}`, mode);
  expect(tableOf(pages[0]!)!.clipBounds?.heightPt).toBe(mode ? undefined : BAND_PT);
  expect(textsOf(pages)).toEqual([range('L', 1, 12), 'R2,AFTER']);
});

// word-repeated-header-row-admission. Repeated header rows are all or
// nothing on a page. Mode 15 repeats them only above a next unit that fits
// below them; an earlier or omitted mode repeats them whenever they fit the
// band themselves.
describe('repeated header rows', () => {
  const HEADER = '<w:tblHeader/>';
  const exact = (pt: number) => `<w:trHeight w:val="${pt * 20}" w:hRule="exact"/>`;

  it('mode 15: leaves them out until the rest of a fragmented cantSplit row fits below them', () => {
    const header = row(lines('H', 2), HEADER);
    const pages = layout(`${table(header + row(lines('L', 25), CANT_SPLIT) + row(para('R2')))}${para('AFTER')}`, 15);
    // The first occurrence stands alone; the row moves to a fresh page and
    // is fragmented there without the header rows; they return above its
    // last five lines.
    expect(textsOf(pages)).toEqual(['H01,H02', range('L', 1, 10), range('L', 11, 20), `H01,H02,${range('L', 21, 25)},R2,AFTER`]);
  });

  it.each([
    [61, ['H,A01,A02', `${range('B', 1, 4)},R3,AFTER`]],
    [60, ['H,A01,A02', `H,${range('B', 1, 4)}`, 'H,R3,AFTER']],
  ] as const)('mode 15: repeats a %ipt header row above a 40pt cantSplit row only when both fit', (headerPt, expected) => {
    const header = row(para('H'), HEADER + exact(headerPt));
    const pages = layout(`${table(header + row(lines('A', 2)) + row(lines('B', 4), CANT_SPLIT) + row(para('R3')))}${para('AFTER')}`, 15);
    expect(textsOf(pages)).toEqual(expected);
  });

  it.each([
    [95, ['H', 'A01,A02,A03,R2,AFTER']],
    [90, ['H,A01', 'H,A02', 'H,A03', 'H,R2', 'AFTER']],
  ] as const)('mode 15: repeats a %ipt header row above a row that splits only when its next line fits', (headerPt, expected) => {
    const header = row(para('H'), HEADER + exact(headerPt));
    const pages = layout(`${table(header + row(lines('A', 3)) + row(para('R2')))}${para('AFTER')}`, 15);
    expect(textsOf(pages)).toEqual(expected);
  });

  it('before mode 15: repeats a header row that fits the band above a cantSplit row that runs past it', () => {
    const header = row(para('H'), HEADER + exact(61));
    const pages = layout(`${table(header + row(lines('A', 2)) + row(lines('B', 4), CANT_SPLIT) + row(para('R3')))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H,A01,A02', `H,${range('B', 1, 4)}`, 'H,R3,AFTER']);
    // The row is whole below the header row: 61pt to 101pt in a 100pt band.
    const fragment = tableOf(pages[1]!)!;
    expect(fragment.clipBounds).toBeUndefined();
    expect(fragment.flowBounds.heightPt).toBe(BAND_PT);
  });
});

// Limits of the two rules.
// word-header-row-kept-whole: a header row of the start of the table breaks
// only where no page holds it.
describe('the first occurrence of header rows', () => {
  const HEADER = '<w:tblHeader/>';
  const MODES = [['before mode 15', undefined], ['mode 15', 15 as const]] as const;

  it.each(MODES)('starts the next page with a header row that does not fit (%s)', (_name, mode) => {
    const body = (trPr: string) => `${lines('P', 7)}${table(row(lines('H', 5), trPr) + row(para('R2')))}`;
    expect(textsOf(layout(body(HEADER), mode))).toEqual([range('P', 1, 7), `${range('H', 1, 5)},R2`]);
    expect(textsOf(layout(body(''), mode))).toEqual([`${range('P', 1, 7)},${range('H', 1, 3)}`, 'H04,H05,R2']);
  });

  it('moves the header rows before it too in mode 15 only', () => {
    const body = `${lines('P', 5)}${table(row(lines('G', 2), HEADER) + row(lines('H', 4), HEADER) + row(para('R3')))}`;
    expect(textsOf(layout(body, 15))).toEqual([range('P', 1, 5), `G01,G02,${range('H', 1, 4)},R3`]);
    expect(textsOf(layout(body))).toEqual([`${range('P', 1, 5)},G01,G02`, `${range('H', 1, 4)},R3`]);
  });

  it('moves them in mode 15 also where no page holds all of them', () => {
    const headers = (counts: readonly number[]) => counts.map((count, index) => row(lines('GHIJKLMNOPQR'[index]!, count), HEADER)).join('');
    const pages = (before: number, counts: readonly number[], rows = '', mode?: 15) =>
      textsOf(layout(`${lines('P', before)}${table(headers(counts) + rows)}`, mode));
    const [first, second] = [range('G', 1, 4), range('H', 1, 8)];
    expect(pages(3, [4, 8], row(para('R3')), 15)).toEqual([range('P', 1, 3), first, `${second},R3`]);
    expect(pages(3, [4, 8], row(para('R3')))).toEqual([`${range('P', 1, 3)},${first}`, `${second},R3`]);
    const [filled, rest] = ['G01,H01,I01,J01,K01', 'L01,M01,N01,O01,P01'];
    expect(pages(5, Array(12).fill(1), '', 15)).toEqual([range('P', 1, 5), `${filled},${rest}`, 'Q01,R01']);
    expect(pages(5, Array(12).fill(1))).toEqual([`${range('P', 1, 5)},${filled}`, `${rest},Q01,R01`]);
  });

  it('places one that no page holds like a cantSplit row', () => {
    const body = `${lines('P', 5)}${table(row(lines('H', 12), HEADER) + row(para('R2')))}`;
    expect(textsOf(layout(body, 15))).toEqual([range('P', 1, 5), range('H', 1, 10), 'H11,H12,R2']);
    expect(textsOf(layout(body))).toEqual([range('P', 1, 5), range('H', 1, 12), 'R2']);
  });

  it.each(MODES)('breaks a body row below one that fits (%s)', (_name, mode) => {
    const body = `${lines('P', 5)}${table(row(lines('H', 2), HEADER) + row(lines('B', 5)))}`;
    expect(textsOf(layout(body, mode))).toEqual([`${range('P', 1, 5)},H01,H02,${range('B', 1, 3)}`, 'H01,H02,B04,B05']);
  });
});

describe('unmeasured or excluded inputs', () => {
  const HEADER = '<w:tblHeader/>';
  const exact = (pt: number) => `<w:trHeight w:val="${pt * 20}" w:hRule="exact"/>`;
  const tall = (text: string, pt: number) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${pt * 20}" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

  it('mode 15: a fragmented cantSplit row spends no page on what runs past the band', () => {
    // Three 250pt lines in a 100pt band: one line a page, each running past
    // the band, and the next row on the page after the last.
    const body = `${table(row(tall('T1', 250) + tall('T2', 250) + tall('T3', 250), CANT_SPLIT) + row(para('R2')))}${para('AFTER')}`;
    expect(textsOf(layout(body, 15))).toEqual(['T1', 'T2', 'T3', 'R2,AFTER']);
  });

  it.each([3, 5])('mode 15: a fragmented %i-line cantSplit row in a 4pt band takes one page a line', (count) => {
    // The body is narrowed to 4pt by the header and footer stories: each
    // 10pt line of the row is on a page of its own, painted unclipped past
    // the band (WORD_OVER_BAND_CELL_UNIT), with no page between them, and
    // the row after it and the paragraph each start the next page (Windows
    // Word controls of 3- and 5-line rows, with and without cantSplit).
    const pages = layout(`${table(row(lines('L', count), CANT_SPLIT) + row(para('R2')))}${para('AFTER')}`, 15, true);
    expect(textsOf(pages)).toEqual([
      ...Array.from({ length: count }, (_, index) => `L0${index + 1}`), 'R2', 'AFTER',
    ]);
    expect(pages.slice(0, count + 1).map((page) => (tableOf(page) as TableFragmentLayout).clipBounds)).toEqual(Array(count + 1).fill(undefined));
  });

  it('before mode 15: a header row as tall as the band is laid out as before', () => {
    const header = row(para('H'), HEADER + exact(100));
    const pages = layout(`${table(header + row(para('R'), CANT_SPLIT))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H', 'R,AFTER']);
  });

  it('keeps an exact row that holds a nested cantSplit row as an exact row', () => {
    const body = (trPr: string) => {
      const nested = `${table(row(lines('N', 12), trPr))}<w:p/>`;
      return `${table(row(nested, exact(120)) + row(para('R2')))}${para('AFTER')}`;
    };
    // Before mode 15 the nested row does not make the exact row whole: it
    // keeps the clip of its authored track at the band end.
    const before = layout(body(CANT_SPLIT));
    expect(tableOf(before[0]!)!.clipBounds?.heightPt).toBe(BAND_PT);
    expect(textsOf(before).at(-1)).toContain('AFTER');
    // In mode 15 the nested row is a row without cantSplit.
    expect(JSON.stringify(layout(body(CANT_SPLIT), 15))).toBe(JSON.stringify(layout(body(''), 15)));
  });

  it('mode 15: leaves the header rows out above a nested cantSplit row a fresh band holds', () => {
    // A 20pt header row; the row below starts with a nested cantSplit row of
    // nine lines, which the 80pt below the header does not hold and a band
    // without the header does: it is placed whole, not split 80/10.
    const header = row(para('H'), HEADER + exact(20));
    const nested = `${table(row(lines('N', 9), CANT_SPLIT))}<w:p/>`;
    const pages = layout(`${para('BEFORE')}${table(header + row(lines('A', 9)) + row(nested))}${para('AFTER')}`, 15);
    expect(textsOf(pages).find((text) => text.includes('N01'))).toMatch(/^N01,N02,N03,N04,N05,N06,N07,N08,N09/);
  });

  it.each([
    ['the first row', ''],
    ['the second row', row(para('N0'))],
  ])('mode 15: leaves the header rows out where a continuation starts with a nested cantSplit row (%s of its table)', (_name, firstNestedRow) => {
    // A 20pt header row, an 80pt filler row, then a row of eight lines
    // followed by a nested table whose cantSplit row of nine lines is the
    // next unit at a page start: 80pt below the header rows does not hold
    // it, a band without them does.
    const header = row(para('H'), HEADER + exact(20));
    const nested = `${table(firstNestedRow + row(lines('N', 9), CANT_SPLIT))}<w:p/>`;
    const pages = layout(`${table(header + row(para('F'), exact(80)) + row(lines('A', firstNestedRow ? 7 : 8) + nested))}${para('AFTER')}`, 15);
    const page = textsOf(pages).find((text) => text.includes('N01'))!;
    expect(page).toMatch(/^N01,N02,N03,N04,N05,N06,N07,N08,N09/);
    expect(textsOf(pages).filter((text) => /N0[1-9]/.test(text))).toHaveLength(1);
  });

  it('mode 15: leaves the header rows out above a nested exact cantSplit row that does not fit below them', () => {
    // word-over-band-exact-row: the 90pt exact nested row is one unit, and
    // the 80pt the header row leaves does not hold it, so the page shows it
    // whole without the header row.
    const header = row(para('H'), HEADER + exact(20));
    const nested = `${table(row(lines('N', 9), CANT_SPLIT + exact(90)))}<w:p/>`;
    const pages = layout(`${para('BEFORE')}${table(header + row(lines('A', 9)) + row(nested))}${para('AFTER')}`, 15);
    const index = textsOf(pages).findIndex((text) => text.includes('N01'));
    expect(textsOf(pages)[index]).toMatch(/^N01,N02,N03,N04,N05,N06,N07,N08,N09/);
    expect(JSON.stringify(tableOf(pages[index]!))).not.toMatch(/"clipBounds":\{[^}]*"heightPt":80[,}]/);
  });

  it('mode 15: leaves the header rows out above a nested row that does not fit below them', () => {
    // A 95pt header row and a cantSplit row holding one nested 10pt row: the
    // nested row is the unit, and it needs 10pt of the 5pt left.
    const header = row(para('H'), HEADER + exact(95));
    const nested = `${table(row(para('N1')))}<w:p/>`;
    const pages = layout(`${table(header + row(nested, CANT_SPLIT))}${para('AFTER')}`, 15);
    expect(textsOf(pages)[0]).toBe('H');
    expect(textsOf(pages)[1]!.startsWith('N1')).toBe(true);
  });
});

// A cantSplit row is fragmented only where a cell cursor can pass a unit.
describe('rows without a selectable unit', () => {
  const AT_LEAST = '<w:trHeight w:val="2400" w:hRule="atLeast"/>';
  const cellLess = (trPr: string) => `<w:tr><w:trPr>${trPr}</w:trPr></w:tr>`;
  const emptyCell = (trPr: string) => row('<w:p/>', trPr);
  const merged = (trPr: string, merge: 'restart' | 'continue', content: string) => `<w:tr><w:trPr>${trPr}</w:trPr><w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/><w:vMerge w:val="${merge}"/></w:tcPr>${content}</w:tc></w:tr>`;

  it.each([['before mode 15', undefined], ['mode 15', 15 as const]])('keeps a cell-less cantSplit row one clipped fragment (%s)', (_name, mode) => {
    const pages = layout(`${table(cellLess(CANT_SPLIT + AT_LEAST) + row(para('R2')))}${para('AFTER')}`, mode);
    expect(textsOf(pages)).toEqual(['', 'R2,AFTER']);
    expect(tableOf(pages[0]!)!.flowBounds.heightPt).toBe(BAND_PT);
  });

  // #2609: the same rows without cantSplit. Nothing in them can be cut, so
  // each is one fragment clipped at the band end, as the cantSplit row above,
  // and the next row starts the next page. In mode 15 the row ends at the
  // band without a clip, but not one whose vertical merge goes on in the next
  // row (word-over-band-at-least-row).
  it.each([['before mode 15', undefined], ['mode 15', 15 as const]])('places a cell-less or vMerge-only row without cantSplit in the band (%s)', (_name, mode) => {
    for (const [rows, expected] of [
      [cellLess(AT_LEAST), ['', 'R2,AFTER']],
      [merged(AT_LEAST, 'restart', '<w:p/>') + merged(AT_LEAST, 'continue', '<w:p/>'), ['', '', 'R2,AFTER']],
    ] as const) {
      const pages = layout(`${table(rows + row(para('R2')))}${para('AFTER')}`, mode);
      expect(textsOf(pages)).toEqual(expected);
      for (const [index, page] of pages.slice(0, -1).entries()) {
        expect(tableOf(page)!.flowBounds.heightPt).toBe(BAND_PT);
        const mergeGoesOn = index < pages.length - 2;
        expect(tableOf(page)!.clipBounds?.heightPt).toBe(mode === undefined || mergeGoesOn ? BAND_PT : undefined);
      }
    }
  });

  // A nested unit-less row in a row that can still move: the outer row
  // waits for a page whose band holds the nested row, as before #2609.
  // Odd pages have a 100pt band, even pages 40pt (an eight-line even header).
  it('mode 15: a nested cell-less row waits with the row that holds it for a taller band', () => {
    const nested = `${table(cellLess('<w:trHeight w:val="1000" w:hRule="atLeast"/>') + row(para('NEND')))}<w:p/>`;
    const twoCells = `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
      <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
      </w:tblPr><w:tblGrid><w:gridCol w:w="1600"/><w:gridCol w:w="1600"/></w:tblGrid><w:tr>${[nested, para('RIGHT')].map((content) => (
      `<w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr>${content}</w:tc>`)).join('')}</w:tr></w:tbl>`;
    const pages = layout(`${lines('P', 6)}${twoCells}${para('AFTER')}`, 15, false, { evenHeader: lines('EH', 8) });
    expect(textsOf(pages)).toEqual([`${range('P', 1, 6)},RIGHT`, '', 'NEND,AFTER']);
  });

  it('mode 15: a row that keeps the clip charges the pages it hides as before', () => {
    // 220pt of row in a 100pt band: clipped on page 1, one hidden page,
    // and the next row on page 3, at the top level and nested alike.
    const tall = '<w:trHeight w:val="4400" w:hRule="atLeast"/>';
    for (const rows of [cellLess(CANT_SPLIT + tall), row(`${table(cellLess(tall))}<w:p/>`, CANT_SPLIT)]) {
      const pages = layout(`${table(rows + row(para('R2')))}${para('AFTER')}`, 15);
      expect(pages).toHaveLength(3);
      expect(textsOf(pages)[2]).toBe('R2,AFTER');
    }
  });

  it.each([
    // The pages are those the clipped row took before these rules: the
    // second table hides more than a band and counts one page for it.
    ['a cell-less row', cellLess(AT_LEAST), 2],
    ['a vMerge continuation row', merged(AT_LEAST, 'restart', '<w:p/>') + merged(AT_LEAST, 'continue', '<w:p/>'), 3],
  ])('mode 15: keeps the clip of a cantSplit row that holds a nested table of %s past the band', (_name, nestedRows, pageCount) => {
    const pages = layout(`${table(row(`${table(nestedRows)}<w:p/>`, CANT_SPLIT) + row(para('R2')))}${para('AFTER')}`, 15);
    expect(textsOf(pages).at(-1)).toBe('R2,AFTER');
    expect(pages).toHaveLength(pageCount);
    expect(tableOf(pages[0]!)!.clipBounds?.heightPt).toBe(BAND_PT);
  });

  it('before mode 15: a nested cantSplit row in a row continued from the page before keeps its clip', () => {
    // Ten lines fill page 1; the nested cantSplit row of twelve lines starts
    // page 2 in a row that does not start there.
    const nested = `${table(row(lines('N', 12), CANT_SPLIT))}<w:p/>`;
    const pages = layout(`${table(row(lines('L', 10) + nested) + row(para('R2')))}${para('AFTER')}`);
    const second = JSON.stringify(tableOf(pages[1]!));
    expect(second).toContain('"clipBounds"');
    expect(Math.max(...[...second.matchAll(/"clipBounds":\{[^}]*"heightPt":([\d.]+)/g)].map((match) => Number(match[1])))).toBe(BAND_PT);
  });

  // Deterministic pseudo-random tables (mulberry32) of one to three rows,
  // each a cell-less row, an empty cell, a vMerge-only row, lines, or a row
  // holding a table of such rows or two of them side by side, with and without cantSplit: every one
  // lays out, in both modes, with the paragraph after the table on its
  // last page.
  it.each([false, true])('lays out every generated table of unit-less rows (past the band without cantSplit: %s)', (pastBandEverywhere) => {
    let seed = 0x2608;
    const random = () => {
      seed = (seed + 0x6D2B79F5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    // `inCantSplit`: the rows of a table nested in a cantSplit row. Unless
    // `pastBandEverywhere`, only cantSplit rows, and unit-less rows nested
    // in one, get the height past the band; with it, every unit-less row
    // may (#2609).
    const rowsOf = (depth: number, inCantSplit: boolean): string[] => {
      let open = false;
      return Array.from({ length: 1 + Math.floor(random() * 3) }, (_, at) => {
        const cantSplit = random() < 0.7;
        const tall = random() < 0.7 ? AT_LEAST : '';
        const trPr = cantSplit ? `${CANT_SPLIT}${tall}` : '';
        const unitLess = cantSplit || (!inCantSplit && !pastBandEverywhere) ? trPr : tall;
        const kind = Math.floor(random() * (depth < 2 ? 7 : 5)) + (depth === 0 && random() < 0.12 ? 10 : 0);
        if (kind === 0) { open = false; return cellLess(unitLess); }
        if (kind === 1) { open = false; return emptyCell(unitLess); }
        if (kind === 2) { open = true; return merged(unitLess, 'restart', random() < 0.5 ? '<w:p/>' : lines(`M${at}`, 12)); }
        if (kind === 3 && open) return merged(unitLess, 'continue', '<w:p/>');
        open = false;
        // Two tables in cells side by side, in a row of a nested table.
        if (kind >= 10) {
          return row(`${sideBySide(nestedRows(depth + 2, false), nestedRows(depth + 2, false), trPr)}<w:p/>`);
        }
        if (kind >= 5) {
          const before = random() < 0.5 ? lines(`B${at}`, 1 + Math.floor(random() * 11)) : '';
          return row(`${before}${table(nestedRows(depth + 1, cantSplit))}<w:p/>`, trPr);
        }
        return row(lines(`L${at}`, 1 + Math.floor(random() * 14)), trPr);
      });
    };
    // Some nested tables start with a 10pt repeated header row.
    const nestedRows = (depth: number, inCantSplit: boolean) => [
      ...(random() < 0.4 ? [row(para(`H${depth}`), '<w:tblHeader/><w:trHeight w:val="200" w:hRule="exact"/>')] : []),
      ...rowsOf(depth, inCantSplit),
    ].join('');
    for (let index = 0; index < 200; index += 1) {
      const rows = rowsOf(0, false);
      // The same rows as one table, and as two adjacent tables of one style
      // (§17.4.37), which show the same texts on the same pages (#2610).
      const cut = 1 + Math.floor(random() * rows.length);
      for (const mode of [undefined, 15 as const]) {
        const pages = layout(`${table(rows.join(''), true)}${para('AFTER')}`, mode);
        expect(pages.length, `case ${index}`).toBeLessThanOrEqual(20);
        expect(textsOf(pages).at(-1), `case ${index}`).toContain('AFTER');
        if (cut < rows.length) {
          const grouped = layout(`${table(rows.slice(0, cut).join(''), true)}${table(rows.slice(cut).join(''), true)}${para('AFTER')}`, mode);
          expect(textsOf(grouped), `case ${index} grouped`).toEqual(textsOf(pages));
        }
      }
    }
  }, 60_000);

  // Word controls r3-CSbrk11 and r3-CSbrk25, both modes: a cantSplit row
  // of 11 or 25 lines, a one-line row, the paragraph MID, then a paragraph
  // that starts with a page break. What a row placed whole hides past its
  // page takes no page, however many bands it is: the next row starts the
  // next page, and the authored break adds one page, not more.
  it.each([
    [11, 15, ['R01,R02,R03,R04,R05,R06,R07,R08,R09,R10', 'R11,S01,MID', 'AFTER']],
    [25, 15, ['R01,R02,R03,R04,R05,R06,R07,R08,R09,R10', 'R11,R12,R13,R14,R15,R16,R17,R18,R19,R20', 'R21,R22,R23,R24,R25,S01,MID', 'AFTER']],
    [11, undefined, [range('R', 1, 11), 'S01,MID', 'AFTER']],
    [25, undefined, [range('R', 1, 25), 'S01,MID', 'AFTER']],
  ] as const)('a cantSplit row of %i lines before an authored page break (mode %s)', (count, mode, expected) => {
    const pages = layout(`${table(row(lines('R', count), CANT_SPLIT) + row(lines('S', 1)))}${para('MID')}
      <w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>AFTER</w:t></w:r></w:p>`, mode);
    expect(textsOf(pages)).toEqual(expected);
  });
});

// The precheck of word-over-page-cant-split-clip (can the row be fragmented
// unit by unit) decides each row once.
describe('tableRowHasSelectableUnits', () => {
  // A chain of `depth` one-row tables, each nested in the cell of the one
  // before; every level asks, as each nested admission does.
  const decided = (depth: number) => {
    let count = 0;
    type Source = { input: { rows: object[] }; nestedById: Record<string, Source> };
    const chain: { source: Source; row: object }[] = [];
    let inner: Source | null = null;
    for (let level = depth - 1; level >= 0; level -= 1) {
      const id = `t${level + 1}`;
      const row: object = { cells: [{ blocks: [{ layout: { id, kind: inner ? 'table' : 'paragraph' } }] }] };
      const source: Source = { input: { rows: [row] }, nestedById: inner ? { [id]: inner } : {} };
      chain.unshift({ source, row });
      inner = source;
    }
    for (const { source, row } of chain) {
      expect(tableRowHasSelectableUnits(
        source as never, row as never, (units) => { count += units; },
      )).toBe(true);
    }
    return count;
  };

  it('scans a chain of nested rows once, however many levels ask', () => {
    expect([4, 8, 16, 32].map(decided)).toEqual([4, 8, 16, 32]);
  });
});

// §17.4.37: adjacent tables of one style with no paragraph between them are
// one table, and take both rules as one table does.
describe('adjacent same-style tables', () => {
  const HEADER = '<w:tblHeader/>';
  const exact = (pt: number) => `<w:trHeight w:val="${pt * 20}" w:hRule="exact"/>`;
  /** What each page shows: its texts, and the extent and clip of its tables. */
  const shown = (pages: Pages) => pages.map((page, index) => {
    const tables = page.layers.body.filter((node): node is TableLayout => node.kind === 'table');
    const clips = [...JSON.stringify(tables).matchAll(/"clipBounds":\{[^}]*\}/g)].map((match) => match[0]);
    return {
      texts: textsOf(pages)[index],
      top: Math.min(...tables.map((node) => node.flowBounds.yPt)),
      bottom: Math.max(...tables.map((node) => node.flowBounds.yPt + node.flowBounds.heightPt)),
      clipped: clips.length > 0,
    };
  });
  const cases: [string, string, string][] = [
    ['a band-filling header above a two-line row', row(para('H'), HEADER + exact(100)), row(lines('L', 2)) + row(para('R'))],
    ['a filler row before an 11-line cantSplit row', row(para('F'), exact(100)), row(lines('L', 11), CANT_SPLIT)],
    ['a 25-line cantSplit row after a row', row(para('A')), row(lines('L', 25), CANT_SPLIT) + row(para('R2'))],
    ['header rows above a 90pt cantSplit row', row(para('H'), HEADER + exact(20)) + row(lines('A', 9)), row(lines('N', 9), CANT_SPLIT)],
    ['header rows above a row that splits', row(para('H'), HEADER + exact(95)) + row(para('A')), row(lines('N', 3))],
  ];
  it.each(cases.flatMap(([name, first, second]) => [
    [name, 'mode 15', first, second, 15 as const],
    [name, 'before mode 15', first, second, undefined],
  ] as const))('%s (%s): two tables lay out as one', (_name, _mode, first, second, mode) => {
    const one = layout(`${para('BEFORE')}${table(first + second, true)}${para('AFTER')}`, mode);
    const two = layout(`${para('BEFORE')}${table(first, true)}${table(second, true)}${para('AFTER')}`, mode);
    expect(shown(two)).toEqual(shown(one));
  });

  it.each([['exact', undefined, 0], ['exact', 15, 240], ['atLeast', undefined, 0], ['atLeast', 15, 90]] as const)('a group places the %s track of a row without cantSplit as one table does (mode %s; #2610)', (rule, mode, offsetPt) => {
    // A 100pt row, then a 250pt row whose one line is bottom-aligned in its
    // track, as one table and as adjacent tables of one style (§17.4.37).
    // An exact row is one unit (word-over-band-exact-row): painted whole in
    // mode 15, the line where its track puts it (the last 10pt of the 250pt,
    // past the band end); clipped at the band end before mode 15 and laid
    // out from its top. An atLeast row whose track exceeds every band ends
    // at the band in mode 15, the line in its last 10pt
    // (word-over-band-at-least-row), and is clipped at the band end and laid
    // out from its top before (TableFragmentContext.clipsOverBandTrack).
    const tall = row(para('B'), `<w:trHeight w:val="5000" w:hRule="${rule}"/>`)
      .replace('</w:tcPr>', '<w:vAlign w:val="bottom"/></w:tcPr>');
    const offsetsOf = (pages: Pages) => {
      // The offsets of the blocks that hold the line: the cell's own.
      const offsets: number[] = [];
      JSON.stringify(pages[1]!.layers.body, (_key, value) => {
        if (value && typeof value === 'object' && typeof value.offsetPt === 'number'
          && JSON.stringify(value.layout ?? null).includes('"text":"B"')) offsets.push(value.offsetPt);
        return value;
      });
      return offsets;
    };
    const one = layout(`${table(row(lines('A', 10)) + tall, true)}${para('AFTER')}`, mode);
    const two = layout(`${table(row(lines('A', 10)), true)}${table(tall, true)}${para('AFTER')}`, mode);
    expect(offsetsOf(one)).toEqual([offsetPt]);
    expect(offsetsOf(two)).toEqual([offsetPt]);
    expect(textsOf(two)).toEqual(textsOf(one));
  });

  it.each([['exact', undefined], ['exact', 15], ['atLeast', undefined], ['atLeast', 15]] as const)('a group clips a footnoted %s track at the band its note leaves, as one table does (mode %s; #2610)', (rule, mode) => {
    // The 250pt row of the test above starts page 2 and refers to a note of
    // two lines: retried at the band the note leaves, the row is clipped
    // there in both encodings (inFlowFragmentCharge clipsAuthoredTrack).
    const tall = row(`${para('B')}<w:p><w:r><w:t>C</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`, `<w:trHeight w:val="5000" w:hRule="${rule}"/>`);
    const notes = { footnotes: `<w:footnote w:id="1">${para('N1')}${para('N2')}</w:footnote>` };
    /** Each page's texts and the clip heights of its tables. */
    const clipsOf = (pages: Pages) => pages.map((page, index) => ({
      texts: textsOf(pages)[index],
      clips: page.layers.body.flatMap((node) => node.kind === 'table' && node.clipBounds ? [node.clipBounds.heightPt] : []),
    }));
    const one = layout(`${table(row(lines('A', 10)) + tall + row(para('Z')), true)}${para('AFTER')}`, mode, false, notes);
    const two = layout(`${table(row(lines('A', 10)), true)}${table(tall, true)}${table(row(para('Z')), true)}${para('AFTER')}`, mode, false, notes);
    expect(clipsOf(one)[1]!.clips[0]).toBeLessThan(BAND_PT);
    expect(clipsOf(two)).toEqual(clipsOf(one));
  });

  it.each([undefined, 15 as const])('builds the group once while its rows are retried at the band their notes leave (mode %s)', (mode) => {
    // A 60pt repeated header row above rows of at least 45pt, each with a
    // note of three lines: every row is clipped for its track and retried
    // at the band its note leaves. The group's combined acquisition is not
    // keyed on that band (adjacentGroupFrameHeightPt), so it is built once.
    const head = row(para('H'), `<w:tblHeader/>${exact(60)}`);
    const body = Array.from({ length: 16 }, (_, i) => row(
      `${para(`R${i}a`)}<w:p><w:r><w:t>R${i}b</w:t></w:r><w:r><w:footnoteReference w:id="${i + 1}"/></w:r></w:p>`,
      '<w:trHeight w:val="900" w:hRule="atLeast"/>',
    ));
    const footnotes = Array.from({ length: 16 }, (_, i) => `<w:footnote w:id="${i + 1}">${lines(`N${i}-`, 3)}</w:footnote>`).join('');
    const one = layout(`${table(head + body.join(''), true)}${para('AFTER')}`, mode, false, { footnotes });
    groupBuilds.count = 0;
    const two = layout(`${table(head + body.slice(0, 8).join(''), true)}${table(body.slice(8).join(''), true)}${para('AFTER')}`, mode, false, { footnotes });
    expect(groupBuilds.count).toBe(1);
    expect(textsOf(two)).toEqual(textsOf(one));
  });

  it.each([undefined, 15 as const])('places a row of at least 95pt below a repeated header row as one table does (mode %s)', (mode) => {
    // Below the 20pt header row, 80pt of the 100pt band are left. Before
    // mode 15 the header row repeats above the row, which is clipped at the
    // band end; mode 15 leaves the header row out and places the row whole.
    const head = row(para('H'), `<w:tblHeader/>${exact(20)}`);
    const tallRow = row(para('T'), '<w:trHeight w:val="1900" w:hRule="atLeast"/>');
    const one = layout(`${table(head + row(lines('A', 8)) + tallRow + row(para('Z')), true)}${para('AFTER')}`, mode);
    const two = layout(`${table(head + row(lines('A', 8)), true)}${table(tallRow + row(para('Z')), true)}${para('AFTER')}`, mode);
    expect(textsOf(one)[1]).toBe(mode === 15 ? 'T' : 'H,T');
    expect(shown(two)).toEqual(shown(one));
  });
});

// WORD_NESTED_TABLE_HEADER_ROWS_ONCE: a table nested in a table cell repeats
// no header rows; they are its ordinary rows. Windows Word controls of #2505
// (rounds 3 and 4), each with identical results in compatibility mode 15 and
// without a compatibility setting. The end-of-cell paragraph is a 10pt line
// here (1pt in the controls), which moves what follows the nested table.
describe('header rows of nested tables', () => {
  const HEADER = '<w:tblHeader/>';
  const exact = (pt: number) => `<w:trHeight w:val="${pt * 20}" w:hRule="exact"/>`;
  const MODES = [['mode 15', 15], ['no compatibility mode', undefined]] as const;
  /** One-line rows `prefix`01.. */
  const rows = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => row(para(`${prefix}${String(i + 1).padStart(2, '0')}`))).join('');

  it.each(MODES)('shows one nested header row once (%s; r4-NH1)', (_name, mode) => {
    const nested = table(row(para('NH'), HEADER) + rows('N', 30));
    const pages = layout(`${table(row(`${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`, mode);
    expect(textsOf(pages)).toEqual([`NH,${range('N', 1, 9)}`, range('N', 10, 19), range('N', 20, 29), 'N30,R2,AFTER']);
  });

  it.each(MODES)('shows two nested header rows once (%s; r4-NH2)', (_name, mode) => {
    const nested = table(row(para('NH1'), HEADER) + row(para('NH2'), HEADER) + rows('N', 30));
    const pages = layout(`${table(row(`${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`, mode);
    expect(textsOf(pages)).toEqual([`NH1,NH2,${range('N', 1, 8)}`, range('N', 9, 18), range('N', 19, 28), 'N29,N30,R2,AFTER']);
  });

  it.each(MODES)('repeats the outer header row alone while the nested table continues (%s; r4-NHc)', (_name, mode) => {
    const nested = table(row(para('NH'), HEADER) + rows('N', 25));
    const pages = layout(`${table(row(para('OH'), HEADER) + row(`${lines('P', 12)}${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`, mode);
    expect(textsOf(pages)).toEqual([`OH,${range('P', 1, 9)}`, `OH,P10,P11,P12,NH,${range('N', 1, 5)}`, `OH,${range('N', 6, 14)}`, `OH,${range('N', 15, 23)}`, 'OH,N24,N25,R2,AFTER']);
  });

  it.each(MODES)('repeats an outer header row with the nested table it holds (%s; r4-NHin)', (_name, mode) => {
    const nested = table(row(para('NH'), HEADER) + row(para('NB')));
    const pages = layout(`${table(row(`${nested}<w:p/>`, HEADER) + rows('R', 30))}${para('AFTER')}`, mode);
    expect(textsOf(pages)).toEqual([`NH,NB,${range('R', 1, 8)}`, `NH,NB,${range('R', 9, 16)}`, `NH,NB,${range('R', 17, 24)}`, `NH,NB,${range('R', 25, 30)},AFTER`]);
  });

  it.each(MODES)('keeps the rows of tables side by side level (%s; r4-NHsd)', (_name, mode) => {
    const pages = layout(`${sideBySide(rows('A', 30), row(para('BH'), HEADER) + rows('B', 29))}${para('AFTER')}`, mode);
    expect(textsOf(pages)).toEqual([`${range('A', 1, 10)},BH,${range('B', 1, 9)}`, `${range('A', 11, 20)},${range('B', 10, 19)}`, `${range('A', 21, 30)},${range('B', 20, 29)}`, 'AFTER']);
  });

  it.each(MODES)('places a nested cantSplit row whole below the outer header row alone (%s; r3-HH2)', (_name, mode) => {
    // NC (70pt) fits below OH or NH (80pt left), not below both (60pt).
    const nested = table(row(para('NH'), HEADER + exact(20)) + row(lines('A', 6)) + row(lines('C', 7), CANT_SPLIT));
    const pages = layout(`${table(row(para('OH'), HEADER + exact(20)) + row(`${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`, mode);
    expect(textsOf(pages)).toEqual([`OH,NH,${range('A', 1, 6)}`, `OH,${range('C', 1, 7)},R2`, 'AFTER']);
  });

  it('mode 15: repeats no header row of tables side by side (r3-HHside-m15)', () => {
    // N (90pt) fits the band without BH, not the 80pt below it.
    const left = row(para('AH'), HEADER + exact(20)) + row(para('A1'), exact(80)) + row(para('A2'));
    const right = row(para('BH'), HEADER + exact(20)) + row(para('B1'), exact(80)) + row(lines('N', 9), CANT_SPLIT);
    const pages = layout(`${sideBySide(left, right)}${para('AFTER')}`, 15);
    expect(textsOf(pages)).toEqual(['AH,A1,BH,B1', `A2,${range('N', 1, 9)},AFTER`]);
  });

  it('repeats them under the producer setting of a model that states no Word rules', () => {
    // OpenDocument 1.3 part 3 section 9.1.7 repeats the header rows of a
    // table that does not fit a page and excepts no nested table.
    const nested = table(row(para('NH'), HEADER) + rows('N', 30));
    const pages = layout(`${table(row(`${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`, 15, false, { plain: true });
    expect(textsOf(pages)).toEqual([`NH,${range('N', 1, 9)}`, `NH,${range('N', 10, 18)}`, `NH,${range('N', 19, 27)}`, 'NH,N28,N29,N30,R2,AFTER']);
  });

  it('selects a cantSplit row nested below header rows in work linear in the depth', () => {
    const passes = (depth: number) => {
      let nested = table(row(para('H'), HEADER + exact(5)) + row(lines('A', 7)) + row(lines('L', 16), CANT_SPLIT));
      for (let level = 0; level < depth; level += 1) {
        nested = table(row(para(`W${level}`), HEADER + exact(3)) + row(`${nested}<w:p/>`));
      }
      admissions.count = 0;
      const pages = layout(`${nested}${para('AFTER')}`, 15);
      expect(textsOf(pages).at(-1)).toContain('AFTER');
      return admissions.count;
    };
    const [d8, d10, d12, d14] = [8, 10, 12, 14].map(passes);
    // Equal steps in depth cost equal steps in work.
    expect(d10! - d8!).toBeLessThanOrEqual(2 * Math.max(1, d8!));
    expect(d14! - d12!).toBeLessThanOrEqual((d10! - d8!) + 4);
    expect(d14!).toBeLessThan(200);
  }, 60_000);
});
