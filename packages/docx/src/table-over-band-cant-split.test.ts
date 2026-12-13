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
// Counts the table fragments laid out: one for each take that places rows,
// at every nesting depth, and for each probe of a selection.
const fragments = vi.hoisted(() => ({ count: 0 }));
vi.mock('./layout/table-acquisition.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/table-acquisition.js')>();
  return {
    ...actual,
    layoutTableFragment: (...args: Parameters<typeof actual.layoutTableFragment>) => {
      fragments.count += 1;
      return actual.layoutTableFragment(...args);
    },
  };
});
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
 * `columns`: two columns of 80pt. `footnote`: the text of footnote 1.
 * `plain`: the row pagination of a producer that states no Word mode rules
 * (ProducerDocumentSettings.__plainTableRowPagination), the one every table
 * had before the mode rules. */
function layout(
  body: string, compatibilityMode?: 15, narrowed = false,
  { columns = false, footnote, plain = false }: { columns?: boolean; footnote?: string; plain?: boolean } = {},
) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${compatibilityMode ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
      ${footnote ? `<Relationship Id="footnotes" Type="${rel}/footnotes" Target="footnotes.xml"/>` : ''}
      ${narrowed ? `<Relationship Id="header" Type="${rel}/header" Target="header1.xml"/><Relationship Id="footer" Type="${rel}/footer" Target="footer1.xml"/>` : ''}
    </Relationships>`],
    ...(narrowed ? [
      ['word/header1.xml', `<w:hdr xmlns:w="${w}">${lines('HD', 5)}</w:hdr>`] as [string, string],
      ['word/footer1.xml', `<w:ftr xmlns:w="${w}">${lines('FT', 5)}</w:ftr>`] as [string, string],
    ] : []),
    ...(footnote ? [['word/footnotes.xml', `<w:footnotes xmlns:w="${w}"><w:footnote w:id="1">${para(footnote)}</w:footnote></w:footnotes>`] as [string, string]] : []),
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}<w:sectPr>
      ${narrowed ? '<w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/>' : ''}
      <w:pgSz w:w="4000" w:h="2800"/>
      <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="${narrowed ? 520 : 0}" w:footer="${narrowed ? 200 : 0}" w:gutter="0"/>
      ${columns ? '<w:cols w:num="2" w:space="0"/>' : ''}
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults><w:style w:type="table" w:styleId="Grouped"><w:name w:val="Grouped"/></w:style></w:styles>`],
    ...(compatibilityMode ? [['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${compatibilityMode}"/>
    </w:compat></w:settings>`] as [string, string]] : []),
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

// Rows of exact height are decided with the exact rows, not by this rule:
// their treatment here is unchanged.
it.each([['before mode 15', undefined], ['mode 15', 15 as const]])('leaves an exact cantSplit row as it was, one clipped fragment (%s)', (_name, mode) => {
  const exact = '<w:cantSplit/><w:trHeight w:val="2400" w:hRule="exact"/>';
  const pages = layout(`${table(row(lines('L', 12), exact) + row(para('R2')))}${para('AFTER')}`, mode);
  expect(tableOf(pages[0]!)!.clipBounds).toBeDefined();
  expect(textsOf(pages).at(-1)).toBe('R2,AFTER');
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
    // 10pt line of the row is clipped on a page of its own, with no page
    // between them, and the row after it starts on the page after the last.
    const pages = layout(`${table(row(lines('L', count), CANT_SPLIT) + row(para('R2')))}${para('AFTER')}`, 15, true);
    expect(textsOf(pages).slice(0, count + 1)).toEqual([
      ...Array.from({ length: count }, (_, index) => `L0${index + 1}`), 'R2',
    ]);
    expect(pages.slice(0, count).map((page) => (tableOf(page) as TableFragmentLayout).unpaintedOverflowPt)).toEqual(Array(count).fill(0));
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

  it('mode 15: keeps the header rows above a nested exact cantSplit row, clipped below them', () => {
    // Exact rows are outside the rule at every depth: the 90pt exact nested
    // row is clipped at the 80pt the header row leaves.
    const header = row(para('H'), HEADER + exact(20));
    const nested = `${table(row(lines('N', 9), CANT_SPLIT + exact(90)))}<w:p/>`;
    const pages = layout(`${para('BEFORE')}${table(header + row(lines('A', 9)) + row(nested))}${para('AFTER')}`, 15);
    const index = textsOf(pages).findIndex((text) => text.includes('N01'));
    expect(textsOf(pages)[index]).toMatch(/^H,N01/);
    expect(JSON.stringify(tableOf(pages[index]!))).toMatch(/"clipBounds":\{[^}]*"heightPt":80[,}]/);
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
  it('lays out every generated table of unit-less rows', () => {
    let seed = 0x2608;
    const random = () => {
      seed = (seed + 0x6D2B79F5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    // `inCantSplit`: the rows of a table nested in a cantSplit row. Only
    // cantSplit rows, and unit-less rows nested in one, get the height past
    // the band: elsewhere a unit-less row past the band is outside these
    // rules (it does not lay out in either mode, with or without them).
    const rowsOf = (depth: number, inCantSplit: boolean): string[] => {
      let open = false;
      return Array.from({ length: 1 + Math.floor(random() * 3) }, (_, at) => {
        const cantSplit = random() < 0.7;
        const tall = random() < 0.7 ? AT_LEAST : '';
        const trPr = cantSplit ? `${CANT_SPLIT}${tall}` : '';
        const unitLess = cantSplit || !inCantSplit ? trPr : tall;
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
      // (§17.4.37), which show the same texts on the same pages: every
      // track past the band here is a cantSplit row's or nested in one (see
      // rowsOf), so the row rules select it in both encodings. Outside the
      // equivalence: a row without cantSplit whose authored track exceeds
      // the band, which one table clips at the band end and a group keeps
      // whole, as before the rules.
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
});

// WORD_REPEATED_HEADER_ROW_ADMISSION is decided once, by the outermost table.
describe('header rows of nested tables', () => {
  const HEADER = '<w:tblHeader/>';
  const exact = (pt: number) => `<w:trHeight w:val="${pt * 20}" w:hRule="exact"/>`;

  it.each([7, 9])('mode 15: header rows repeated at two nesting levels all repeat above a %i-line cantSplit row, as before the rule', (count) => {
    // Page 1 holds OH, NH and six lines. On page 2 the nested cantSplit row
    // fits a band without the header rows (seven lines fit below either
    // one, nine below neither), not the 60pt below both: both repeat, and
    // the row keeps the band-end clip, on that page only.
    const nested = table(row(para('NH'), HEADER + exact(20)) + row(lines('A', 6)) + row(lines('N', count), CANT_SPLIT));
    const pages = layout(`${table(row(para('OH'), HEADER + exact(20)) + row(`${nested}<w:p/>`))}${para('AFTER')}`, 15);
    expect(textsOf(pages)[1]).toBe(`OH,NH,${range('N', 1, count)}`);
    expect(textsOf(pages).filter((text) => text.includes('N0'))).toHaveLength(1);
  });

  it('mode 15: keeps header rows beside a table whose unit is left out', () => {
    // Two tables side by side. The left one repeats its header row above a
    // row that fits; the right one, without header rows, continues with a
    // 250pt line. The unit left out is not below the header row.
    const tall = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="5000" w:lineRule="exact"/></w:pPr><w:r><w:t>B2</w:t></w:r></w:p>';
    const left = row(para('AH'), HEADER + exact(20)) + row(para('A1'), exact(80)) + row(para('A2'));
    const right = row(para('B1'), exact(100)) + row(tall);
    const pages = layout(`${sideBySide(left, right)}${para('AFTER')}`, 15);
    expect(textsOf(pages)[1]).toBe('AH,A2,B2');
  });

  it('mode 15: header rows repeated by tables side by side all repeat, as before the rule', () => {
    // Both tables repeat a 20pt header row; the right one continues with a
    // 90pt cantSplit row, clipped at the band end below its header row.
    const left = row(para('AH'), HEADER + exact(20)) + row(para('A1'), exact(80)) + row(para('A2'));
    const right = row(para('BH'), HEADER + exact(20)) + row(para('B1'), exact(80)) + row(lines('N', 9), CANT_SPLIT);
    const pages = layout(`${sideBySide(left, right)}${para('AFTER')}`, 15);
    expect(textsOf(pages).slice(1)).toEqual(['AH,A2,BH,N01,N02,N03,N04,N05,N06,N07,N08,N09', 'AFTER']);
    // The two exact header cells, and the right table at its band end
    // (its header row and 80pt of the row).
    expect([...JSON.stringify(tableOf(pages[1]!)).matchAll(/"clipBounds":\{[^}]*"heightPt":([\d.]+)/g)].map((match) => Number(match[1])))
      .toEqual([20, 20, BAND_PT]);
    expect(tableOf(pages[1]!)!.flowBounds.heightPt).toBe(BAND_PT);
  });

  // Word control r3-HHside-m15: neither nested table repeats its header
  // rows on page 2, and the cantSplit row is whole there. Not implemented
  // here: the header rows of nested tables repeat as before the rules.
  it.todo('repeats no header rows of tables nested side by side (r3-HHside-m15)');

  it.each([['exact', undefined], ['exact', 15], ['atLeast', undefined], ['atLeast', 15]] as const)('a group keeps the %s track of a row without cantSplit as before (mode %s)', (rule, mode) => {
    // Adjacent tables of one style (§17.4.37): a 100pt row, then a 250pt
    // row whose one line is bottom-aligned in its track. The row is not one
    // the row rules decide, so the line stays where its track puts it, past
    // the band end (the last 10pt of the 250pt below the 20pt margin).
    const tall = row(para('B'), `<w:trHeight w:val="5000" w:hRule="${rule}"/>`)
      .replace('</w:tcPr>', '<w:vAlign w:val="bottom"/></w:tcPr>');
    const pages = layout(`${table(row(lines('A', 10)), true)}${table(tall, true)}${para('AFTER')}`, mode);
    // The offsets of the blocks that hold the line: the cell's own.
    const offsets: number[] = [];
    JSON.stringify(pages[1]!.layers.body, (_key, value) => {
      if (value && typeof value === 'object' && typeof value.offsetPt === 'number'
        && JSON.stringify(value.layout ?? null).includes('"text":"B"')) offsets.push(value.offsetPt);
      return value;
    });
    expect(offsets).toEqual([240]);
  });

  it('mode 15: the fragment taken with the clip below two repeating tables is final, whatever it repeats', () => {
    // Page 2: both header rows repeat above a cantSplit row of seven lines
    // beside one bottom-aligned line. Taken with the clip, that line lies at
    // the clip end and the nested header rows are left out to show it, so
    // one table repeats: the fragment stands and is not decided again.
    const cell = (content: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
    const wide = (content: string, trPr: string) => row(content, trPr).replace('</w:tcPr>', '<w:gridSpan w:val="2"/></w:tcPr>');
    const nested = table(wide(para('NH'), HEADER + exact(20)) + wide(lines('A', 6), exact(60))
      + `<w:tr><w:trPr>${CANT_SPLIT}</w:trPr>${cell(lines('N', 7))}${cell(para('B'), '<w:vAlign w:val="bottom"/>')}</w:tr>`)
      .replace('<w:gridCol w:w="3200"/>', '<w:gridCol w:w="1600"/><w:gridCol w:w="1600"/>');
    const body = `${table(row(para('OH'), HEADER + exact(20)) + row(`${nested}<w:p/>`))}${para('AFTER')}`;
    const pages = layout(body, 15);
    expect(textsOf(pages).at(-1)).toContain('AFTER');
    admissions.clips = true;
    try {
      expect(JSON.stringify(pages)).toBe(JSON.stringify(layout(body, 15)));
    } finally {
      admissions.clips = false;
    }
    expect(JSON.stringify(pages)).toBe(JSON.stringify(layout(body, 15, false, { plain: true })));
  });

  it.each([
    ['two columns', { columns: true }, ''],
    ['a footnote', { footnote: 'NOTE' }, '<w:p><w:r><w:t>F</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'],
  ] as const)('mode 15: two repeating tables cost at most one extra take for each take, with %s', (_name, options, reference) => {
    // Tables of a column's width; each column, and each footnote remeasure
    // of a page, takes the table again, with or without the rule.
    const nested = half(row(para('NH'), HEADER + exact(20)) + row(lines('A', 6))
      + row(`${reference}${lines('N', 9)}`, CANT_SPLIT) + row(lines('M', 12), CANT_SPLIT) + row(para('N2')));
    const body = `${half(row(para('OH'), HEADER + exact(20)) + row(`${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`;
    const taken = (plain: boolean) => {
      fragments.count = 0;
      const pages = layout(body, 15, false, { ...options, plain });
      expect(textsOf(pages).at(-1)).toContain('AFTER');
      return { pages: JSON.stringify(pages), count: fragments.count };
    };
    const before = taken(true);
    const now = taken(false);
    expect(now.pages).toBe(before.pages);
    expect(now.count).toBeGreaterThan(before.count);
    expect(now.count).toBeLessThanOrEqual(2 * before.count);
  });

  it.each(['outer', 'inner'] as const)('mode 15: a cantSplit row keeps the clip below two repeating tables when the %s one is spaced and bordered', (placement) => {
    // An AutoFit table with 2pt cell spacing and 0.5pt borders: leaving its
    // header rows out frees less than they charge, and its rows need more
    // than their lines. The rule counts the repeating tables, whatever the
    // row would need without them.
    const spaced = (rows: string) => table(rows).replace('<w:tblLayout w:type="fixed"/>', `<w:tblLayout w:type="autofit"/>
      <w:tblCellSpacing w:w="40" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => (
        `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`
      )).join('')}</w:tblBorders>`);
    const [outerTable, innerTable] = placement === 'outer' ? [spaced, table] : [table, spaced];
    for (let count = 5; count <= 12; count += 1) {
      const nested = innerTable(row(para('NH'), HEADER) + row(lines('A', 6)) + row(lines('N', count), CANT_SPLIT) + row(para('N2')));
      const body = `${outerTable(row(para('OH'), HEADER) + row(`${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`;
      const pages = layout(body, 15);
      expect(textsOf(pages).some((text) => text.startsWith('OH,NH,N01')), `${count} lines`).toBe(true);
      admissions.clips = true;
      try {
        expect(JSON.stringify(pages), `${count} lines`).toBe(JSON.stringify(layout(body, 15)));
      } finally {
        admissions.clips = false;
      }
    }
  });

  it('mode 15: a cantSplit row a band without header rows holds keeps the clip below two repeating tables', () => {
    // Deterministic pseudo-random header heights and row lengths
    // (mulberry32): page 1 is filled by both header rows and the lines; the
    // nested cantSplit row starts page 2 below both. Whatever it needs, up
    // to the band, the layout is the one with the band-end clip.
    let seed = 0x2608b;
    const random = () => {
      seed = (seed + 0x6D2B79F5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    for (let index = 0; index < 60; index += 1) {
      const outer = 10 * (1 + Math.floor(random() * 3));
      const inner = 10 * (1 + Math.floor(random() * 3));
      const count = 1 + Math.floor(random() * 10);
      const nested = table(row(para('NH'), HEADER + exact(inner)) + row(lines('A', (BAND_PT - outer - inner) / 10))
        + row(lines('N', count), CANT_SPLIT) + row(para('N2')));
      const body = `${table(row(para('OH'), HEADER + exact(outer)) + row(`${nested}<w:p/>`) + row(para('R2')))}${para('AFTER')}`;
      const byMode = JSON.stringify(layout(body, 15));
      admissions.clips = true;
      try {
        expect(byMode, `case ${index}: ${outer}/${inner}/${count}`).toBe(JSON.stringify(layout(body, 15)));
      } finally {
        admissions.clips = false;
      }
    }
  }, 60_000);

  // Word controls r3-HH2-m15 and r3-HH2-pre: in both modes page 2 repeats
  // the outer table's header rows only, and the nested cantSplit row is
  // whole below them. Not implemented here: the header rows of nested
  // tables repeat as before the rules.
  it.todo('repeats the header rows of the outer table only (r3-HH2-m15, r3-HH2-pre)');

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
