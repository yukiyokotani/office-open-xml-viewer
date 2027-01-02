import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it, vi } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { TableLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// A row whose cell margins (§17.4.68) alone exceed the page's body band, with
// a table nested in the cell. The nested table takes a unit in the empty
// content band, so the row progressed and nothing bounded its own box: the
// fragment charged more than the band on every page and layout ended with
// "Table footnote admission did not converge".

// The over-band policy can be switched off for a comparison layout: a
// context that keeps an over-band fragment must lay out exactly as it does
// without the policy.
const policy = vi.hoisted(() => ({ disabled: false }));
vi.mock('./layout/table-compatibility.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/table-compatibility.js')>();
  return {
    ...actual,
    tableFragmentPastBandPt: (...args: Parameters<typeof actual.tableFragmentPastBandPt>) => (
      policy.disabled ? 0 : actual.tableFragmentPastBandPt(...args)
    ),
  };
});

// Every fragment the body, a floating table or a note asks for, with all
// its metadata (the hidden overflow it charges is not part of a page).
const taken = vi.hoisted(() => ({ log: [] as string[] }));
vi.mock('./layout/table-pagination.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/table-pagination.js')>();
  return {
    ...actual,
    takeTableFragment: (...args: Parameters<typeof actual.takeTableFragment>) => {
      const result = actual.takeTableFragment(...args);
      taken.log.push(JSON.stringify(result));
      return result;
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
// `styled` names the table style of the fixture: adjacent tables of one
// style, with no paragraph between them, are laid out as one group.
const STYLE = '<w:tblStyle w:val="Grouped"/>';
const table = (rows: string, styled = false) => `<w:tbl><w:tblPr>${styled ? STYLE : ''}<w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>${rows}</w:tbl>`;
const row = (content: string, margins = '') => `<w:tr><w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>${
  margins ? `<w:tcMar>${margins}</w:tcMar>` : ''}</w:tcPr>${content}</w:tc></w:tr>`;
const nested = (rows: number) => `${table(Array.from({ length: rows }, (_, i) => row(para(`N${i + 1}`))).join(''))}<w:p/>`;

function layout(body: string, compatibilityMode?: 15, parts: { note?: string; header?: string } = {}) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      <Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/>
      ${parts.header ? `<Relationship Id="header" Type="${rel}/header" Target="header1.xml"/>` : ''}
      ${compatibilityMode ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}<w:sectPr>
      ${parts.header ? `<w:headerReference w:type="default" r:id="header" xmlns:r="${rel}"/>` : ''}
      <w:pgSz w:w="4000" w:h="2800"/>
      <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults><w:style w:type="table" w:styleId="Grouped"><w:name w:val="Grouped"/></w:style></w:styles>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">
      <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
      <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
      <w:footnote w:id="1">${parts.note ?? para('NOTE')}</w:footnote></w:footnotes>`],
    ...(parts.header ? [['word/header1.xml', `<w:hdr xmlns:w="${w}">${parts.header}</w:hdr>`] as [string, string]] : []),
    ...(compatibilityMode ? [['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>
      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${compatibilityMode}"/>
    </w:compat></w:settings>`] as [string, string]] : []),
  ]);
  const { document } = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes))));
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

const tablesOf = (pages: ReturnType<typeof layout>) => pages.map((page) => page.layers.body
  .filter((node): node is TableLayout => node.kind === 'table'));
const textOf = (page: ReturnType<typeof layout>[number]) => JSON.stringify(page.layers.body);

const top = (pt: number) => `<w:top w:w="${pt * 20}" w:type="dxa"/>`;
const bottom = (pt: number) => `<w:bottom w:w="${pt * 20}" w:type="dxa"/>`;

// Mode 15 paints the nested row past its band (WORD_OVER_BAND_CELL_UNIT), and
// the paragraph that ends the cell after it starts the next page, a fragment
// of the row that repeats its margins, as the Windows Word controls of a 5pt
// top margin over a nested row in a 4pt band show.
it.each([
  ['before mode 15', undefined, top(101), [1, 0]],
  ['mode 15', 15 as const, top(101), [1, 1, 0]],
  ['mode 15, top and bottom margins together', 15 as const, top(60) + bottom(41), [1, 1, 0]],
])('places a nested table under cell margins taller than the band (%s)', (_name, mode, margins, perPage) => {
  const pages = layout(`${table(row(nested(1), margins))}${para('AFTER')}`, mode);
  // Each fragment of the row charges no more than the band, and the
  // paragraph after the table starts the next page.
  const tables = tablesOf(pages);
  expect(tables.map((page) => page.length)).toEqual(perPage);
  for (const fragment of tables.flat()) expect(fragment.flowBounds.heightPt).toBeLessThanOrEqual(BAND_PT);
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

it('continues a nested table under such margins one unit per page', () => {
  const pages = layout(`${table(row(nested(3), top(101)))}${para('AFTER')}`, 15);
  const tables = tablesOf(pages);
  // Every fragment repeats the cell margins, so each page takes one nested
  // row, and the paragraph that ends the cell one more; the pagination ends
  // and the following paragraph is placed.
  expect(tables.filter((page) => page.length > 0)).toHaveLength(4);
  for (const fragment of tables.flat()) expect(fragment.flowBounds.heightPt).toBeLessThanOrEqual(BAND_PT);
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

it('keeps a row whose cell margins exactly fill the band unclipped', () => {
  const pages = layout(`${table(row(nested(1), top(100)))}${para('AFTER')}`, 15);
  const fragment = tablesOf(pages)[0]![0]!;
  expect(fragment.flowBounds.heightPt).toBe(BAND_PT);
  expect(fragment.clipBounds).toBeUndefined();
});

it.each([
  ['before mode 15', undefined, [0, 1, 0]],
  ['mode 15', 15 as const, [0, 1, 1, 0]],
])('moves such a row from a page that holds other content to a fresh page (%s)', (_name, mode, perPage) => {
  const pages = layout(`${para('BEFORE')}${table(row(nested(1), top(101)))}${para('AFTER')}`, mode);
  // The row's box exceeds what is left below the paragraph and a fresh page
  // offers more room: the table starts page 2, clipped at its band end.
  const tables = tablesOf(pages);
  expect(tables.map((page) => page.length)).toEqual(perPage);
  expect(tables[1]![0]!.flowBounds.heightPt).toBeLessThanOrEqual(BAND_PT);
  expect(textOf(pages[0]!)).toContain('BEFORE');
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

it('moves a row whose margins exceed only the rest of the page, unclipped', () => {
  // 60 pt of margin below nine lines: the fresh band holds the whole row.
  const before = Array.from({ length: 9 }, (_, i) => para(`P${i + 1}`)).join('');
  const pages = layout(`${before}${table(row(nested(1), top(60)))}${para('AFTER')}`, 15);
  const tables = tablesOf(pages);
  expect(tables.map((page) => page.length)).toEqual([0, 1]);
  expect(tables[1]![0]!.clipBounds).toBeUndefined();
  expect(tables[1]![0]!.flowBounds.heightPt).toBe(70);
  expect(textOf(pages[1]!)).toContain('AFTER');
});

it('charges no hidden page for margins far taller than the band', () => {
  // Every fragment repeats the 1500 pt margin. Its overflow is the same
  // unusable box each time and takes no page of its own: one page per
  // nested row, then the paragraph.
  const rows = 40;
  const pages = layout(`${table(row(nested(rows), top(1500)))}${para('AFTER')}`, 15);
  expect(pages.length).toBeLessThanOrEqual(rows + 2);
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

it.each([
  ['before mode 15', undefined, [0, 1, 0]],
  ['mode 15', 15 as const, [0, 1, 1, 0]],
])('moves such a row below a paragraph with a footnote to a fresh page (%s)', (_name, mode, perPage) => {
  const noted = '<w:p><w:r><w:t>BEFORE</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
  const pages = layout(`${noted}${table(row(nested(1), top(101)))}${para('AFTER')}`, mode);
  expect(tablesOf(pages).map((page) => page.length)).toEqual(perPage);
  expect(pages[0]!.layers.notes.length).toBeGreaterThan(0);
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

// Rows of several cells, 160 pt wide in all.
const cells = (contents: readonly string[], margins: string) => {
  const width = Math.floor(3200 / contents.length);
  return `<w:tr>${contents.map((content) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${
    margins ? `<w:tcMar>${margins}</w:tcMar>` : ''}</w:tcPr>${content}</w:tc>`).join('')}</w:tr>`;
};
const grid = (columns: number, rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid>${`<w:gridCol w:w="${Math.floor(3200 / columns)}"/>`.repeat(columns)}</w:tblGrid>${rows}</w:tbl>`;
const paragraphs = (count: number) => Array.from({ length: count }, (_, i) => para(`P${i + 1}`)).join('');

it.each([
  ['before mode 15', undefined],
  ['mode 15', 15 as const],
])('charges no hidden page when a sibling cell is recovered beside the nested table (%s)', (_name, mode) => {
  // The paragraphs of the second cell are recovered one unit a page; the
  // fragment is still the row's over-band box and nothing else.
  const pages = layout(`${grid(2, cells([nested(3), paragraphs(3)], top(1500)))}${para('AFTER')}`, mode);
  expect(pages.length).toBeLessThanOrEqual(3 + 2);
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

it('keeps the page count within the units of the table for any mix of cells and margins', () => {
  // Deterministic pseudo-random tables (mulberry32): one to three rows of one
  // to three cells, each empty, of paragraphs or of a nested table, under
  // top and bottom cell margins from 0 to 10000 pt, alone or below a
  // paragraph, in both modes. Whatever the margins hide, the table advances
  // by at least one unit a page and its overflow takes no page of its own.
  let seed = 0x2505;
  const random = () => {
    seed = (seed + 0x6D2B79F5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const pick = <T,>(items: readonly T[]): T => items[Math.floor(random() * items.length)]!;
  const MARGINS_PT = [0, 0, 5, 45, 95, 99, 100, 101, 150, 1500, 10000];
  for (let sample = 0; sample < 60; sample += 1) {
    let units = 0;
    const rows = Array.from({ length: 1 + Math.floor(random() * 3) }, () => {
      const columns = 1 + Math.floor(random() * 3);
      const contents = Array.from({ length: columns }, () => {
        const count = 1 + Math.floor(random() * 4);
        const kind = pick(['empty', 'paragraphs', 'nested'] as const);
        if (kind === 'empty') { units += 1; return '<w:p/>'; }
        // A nested table is followed by the cell's closing paragraph.
        units += kind === 'nested' ? count + 1 : count;
        return kind === 'nested' ? nested(count) : paragraphs(count);
      });
      return { columns, xml: cells(contents, top(pick(MARGINS_PT)) + bottom(pick(MARGINS_PT))) };
    });
    // Rows of different cell counts go to tables of their own.
    const body = `${random() < 0.5 ? para('BEFORE') : ''}${
      rows.map((item) => grid(item.columns, item.xml)).join('')}${para('AFTER')}`;
    for (const mode of [undefined, 15 as const]) {
      const pages = layout(body, mode);
      expect(pages.length, `sample ${sample}, mode ${mode ?? 'pre-15'}`).toBeLessThanOrEqual(units + rows.length + 3);
      expect(textOf(pages.at(-1)!), `sample ${sample}`).toContain('AFTER');
    }
  }
}, 60_000);

// A grid of three 1.6 cm columns whose rows state their own properties.
interface GridCell {
  readonly content: string;
  readonly span?: number;
  readonly merge?: 'restart' | 'continue';
  readonly margins?: string;
}
const gridRow = (rowCells: readonly GridCell[], properties = '') => `<w:tr>${
  properties ? `<w:trPr>${properties}</w:trPr>` : ''}${rowCells.map((cell) => `<w:tc><w:tcPr>
    <w:tcW w:w="${1000 * (cell.span ?? 1)}" w:type="dxa"/>${cell.span ? `<w:gridSpan w:val="${cell.span}"/>` : ''}${
  cell.merge ? `<w:vMerge w:val="${cell.merge}"/>` : ''}${
  cell.margins ? `<w:tcMar>${cell.margins}</w:tcMar>` : ''}</w:tcPr>${cell.content}</w:tc>`).join('')}</w:tr>`;
const gridTable = (columns: number, rows: string, properties = '') => `<w:tbl><w:tblPr>${properties}<w:tblW w:w="${1000 * columns}" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(columns)}</w:tblGrid>${rows}</w:tbl>`;
const height = (pt: number, rule: 'exact' | 'atLeast') => `<w:trHeight w:val="${pt * 20}" w:hRule="${rule}"/>`;

it.each([
  ['before mode 15', undefined, height(40, 'exact'), ''],
  ['mode 15', 15 as const, height(40, 'exact'), ''],
  ['before mode 15, cantSplit atLeast rows', undefined, `<w:cantSplit/>${height(40, 'atLeast')}`, '<w:cantSplit/>'],
  ['mode 15, cantSplit atLeast rows', 15 as const, `<w:cantSplit/>${height(40, 'atLeast')}`, '<w:cantSplit/>'],
])('bounds a vertically merged cell whose margins exceed the band (%s)', (_name, mode, first, second) => {
  // The continuation row is admitted whole on its retained track, and its
  // merged cell's margins give it more than the band only once the fragment
  // that opens with it is laid out.
  const pages = layout(`${gridTable(2, [
    gridRow([{ content: nested(1), merge: 'restart', margins: top(101) }, { content: para('A') }], first),
    gridRow([{ content: '<w:p/>', merge: 'continue', margins: top(101) }, { content: para('B') }], second),
  ].join(''))}${para('AFTER')}`, mode);
  for (const fragment of tablesOf(pages).flat()) expect(fragment.flowBounds.heightPt).toBeLessThanOrEqual(BAND_PT);
  expect(pages.length).toBeLessThanOrEqual(4);
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

it('keeps a vertically merged cell whose margins exactly fill the band unclipped', () => {
  // B stands below the margin of its row (WORD_ROW_SHARED_VERTICAL_CELL_MARGINS).
  const pages = layout(`${gridTable(2, [
    gridRow([{ content: nested(1), merge: 'restart', margins: top(100) }, { content: para('A') }], height(40, 'exact')),
    gridRow([{ content: '<w:p/>', merge: 'continue', margins: top(90) }, { content: para('B') }]),
  ].join(''))}${para('AFTER')}`, 15);
  expect(pages).toHaveLength(3);
  for (const fragment of tablesOf(pages).flat()) expect(fragment.clipBounds).toBeUndefined();
});

// Deterministic pseudo-random three-column tables (mulberry32): one to four
// rows of auto, atLeast or exact height, splittable or cantSplit, with
// horizontally spanned cells and vertical merge chains in the first column,
// cells empty, of paragraphs or of a nested table under top and bottom
// margins from 0 to 10000 pt. The rows form one table, or adjacent tables
// with or without a paragraph between them; `properties` are the table
// properties of each.
function generator(start: number) {
  let seed = start;
  const random = () => {
    seed = (seed + 0x6D2B79F5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const pick = <T,>(items: readonly T[]): T => items[Math.floor(random() * items.length)]!;
  const MARGINS_PT = [0, 0, 0, 5, 45, 95, 99, 100, 101, 150, 1500, 10000];
  const HEIGHTS_PT = [10, 40, 71, 100, 101, 150];
  const tables = (properties: string) => {
    let units = 0;
    const content = (): string => {
      const count = 1 + Math.floor(random() * 3);
      const kind = pick(['empty', 'paragraphs', 'nested'] as const);
      if (kind === 'empty') { units += 1; return '<w:p/>'; }
      units += kind === 'nested' ? count + 1 : count;
      return kind === 'nested' ? nested(count) : paragraphs(count);
    };
    const margins = () => top(pick(MARGINS_PT)) + bottom(pick(MARGINS_PT));
    const rowCount = 1 + Math.floor(random() * 4);
    // A merge chain in the first column keeps the margins of its first cell.
    let chain: string | null = null;
    const rows = Array.from({ length: rowCount }, (_, index) => {
      const rowCells: GridCell[] = [];
      if (chain !== null && random() < 0.7) {
        units += 1;
        rowCells.push({ content: '<w:p/>', merge: 'continue', margins: chain });
      } else if (index + 1 < rowCount && random() < 0.5) {
        chain = margins();
        rowCells.push({ content: content(), merge: 'restart', margins: chain });
      } else {
        chain = null;
        rowCells.push({ content: content(), margins: margins() });
      }
      if (random() < 0.4) rowCells.push({ content: content(), span: 2, margins: margins() });
      else rowCells.push({ content: content(), margins: margins() }, { content: content(), margins: margins() });
      const rule = pick(['auto', 'auto', 'atLeast', 'exact'] as const);
      return gridRow(rowCells, `${random() < 0.3 ? '<w:cantSplit/>' : ''}${
        rule === 'auto' ? '' : height(pick(HEIGHTS_PT), rule)}`);
    });
    const parts: string[] = [];
    let open = '';
    rows.forEach((xml, index) => {
      if (index > 0 && random() < 0.4) {
        parts.push(gridTable(3, open, properties), pick(['', para('BETWEEN')]));
        open = '';
      }
      open += xml;
    });
    return { xml: `${parts.join('')}${gridTable(3, open, properties)}`, units, rowCount };
  };
  return { random, tables };
}

it('keeps the page count within the units of the table for any row and cell geometry', () => {
  // The generated tables alone or below a paragraph, of one table style
  // (adjacent ones are then laid out as one group) or of none, in both
  // modes. Whatever the selection path, no fragment leaves the band.
  const { random, tables } = generator(0x2605);
  for (let sample = 0; sample < 120; sample += 1) {
    const { xml, units, rowCount } = tables(random() < 0.6 ? STYLE : '');
    const body = `${random() < 0.5 ? para('BEFORE') : ''}${xml}${para('AFTER')}`;
    for (const mode of [undefined, 15 as const]) {
      const label = `sample ${sample}, mode ${mode ?? 'pre-15'}`;
      const pages = layout(body, mode);
      expect(pages.length, label).toBeLessThanOrEqual(units + rowCount + 3);
      expect(textOf(pages.at(-1)!), label).toContain('AFTER');
    }
  }
}, 60_000);

it.each([
  ['before mode 15', undefined, 3],
  ['mode 15', 15 as const, 4],
])('bounds such a row in the second of two adjacent tables (%s)', (_name, mode, maxPages) => {
  // Tables of the same properties with no paragraph between them are laid
  // out as one group, through an acquisition of their own.
  const pages = layout(`${table(row(para('FIRST')), true)}${table(row(nested(1), top(101)), true)}${para('AFTER')}`, mode);
  for (const fragment of tablesOf(pages).flat()) expect(fragment.flowBounds.heightPt).toBeLessThanOrEqual(BAND_PT);
  expect(pages.length).toBeLessThanOrEqual(maxPages);
  expect(textOf(pages.at(-1)!)).toContain('AFTER');
});

// A floating table (§17.4.58) 5 pt below its anchor paragraph, whose cell
// holds an optional framed paragraph, an in-flow table whose cell has
// `marginPt` of top margin over a nested table, and a closing paragraph.
const floating = (marginPt: number, framed: boolean) => `${para('ANCHOR')}<w:tbl><w:tblPr>
  <w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="0" w:tblpY="100"/>
  <w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>${row(`${framed
    ? '<w:p><w:pPr><w:framePr w:w="3200" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="400" w:y="400"/></w:pPr><w:r><w:t>FRAMED</w:t></w:r></w:p>'
    : ''}${table(row(nested(1), top(marginPt)))}${para('INNER')}`)}</w:tbl>${para('AFTER')}`;
const occurrences = (page: ReturnType<typeof layout>[number], text: string) => textOf(page).split(`"${text}"`).length - 1;

// The generated tables in each context that keeps an over-band fragment:
// the layout, or the error it ends with, is the one without the policy.
const FLOATING = '<w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="0" w:tblpY="100"/>';
const outcome = (run: () => ReturnType<typeof layout>, fragments = true): string => {
  taken.log.length = 0;
  let pages: string;
  try { pages = JSON.stringify(run()); } catch (error) { pages = String(error); }
  return fragments ? `${pages}\n${taken.log.join('\n')}` : pages;
};
// A floating table keeps an over-band fragment
// (TableFragmentContext.keepsOverBandFragment), and the tables in its cell
// with it: the row under the margin is selected as it was before the
// over-band policy, not deferred to a page with more room. The numbers of
// each page are the occurrences of FRAMED, INNER and AFTER and the count of
// in-flow tables. The row of the floating table goes on over the pages.
it.each([undefined, 15 as const].flatMap((mode) => [
  [mode, true, 86, '3/0/0/1 0/0/0/1 0/3/3/1'],
  [mode, true, 100, '3/0/0/1 0/0/0/1 0/3/3/1'],
  [mode, true, 150, '0/0/0/0 3/0/0/1 0/3/3/1'],
  [mode, false, 86, '0/0/0/0 0/0/0/1 0/3/3/1'],
  [mode, false, 100, '0/0/0/0 0/0/0/1 0/3/3/1'],
  [mode, false, 150, '0/0/0/0 0/0/0/1 0/3/3/1'],
] as const))('lays a floating table out as before the policy (mode %s, framed %s, %i pt margin)', (mode, framed, marginPt, expected) => {
  const pages = layout(floating(marginPt, framed), mode);
  expect(pages.map((page) => [
    occurrences(page, 'FRAMED'), occurrences(page, 'INNER'), occurrences(page, 'AFTER'), tablesOf([page])[0]!.length,
  ].join('/')).join(' ')).toBe(expected);
  const withPolicy = outcome(() => layout(floating(marginPt, framed), mode));
  policy.disabled = true;
  try {
    expect(outcome(() => layout(floating(marginPt, framed), mode)) === withPolicy).toBe(true);
  } finally { policy.disabled = false; }
});

it.each([
  ['before mode 15', undefined, 310],
  ['mode 15', 15 as const, 300],
])('places a floating cantSplit row over the band as WORD_FLOATING_TABLE_TALL_ROW has it (%s)', (_name, mode, heightPt) => {
  // Whole before mode 15, and in mode 15 as the same row without cantSplit.
  const body = (properties: string) => `${para('ANCHOR')}${gridTable(1, gridRow([{ content: nested(1), margins: top(300) }], properties), FLOATING)}${para('AFTER')}`;
  const run = outcome(() => layout(body('<w:cantSplit/>'), mode));
  expect(run).not.toContain('"unpaintedOverflowPt":210');
  expect(tablesOf(layout(body('<w:cantSplit/>'), mode))[1]![0]!.flowBounds.heightPt).toBe(heightPt);
  if (mode === 15) {
    expect(tablesOf(layout(body(''), mode))[1]![0]!.flowBounds.heightPt).toBe(heightPt);
  }
});

it.each([
  ['a floating table', [undefined, 15] as const, true,
    (xml: (properties: string) => string) => ({ body: `${para('ANCHOR')}${xml(FLOATING)}${para('AFTER')}` })],
  ['tables in the cell of a floating table', [undefined, 15] as const, true, (xml: (properties: string) => string) => ({
    body: `${para('ANCHOR')}${gridTable(3, gridRow([{ content: `${xml('')}<w:p/>`, span: 3 }]), FLOATING)}${para('AFTER')}`,
  })],
  ['tables in a footnote', [undefined, 15] as const, true, (xml: (properties: string) => string) => ({
    body: '<w:p><w:r><w:t>BEFORE</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
    parts: { note: `${xml('')}${para('NOTE')}` },
  })],
  // A header that extends past its margin narrows the body before mode 15:
  // the trial of such a page start and the whole row it places (through the
  // empty-interval context) keep an over-band fragment. In mode 15 the body
  // is an ordinary band, where the policy applies. A table that starts below
  // other content of such a page is asked for in an ordinary context first,
  // so the pages are compared here and not every fragment asked for.
  ['a story-narrowed page start', [undefined] as const, false, (xml: (properties: string) => string) => ({
    body: `${xml('')}${para('AFTER')}`, parts: { header: paragraphs(7) },
  })],
] as const)('lays out %s as without the over-band policy', (_name, modes, fragments, document) => {
  const { tables } = generator(0x2606);
  for (let sample = 0; sample < 40; sample += 1) {
    let rows = 0;
    const { body, parts } = document((properties) => {
      const generated = tables(properties);
      rows = generated.rowCount;
      return generated.xml;
    }) as { body: string; parts?: { note?: string; header?: string } };
    expect(rows).toBeGreaterThan(0);
    for (const mode of modes) {
      const label = `sample ${sample}, mode ${mode ?? 'pre-15'}`;
      const withPolicy = outcome(() => layout(body, mode, parts), fragments);
      policy.disabled = true;
      let without: string;
      try { without = outcome(() => layout(body, mode, parts), fragments); } finally { policy.disabled = false; }
      expect(withPolicy === without, label).toBe(true);
    }
  }
}, 120_000);

it('encloses a nested row painted past the band in the box of the row around it', () => {
  // docx-109 in Word: the outer bottom rule lies below the nested row, which
  // follows a top margin taller than the band.
  const pages = tablesOf(layout(table(row(nested(1), top(101))) + para('AFTER'), 15));
  const outer = pages[0]![0]!;
  const cell = outer.rows[0]!.cells[0]!;
  expect(cell.flowBounds.heightPt).toBeCloseTo(101 + 10, 6);
  expect(cell.blocks[0]!.advancePt).toBeCloseTo(10, 6);
  // The page is charged the band alone.
  expect(outer.advancePt).toBeCloseTo(BAND_PT, 6);
});
