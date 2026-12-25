import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { TableLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_OVER_BAND_EXACT_ROW: a row of exact height (§17.4.80) that the band
// does not hold is one unit, never cut between its lines. Each case below is
// the synthetic shape of a Windows Word PDF control of #2505: a 200x140pt
// page with 20pt margins, a 100pt body band of exact 10pt lines.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const BAND_PT = 100;
const NOTE_REF = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
const para = (text: string, reference = false) =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r>${reference ? NOTE_REF : ''}</w:p>`;
const lines = (prefix: string, count: number, referenceOnFirst = false) => Array.from({ length: count }, (_, i) => (
  para(`${prefix}${String(i + 1).padStart(2, '0')}`, referenceOnFirst && i === 0))).join('');
const exact = (pt: number) => `<w:trHeight w:val="${pt * 20}" w:hRule="exact"/>`;
const HEADER = '<w:tblHeader/>';
const cell = (content: string, tcPr = '', width = 3200) =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
const row = (content: string, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cell(content)}</w:tr>`;
const table = (rows: string, columns = [3200]) => `<w:tbl><w:tblPr><w:tblW w:w="${columns.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid>${columns.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
/** A row holding a nested table of `rows`, then the end-of-cell paragraph. */
const nestedRow = (rows: string, trPr = '') => row(`${table(rows)}<w:p/>`, trPr);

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

type Options = Readonly<{ mode?: 15; footnote?: boolean; plain?: boolean; pageHeight?: number; bottomMargin?: number }>;
function layout(body: string, {
  mode, footnote = false, plain = false, pageHeight = 2800, bottomMargin = 400,
}: Options = {}) {
  const separator = (role: string, id: number) =>
    `<w:footnote w:type="${role}" w:id="${id}"><w:p><w:r><w:${role}/></w:r></w:p></w:footnote>`;
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${mode || footnote ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
      ${footnote ? `<Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/>` : ''}
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}<w:sectPr>
      <w:pgSz w:w="4000" w:h="${pageHeight}"/>
      <w:pgMar w:top="400" w:right="400" w:bottom="${bottomMargin}" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults></w:styles>`],
    ...(footnote ? [['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">${separator('separator', -1)}${separator('continuationSeparator', 0)}<w:footnote w:id="1">${para('NOTE')}</w:footnote></w:footnotes>`] as [string, string]] : []),
    ...(mode || footnote ? [['word/settings.xml', `<w:settings xmlns:w="${w}">
      ${footnote ? '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>' : ''}
      ${mode ? `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>` : ''}
    </w:settings>`] as [string, string]] : []),
  ]);
  const parsed = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
  const document = plain ? { ...parsed, settings: { ...parsed.settings, __plainTableRowPagination: true } } : parsed;
  const services = createLayoutServices(document, { measureContext: stubMeasure, allowFootnoteContinuation: true });
  return layoutDocument(document, services, { currentDateMs: 0 }).pages;
}

type Pages = ReturnType<typeof layout>;
/** The texts laid out on each page, in order (painted or past a clip). */
const textsOf = (pages: Pages) => pages.map((page) => {
  const texts: string[] = [];
  JSON.stringify(page.layers.body, (_key, value) => {
    if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
    return value;
  });
  return texts.join(',');
});
const tableOf = (page: Pages[number]) => page.layers.body.find((node): node is TableLayout => node.kind === 'table');
/** The clips of the page's body tables, nested ones included, as [top,
 * height], but for `tracksPt`: the clips of exact rows' own tracks. */
const clipsOf = (page: Pages[number], ...tracksPt: number[]) => {
  const clips: [number, number][] = [];
  JSON.stringify(page.layers.body, (key, value) => {
    if (key === 'clipBounds' && value && !tracksPt.includes(value.heightPt)) clips.push([value.yPt, value.heightPt]);
    return value;
  });
  return clips;
};
const range = (prefix: string, from: number, to: number) => Array.from({ length: to - from + 1 }, (_, i) => `${prefix}${String(from + i).padStart(2, '0')}`).join(',');
const MODES = [['without compatibilityMode', undefined], ['mode 15', 15 as const]] as const;

describe('an exact row the band does not hold', () => {
  it.each(MODES)('moves whole to a fresh band that holds it (%s)', (_name, mode) => {
    // An exact 20pt row of two lines with 10pt left on the page.
    const pages = layout(`${lines('P', 9)}${table(row(lines('L', 2), exact(20)) + row(para('R2')))}${para('AFTER')}`, { mode });
    expect(textsOf(pages)).toEqual([range('P', 1, 9), `${range('L', 1, 2)},R2,AFTER`]);
  });

  it.each([
    ...MODES.map(([name, mode]) => [name, mode, ''] as const),
    ...MODES.map(([name, mode]) => [`${name}, cantSplit`, mode, '<w:cantSplit/>'] as const),
  ])('is placed once, the next row on the next page (%s)', (_name, mode, cantSplit) => {
    // Exact 120pt and 250pt rows of twelve and twenty-five lines.
    for (const [heightPt, count] of [[120, 12], [250, 25]] as const) {
      const pages = layout(`${table(row(lines('L', count), cantSplit + exact(heightPt)) + row(para('R2')))}${para('AFTER')}`, { mode });
      expect(textsOf(pages)).toEqual([range('L', 1, count), 'R2,AFTER']);
      const placed = tableOf(pages[0]!)!;
      // It charges the band; mode 15 paints it past the band, an omitted
      // mode clips it at the band end.
      expect(placed.flowBounds.heightPt).toBe(BAND_PT);
      expect(placed.clipBounds?.heightPt).toBe(mode ? undefined : BAND_PT);
    }
  });

  it.each(MODES)('moves to a fresh band from below other content (%s)', (_name, mode) => {
    const pages = layout(`${lines('P', 3)}${table(row(lines('L', 12), exact(120)) + row(para('R2')))}${para('AFTER')}`, { mode });
    expect(textsOf(pages)).toEqual([range('P', 1, 3), range('L', 1, 12), 'R2,AFTER']);
    expect(tableOf(pages[1]!)!.clipBounds?.heightPt).toBe(mode ? undefined : BAND_PT);
  });

  it('mode 15: a table that ends on a page whose header row it left out ends that page', () => {
    // A 61pt header row and a row of two lines on page 1; the exact 40pt row
    // does not fit the 39pt below the header row. Page 2 holds it without
    // the header row, and the last row; the paragraph after the table starts
    // page 3. Without compatibilityMode the header row is kept above the
    // row, painted 1pt past the band, and the last row follows it on page 3.
    const body = `${table(row(lines('H', 6), HEADER + exact(61)) + row(lines('A', 2)) + row(lines('L', 4), exact(40)) + row(para('R3')))}${para('AFTER')}`;
    expect(textsOf(layout(body, { mode: 15 }))).toEqual([
      `${range('H', 1, 6)},${range('A', 1, 2)}`, `${range('L', 1, 4)},R3`, 'AFTER',
    ]);
    expect(textsOf(layout(body))).toEqual([
      `${range('H', 1, 6)},${range('A', 1, 2)}`, `${range('H', 1, 6)},${range('L', 1, 4)}`, `${range('H', 1, 6)},R3,AFTER`,
    ]);
  });

  it.each([[120, 12], [250, 25]] as const)('below a repeated header row: %ipt (both modes)', (heightPt, count) => {
    // A 20pt header row and a row of two lines on page 1; the exact row does
    // not fit the 80pt below the header row on page 2. Mode 15 leaves the
    // header row out of that page; an omitted mode keeps it and paints the
    // row from its top for one band height (40-140pt, here the page edge).
    // The header row returns on page 3.
    const body = `${table(row(para('H'), HEADER + exact(20)) + row(lines('A', 2)) + row(lines('L', count), exact(heightPt)) + row(para('R3')))}${para('AFTER')}`;
    const mode15 = layout(body, { mode: 15 });
    expect(textsOf(mode15)).toEqual([`H,${range('A', 1, 2)}`, range('L', 1, count), 'H,R3,AFTER']);
    expect(tableOf(mode15[1]!)!.clipBounds).toBeUndefined();
    const before = layout(body);
    expect(textsOf(before)).toEqual([`H,${range('A', 1, 2)}`, `H,${range('L', 1, count)}`, 'H,R3,AFTER']);
    const clip = tableOf(before[1]!)!.clipBounds!;
    expect([clip.yPt, clip.heightPt]).toEqual([20, 20 + BAND_PT]);
  });

  it('without compatibilityMode: paints a row below a header row for one band from its top (docx-115)', () => {
    // The public specimen: on page 5 a one-line (12pt) header row heads an
    // exact 70-line row on a 720pt band. Word paints lines 1-60 of the row,
    // not the lines the page would hold below the bottom margin.
    const bytes = readFileSync(new URL('../public/corpus/docx-115-exact-row-over-page-no-compat.docx', import.meta.url));
    const document = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
    const pages = layoutDocument(document, createLayoutServices(document, { measureContext: stubMeasure }), { currentDateMs: 0 }).pages;
    const placed = tableOf(pages[4]!)!;
    const clipEndPt = placed.clipBounds!.yPt + placed.clipBounds!.heightPt;
    const painted: string[] = [];
    for (const placedRow of placed.rows) for (const cell of placedRow.cells) for (const block of cell.blocks) {
      const layout = block.layout;
      if (layout.kind !== 'paragraph') continue;
      for (const line of layout.lines) {
        if (cell.flowBounds.yPt + block.offsetPt - layout.flowBounds.yPt + line.bounds.yPt + 1e-6 >= clipEndPt) continue;
        painted.push(line.placements.flatMap((item) => (item.kind === 'text' ? [item.text] : [])).join(''));
      }
    }
    expect(painted[0]).toBe('B header row');
    expect(painted.slice(1)).toEqual(Array.from({ length: 60 }, (_, i) => `B row 2 (exact, 70 lines), line ${i + 1} of 70`));
  });
});

describe('a nested exact row the band does not hold', () => {
  it.each(MODES)('is a unit of the row that holds it (%s)', (_name, mode) => {
    // A nested exact 120pt row, then a nested row and an outer row.
    const pages = layout(`${table(nestedRow(row(lines('N', 12), exact(120)) + row(para('N2'))) + row(para('R2')))}${para('AFTER')}`, { mode });
    expect(textsOf(pages)).toEqual([range('N', 1, 12), 'N2,R2,AFTER']);
    // Mode 15 paints it unclipped; an omitted mode clips it at the band end.
    expect(clipsOf(pages[0]!, 120)).toEqual(mode ? [] : [[0, BAND_PT]]);
  });

  it('below an outer repeated header row', () => {
    // A 20pt outer header row and an outer row of eight lines fill page 1;
    // the next outer row holds a nested exact 90pt row of nine lines and a
    // nested row, which the 80pt below the header row does not hold.
    const body = `${table(row(para('OH'), HEADER + exact(20)) + row(lines('A', 8))
      + nestedRow(row(lines('N', 9), exact(90)) + row(para('N2'))) + row(para('R3')))}${para('AFTER')}`;
    // Mode 15: page 2 without the header row, the nested row whole with the
    // nested row after it; the header row returns on page 3.
    const mode15 = layout(body, { mode: 15 });
    expect(textsOf(mode15)).toEqual([`OH,${range('A', 1, 8)}`, `${range('N', 1, 9)},N2`, 'OH,R3,AFTER']);
    expect(clipsOf(mode15[1]!, 90, 20)).toEqual([]);
    // An omitted mode: the header row kept, the nested row clipped at the
    // band end (80pt in its cell), the nested row after it on page 3.
    const before = layout(body);
    expect(textsOf(before)).toEqual([`OH,${range('A', 1, 8)}`, `OH,${range('N', 1, 9)}`, 'OH,N2,R3,AFTER']);
    expect(clipsOf(before[1]!, 90, 20)).toEqual([[0, 80]]);
  });
});

describe('rows kept on the earlier path', () => {
  it.each(MODES)('a row that opens a vertical merge continues in the merge (%s)', (_name, mode) => {
    // An exact 120pt row whose left cell opens a merge of thirteen lines,
    // the right cell RA; the next row continues the merge beside RB.
    const merged = (content: string, value: string) => cell(content, `<w:vMerge w:val="${value}"/>`, 1600);
    const rows = `<w:tr><w:trPr>${exact(120)}</w:trPr>${merged(lines('L', 13), 'restart')}${cell(para('RA'), '', 1600)}</w:tr>`
      + `<w:tr>${merged('<w:p/>', 'continue')}${cell(para('RB'), '', 1600)}</w:tr>`
      + `<w:tr>${cell(para('R3L'), '', 1600)}${cell(para('R3R'), '', 1600)}</w:tr>`;
    const pages = layout(`${table(rows, [1600, 1600])}${para('AFTER')}`, { mode });
    expect(textsOf(pages)).toEqual([`${range('L', 1, 10)},RA`, `${range('L', 11, 13)},RB,R3L,R3R,AFTER`]);
  });

  it('the producer setting that states no Word rules continues the row as before', () => {
    const body = `${table(row(lines('L', 12), exact(120)) + row(para('R2')))}${para('AFTER')}`;
    const pages = layout(body, { mode: 15, plain: true });
    expect(textsOf(pages)).toEqual([range('L', 1, 10), `${range('L', 11, 12)},R2,AFTER`]);
  });
});

// A row of exact height that refers to a footnote, at any depth, keeps the
// earlier path in every mode: each layout below is the one the paginator
// gave before WORD_OVER_BAND_EXACT_ROW (pages and notes, the row cut between
// its lines where the band ends). Word's note placement beside such a row
// (in mode 15 on the next page; before it at the foot of the band, painted
// over a row clipped at the band end) is left to a follow-up.
describe('a row of exact height that refers to a footnote', () => {
  const referencedAt = (count: number, at: number) =>
    Array.from({ length: count }, (_, i) => para(`L${String(i + 1).padStart(2, '0')}`, i === at - 1)).join('');
  const notesOf = (pages: Pages) => pages.map((page) => page.layers.notes.map((note) => [note.flowBounds.yPt, note.flowBounds.heightPt]));

  it.each(MODES)('nested, with the reference on its first line (%s)', (_name, mode) => {
    const pages = layout(`${table(nestedRow(row(lines('N', 12, true), exact(120)) + row(para('N2'))) + row(para('R2')))}${para('AFTER')}`, { footnote: true, mode });
    expect(textsOf(pages)).toEqual([range('N', 1, 8).replace('N01', 'N01,1'), `${range('N', 9, 12)},N2,R2,AFTER`]);
    expect(notesOf(pages)).toEqual([[[100, 20]], []]);
  });

  it.each(MODES)('with the reference on its first line (%s)', (_name, mode) => {
    const pages = layout(`${table(row(lines('L', 12, true), exact(120)) + row(para('R2')))}${para('AFTER')}`, { footnote: true, mode });
    expect(textsOf(pages)).toEqual([range('L', 1, 8).replace('L01', 'L01,1'), `${range('L', 9, 12)},R2,AFTER`]);
    expect(notesOf(pages)).toEqual([[[100, 20]], []]);
  });

  it.each([[2800, 100], [2820, 101]] as const)('with the reference on line 11, a %i-twip page', (pageHeight, noteTopPt) => {
    const pages = layout(`${table(row(referencedAt(12, 11), exact(120)) + row(para('R2')))}${para('AFTER')}`, { footnote: true, pageHeight });
    expect(textsOf(pages)).toEqual([range('L', 1, 10), 'L11,1,L12,R2,AFTER']);
    expect(notesOf(pages)).toEqual([[], [[noteTopPt, 20]]]);
  });

  it.each(MODES)('below a repeated header row (%s)', (_name, mode) => {
    // A 160pt page with a 100pt band, a 20pt header row and an exact 140pt
    // row with the reference on line 11.
    const body = `${table(row(para('H'), HEADER + exact(20)) + row(lines('A', 2)) + row(referencedAt(14, 11), exact(140)) + row(para('R3')))}${para('AFTER')}`;
    const pages = layout(body, { footnote: true, mode, pageHeight: 3200, bottomMargin: 800 });
    expect(textsOf(pages)).toEqual([
      `H,${range('A', 1, 2)},${range('L', 1, 6)}`, `H,${range('L', 7, 10)},L11,1,L12`, `H,${range('L', 13, 14)},R3,AFTER`,
    ]);
    expect(notesOf(pages)).toEqual([[], [[100, 20]], []]);
  });

  it.each(MODES)('holding a nested exact row, with the reference after the nested table (%s)', (_name, mode) => {
    // An exact 290pt row holds a nested exact 250pt row of 25 lines; the
    // reference follows the nested table in the same cell. The rule is off
    // for everything the outer row holds: the nested row is cut between its
    // lines on three pages, as before, with the note on page 3.
    const body = `${table(row(`${table(row(lines('N', 25), exact(250)))}${para('X', true)}`, exact(290)) + row(para('R2')))}${para('AFTER')}`;
    const pages = layout(body, { footnote: true, mode });
    expect(textsOf(pages)).toEqual([range('N', 1, 10), range('N', 11, 20), `${range('N', 21, 25)},X,1,R2,AFTER`]);
    expect(notesOf(pages)).toEqual([[], [], [[100, 20]]]);
    // Each page's tables, outer then nested: [top, height] of the flow box.
    const tables = pages.map((page) => {
      const boxes: [number, number, ...number[]][] = [];
      JSON.stringify(page.layers.body, (_key, value) => {
        if (value && typeof value === 'object' && value.kind === 'table') {
          const clip = value.clipBounds ? [value.clipBounds.yPt, value.clipBounds.heightPt] : [];
          boxes.push([value.flowBounds.yPt, value.flowBounds.heightPt, ...clip]);
        }
        return value;
      });
      return boxes;
    });
    expect(tables).toEqual([[[20, 100], [0, 100]], [[20, 100], [0, 100]], [[20, 70], [0, 50]]]);
  });

  it.each([
    [9, undefined], [9, 15], [11, undefined], [11, 15],
  ] as const)('beside an exact row nested in a sibling cell, the reference on line %i (mode %s)', (at, mode) => {
    // A 40pt repeated header row and a 60pt row, then an automatic row whose
    // left cell holds a nested exact 250pt row of 25 lines and whose right
    // cell a nested exact 120pt row of 12 lines with the reference. The
    // automatic row refers to a footnote, so the rule is off for both nested
    // rows: both are cut between their lines, below the header row on every
    // page, as before.
    const side = (prefix: string, count: number, heightPt: number, referenceAt = 0) => `${table(
      `<w:tr><w:trPr>${exact(heightPt)}</w:trPr>${cell(Array.from({ length: count }, (_, i) => (
        para(`${prefix}${String(i + 1).padStart(2, '0')}`, i === referenceAt - 1))).join(''), '', 1600)}</w:tr>`,
      [1600],
    )}<w:p/>`;
    const rows = `<w:tr><w:trPr>${HEADER}${exact(40)}</w:trPr>${cell(para('H'), '', 1600)}${cell(para('H2'), '', 1600)}</w:tr>`
      + `<w:tr><w:trPr>${exact(60)}</w:trPr>${cell(para('F'), '', 1600)}${cell(para('F2'), '', 1600)}</w:tr>`
      + `<w:tr>${cell(side('N', 25, 250), '', 1600)}${cell(side('M', 12, 120, at), '', 1600)}</w:tr>`
      + `<w:tr>${cell(para('R3'), '', 1600)}${cell(para('R3b'), '', 1600)}</w:tr>`;
    const pages = layout(`${table(rows, [1600, 1600])}${para('AFTER')}`, { footnote: true, mode });
    expect(textsOf(pages)).toEqual(at === 9 ? [
      'H,H2,F,F2', `H,H2,${range('N', 1, 6)},${range('M', 1, 6)}`, `H,H2,${range('N', 7, 10)},M07,M08,M09,1,M10`,
      `H,H2,${range('N', 11, 16)},M11,M12`, `H,H2,${range('N', 17, 22)}`, `H,H2,${range('N', 23, 25)},R3,R3b,AFTER`,
    ] : [
      'H,H2,F,F2', `H,H2,${range('N', 1, 6)},${range('M', 1, 6)}`, `H,H2,${range('N', 7, 10)},${range('M', 7, 10)}`,
      `H,H2,${range('N', 11, 14)},M11,1,M12`, `H,H2,${range('N', 15, 20)}`, `H,H2,${range('N', 21, 25)},R3,R3b`, 'AFTER',
    ]);
    expect(notesOf(pages).findIndex((notes) => notes.length > 0)).toBe(at === 9 ? 2 : 3);
    expect(notesOf(pages).flat()).toEqual([[100, 20]]);
  });

  it.each(MODES)('beside a positioned table in a sibling cell that holds the reference (%s)', (_name, mode) => {
    // The 40pt header row and the 60pt row again; the left cell holds a
    // nested exact 250pt row of 25 lines, the right cell seven lines, a
    // text-anchored positioned table (§17.4.57, kept apart from the cell's
    // blocks) whose only paragraph refers to the footnote, and six more
    // lines. The row refers to a footnote, so the nested row is cut between
    // its lines as before, and the positioned table is on page 3.
    const nested = `${table(`<w:tr><w:trPr>${exact(250)}</w:trPr>${cell(lines('N', 25), '', 1600)}</w:tr>`, [1600])}<w:p/>`;
    const positioned = `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:horzAnchor="text" w:tblpX="0" w:tblpY="0"/>
      <w:tblW w:w="1200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
      <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
      </w:tblPr><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid><w:tr>${cell(para('P', true), '', 1200)}</w:tr></w:tbl>`;
    const right = `${lines('M', 7)}${positioned}${Array.from({ length: 6 }, (_, i) => para(`M${String(i + 8).padStart(2, '0')}`)).join('')}`;
    const rows = `<w:tr><w:trPr>${HEADER}${exact(40)}</w:trPr>${cell(para('H'), '', 1600)}${cell(para('H2'), '', 1600)}</w:tr>`
      + `<w:tr><w:trPr>${exact(60)}</w:trPr>${cell(para('F'), '', 1600)}${cell(para('F2'), '', 1600)}</w:tr>`
      + `<w:tr>${cell(nested, '', 1600)}${cell(right, '', 1600)}</w:tr>`
      + `<w:tr>${cell(para('R3'), '', 1600)}${cell(para('R3b'), '', 1600)}</w:tr>`;
    const pages = layout(`${table(rows, [1600, 1600])}${para('AFTER')}`, { footnote: true, mode });
    expect(textsOf(pages)).toEqual([
      'H,H2,F,F2', `H,H2,${range('N', 1, 6)},${range('M', 1, 6)}`,
      `H,H2,${range('N', 7, 12)},${range('M', 7, 12)},P,1,P,1`, `H,H2,${range('N', 13, 18)},M13`,
      `H,H2,${range('N', 19, 24)}`, 'H,H2,N25,R3,R3b,AFTER',
    ]);
  });

  it.each(MODES)('in the second of two adjacent tables (%s)', (_name, mode) => {
    // A 130pt page with a 100pt band.
    const body = `${table(row(para('T1')))}${table(row(lines('L', 12, true), exact(120)) + row(para('R2')))}${para('AFTER')}`;
    const pages = layout(body, { footnote: true, mode, pageHeight: 2600, bottomMargin: 200 });
    expect(textsOf(pages)).toEqual([`T1,${range('L', 1, 7).replace('L01', 'L01,1')}`, `${range('L', 8, 12)},R2,AFTER`]);
    expect(notesOf(pages)).toEqual([[[100, 20]], []]);
  });
});
