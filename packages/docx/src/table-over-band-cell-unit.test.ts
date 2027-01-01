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
const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const dml = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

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
  mode?: 11 | 12 | 14 | 15; narrow?: boolean; plain?: boolean; footnote?: true | readonly string[]; columns?: number;
  /** Top and bottom page margins in twips, in place of the 100pt or 4pt band. */
  margins?: readonly [number, number];
  /** Add the 1x1 PNG `word/media/a.png` as relationship `img`. */
  image?: boolean;
  /** First-page (w:titlePg) and default header bodies. */
  headers?: Readonly<{ first: string; default: string }>;
}>;
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC'), (c) => c.charCodeAt(0));
function layout(body: string, { mode, narrow = false, plain = false, footnote, columns = 1, margins, image = false, headers }: Options = {}) {
  const [top, bottom] = margins ?? (narrow ? [1520, 1200] : [400, 400]);
  // The two-column page is twice as wide, so each column is as wide as the
  // one-column page's.
  const separator = (role: string, id: number) =>
    `<w:footnote w:type="${role}" w:id="${id}"><w:p><w:r><w:${role}/></w:r></w:p></w:footnote>`;
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${mode || footnote ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
      ${footnote ? `<Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/>` : ''}
      ${image ? `<Relationship Id="img" Type="${rel}/image" Target="media/a.png"/>` : ''}
      ${headers ? `<Relationship Id="hFirst" Type="${rel}/header" Target="header1.xml"/><Relationship Id="hDefault" Type="${rel}/header" Target="header2.xml"/>` : ''}
    </Relationships>`],
    ...(headers ? [
      ['word/header1.xml', `<w:hdr xmlns:w="${w}">${headers.first}</w:hdr>`],
      ['word/header2.xml', `<w:hdr xmlns:w="${w}">${headers.default}</w:hdr>`],
    ] as [string, string][] : []),
    ...(image ? [['word/media/a.png', PNG] as [string, Uint8Array]] : []),
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}" xmlns:wp="${wp}" xmlns:a="${dml}" xmlns:pic="${pic}"><w:body>${body}<w:sectPr>
      ${headers ? '<w:headerReference w:type="first" r:id="hFirst"/><w:headerReference w:type="default" r:id="hDefault"/>' : ''}
      <w:pgSz w:w="${columns > 1 ? 7200 : 4000}" w:h="2800"/>
      <w:pgMar w:top="${top}" w:right="400" w:bottom="${bottom}" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>
      ${columns > 1 ? `<w:cols w:num="${columns}" w:space="0"/>` : ''}
      ${headers ? '<w:titlePg/>' : ''}
    </w:sectPr></w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="16"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`],
    ...(footnote ? [['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">${separator('separator', -1)}${separator('continuationSeparator', 0)}${(footnote === true ? [para('NOTE')] : footnote)
      .map((body, index) => `<w:footnote w:id="${index + 1}">${body}</w:footnote>`).join('')}</w:footnotes>`] as [string, string]] : []),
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
const textsOf = (pages: Pages, layer: 'body' | 'notes' = 'body') => pages.map((page) => {
  const texts: string[] = [];
  JSON.stringify(page.layers[layer], (_key, value) => {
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

  it('keeps the band-end clip where the recovery leaves a layoutInCell drawing out', () => {
    // A 150pt exact line and a 110pt square-wrapped layoutInCell picture:
    // both flows measure 150pt, but the picture's interval is left out, so
    // the row is clipped at the band end as before (y120, not over y130).
    const emu = 110 * 12700;
    const picture = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
      + '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
      + `<wp:extent cx="254000" cy="${emu}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="p"/>`
      + `<a:graphic><a:graphicData uri="${pic}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="a.png"/><pic:cNvPicPr/></pic:nvPicPr>`
      + '<pic:blipFill><a:blip r:embed="img"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
      + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="${emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    const tall = `<w:p><w:pPr><w:spacing w:line="3000" w:lineRule="exact"/></w:pPr>${picture}<w:r><w:t>T</w:t></w:r></w:p>`;
    const pages = layout(`${table(row(tall) + row(para('R2')))}${para('AFTER')}`, { mode: 15, image: true });
    const first = tablesOf(pages)[0]!;
    expect(first.clipBounds).toBeDefined();
    expect(first.clipBounds!.yPt + first.clipBounds!.heightPt).toBeCloseTo(120, 3);
  });

  it('keeps the band-end clip on a page that holds a footnote reserve', () => {
    // A paragraph with a footnote above a shaded row of one 110pt exact
    // line: the row stays on page 1 and is clipped where the note band
    // begins, not painted over it.
    const shade = '<w:shd w:val="clear" w:color="auto" w:fill="CCCCCC"/>';
    const tall = '<w:p><w:pPr><w:spacing w:line="2200" w:lineRule="exact"/></w:pPr><w:r><w:t>T</w:t></w:r></w:p>';
    // A tall default header leaves later pages a 60pt band, so the row stays
    // in the 70pt page 1 leaves below the paragraph and the note band.
    const headers = { first: para('H'), default: lines('D', 6) };
    const pages = layout(`${para('P', true)}${table(row(tall, '', shade))}${para('AFTER')}`, { mode: 15, footnote: true, headers });
    expect(textsOf(pages)[0]).toMatch(/T/);
    const first = tablesOf(pages)[0]!;
    expect(first.clipBounds).toBeDefined();
    const noteTop = Math.min(...pages[0]!.layers.notes.map((node) => node.flowBounds.yPt));
    expect(first.clipBounds!.yPt + first.clipBounds!.heightPt).toBeLessThanOrEqual(noteTop + 1e-6);
  });

  it('paints a line taller than a 100pt band to its end, the next row on page 2', () => {
    const tall = '<w:p><w:pPr><w:spacing w:line="3000" w:lineRule="exact"/></w:pPr><w:r><w:t>T</w:t></w:r></w:p>';
    const pages = layout(`${table(row(tall) + row(para('R2')))}${para('AFTER')}`, { mode: 15 });
    expect(textsOf(pages)).toEqual(['T', 'R2,AFTER']);
    expect(extentsOf(pages)[0]).toEqual([100, 150, false]);
  });
});

// Without compatibilityMode the placement of such rows is left to a
// follow-up (the Windows Word controls place them whole, by a rule not yet
// modelled): every case here keeps the earlier pagination, each unit
// clipped at the band end and its hidden part counting a page. These guard
// that output until that rule replaces it.
describe('before mode 15: ordinary and band-filling headers', () => {
  it('a one-line row in a 4pt band', () => {
    const pages = layout(`${table(row(para('L01')) + row(para('R2')))}${para('AFTER')}`, { narrow: true });
    expect(textsOf(pages)).toEqual(['L01', '', 'R2', '', 'AFTER']);
  });
  it('a row of three lines in a 4pt band', () => {
    const pages = layout(`${table(row(lines('L', 3)) + row(para('R2')))}${para('AFTER')}`, { narrow: true });
    expect(textsOf(pages)).toEqual(['L01', '', 'L02', '', 'L03', '', 'R2', '', 'AFTER']);
  });
  it('a row of two 110pt lines on a 100pt band', () => {
    const line110 = (text: string) => para(text).replace('<w:p>', '<w:p><w:pPr><w:spacing w:line="2200" w:lineRule="exact"/></w:pPr>');
    const pages = layout(`${table(row(line110('A') + line110('B')))}${para('AFTER')}`);
    expect(textsOf(pages)[0]).toBe('A');
    expect(textsOf(pages)[1]).toMatch(/^B/);
  });
  it('a row of a 150pt and a 10pt line below a 101pt exact header row', () => {
    const tallLine = '<w:p><w:pPr><w:spacing w:line="3000" w:lineRule="exact"/></w:pPr><w:r><w:t>T</w:t></w:r></w:p>';
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="2020" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(tallLine + para('S')))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H', 'T', 'S,AFTER']);
  });
  // A 95pt exact header row on a band of y39..139 (page 140pt), above a
  // one-line row whose cell has an 8pt top border; and a 100pt exact header
  // row filling a band that ends at the page edge (y40..140): the header row
  // is left out and the line painted.
  it('a row below a header row whose content would start past the page edge', () => {
    const border = '<w:tcBorders><w:top w:val="single" w:sz="64" w:space="0" w:color="000000"/></w:tcBorders>';
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="1900" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(para('R1'), '', border))}${para('AFTER')}`, { margins: [780, 20] });
    expect(textsOf(pages)).toEqual(['H', 'R1,AFTER']);
  });
  it('a row below a header row that fills a band ending at the page edge', () => {
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="2000" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(para('R1')))}${para('AFTER')}`, { margins: [800, 0] });
    expect(textsOf(pages)).toEqual(['H', 'R1,AFTER']);
  });
  // A 60pt repeated header row above one-line rows whose cells have a 91pt
  // top margin (9pt of content band on a fresh page).
  it('rows below a header row in cells with a 91pt top margin', () => {
    const mar = '<w:tcMar><w:top w:w="1820" w:type="dxa"/></w:tcMar>';
    const header = row(para('H'), '<w:tblHeader/><w:trHeight w:val="1200" w:hRule="exact"/>');
    const pages = layout(`${table(header + row(para('R1'), '', mar) + row(para('R2'), '', mar))}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(['H', 'R1', 'R2', 'AFTER']);
    expect(extentsOf(pages)).toEqual([[60, 60, false], [100, 100, true], [100, 100, true]]);
  });
  // A 100pt auto header row above rows of 2, 4 and 1 lines (r3 control 006,
  // where Word repeats the header row with one row whole below it a page):
  // also exercised by docx-117.
  it('rows below a header row as tall as the band', () => {
    const body = `${table(row(lines('H', 10), HEADER) + row(lines('A', 2)) + row(lines('B', 4)) + row(para('C')))}${para('AFTER')}`;
    const pages = layout(body);
    const header = lines('H', 10).replace(/<[^>]+>/g, ' ').trim().split(/\s+/).join(',');
    expect(textsOf(pages)).toEqual([header, `${header},A01,A02`, `${header},B01,B02,B03,B04`, `${header},C`, 'AFTER']);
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
  // Without compatibilityMode (controls 018, 022 and 024: Word places what
  // is left of the row whole below the repeated header row) the earlier
  // pagination is kept except for the band-filling header (#2505).
  it.each([
    [95, ['H', 'H,A', 'H,B', '', 'H,C', 'H,R2', 'AFTER']],
    [100, ['H', 'H,A,B,C', 'H,R2', 'AFTER']],
    [60, ['H,A', 'H,B', '', 'H,C,R2,AFTER']],
  ] as const)('a %ipt header row, no compatibilityMode: only a band-filling header takes the row whole', (heightPt, expected) => {
    const pages = layout(`${table(header(heightPt) + mixed)}${para('AFTER')}`);
    expect(textsOf(pages)).toEqual(expected);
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
  // an empty paragraph ending a nextPage section, then TEXT. In mode 15 the
  // page TEXT starts after the last page of the row: w:br +2,
  // pageBreakBefore +1, nextPage section +2. Without compatibilityMode
  // (Word: +2, +1, +1 after a row placed whole) the earlier pagination is
  // kept until the follow-up.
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
    ['br', undefined, 4], ['pbb', undefined, 3], ['sect', undefined, 4],
  ] as const)('a one-line row in a 4pt band, then %s (mode %s): TEXT on page %i', (kind, mode, page) => {
    const pages = layout(`${table(row(para('R1')))}${text(kind)}`, { mode, narrow: true });
    expect(pageOfText(pages)).toBe(page);
  });
  it.each([
    ['br', 15, 5], ['pbb', 15, 4], ['sect', 15, 5],
  ] as const)('a three-line row in a 4pt band, then %s (mode %s): TEXT on page %i', (kind, mode, page) => {
    const pages = layout(`${table(row(lines('U', 3)))}${text(kind)}`, { mode, narrow: true });
    expect(pageOfText(pages)).toBe(page);
  });
});

const overPageLineThen = (rest = '') => table(
  row(para('H'), HEADER + '<w:trHeight w:val="1680" w:hRule="exact"/>')
  + row(para('T', true).replace('<w:p>', '<w:p><w:pPr><w:spacing w:line="2200" w:lineRule="exact"/></w:pPr>'))
  + rest,
);
const overPageLineTable = overPageLineThen();

describe.each([15 as const, undefined])('two-column footnotes in mode %s', mode => {
  it('keeps both notes with their references when keepLines exceeds a fresh column', () => {
    const body = `<w:p><w:pPr><w:keepLines/><w:spacing w:line="1200" w:lineRule="exact"/></w:pPr>
      ${NOTE_REF}<w:r><w:br/></w:r>${NOTE_REF.replace('"1"', '"2"')}</w:p>`;
    const pages = layout(body, { mode, columns: 2, footnote: [para('A'), para('B')] });
    expect(textsOf(pages)).toEqual(mode ? ['1', '2'] : ['1,2']);
    expect(textsOf(pages, 'notes')).toEqual(mode ? ['A', 'B'] : ['A,B']);
  });
});

describe('Windows Word round 3 (#2505)', () => {
  it.each([15 as const, undefined])('places a footnoted over-page line in mode %s', mode => {
    const pages = layout(overPageLineTable, { mode, footnote: true });
    expect(textsOf(pages)).toEqual(['H', mode ? 'T,1' : 'H,T,1', '']);
    // Without a mode as docx-145 (Word for Windows) places it.
    expect(pages.map(page => page.layers.notes.length)).toEqual([0, 0, 1]);
    expect(extentsOf(pages)[1]).toEqual([100, mode ? 110 : 194, false]);
  });

  // The Word control (mode 15 and none) has a row and a paragraph after the
  // line. Mode 15 gives the note a page of its own; without a mode the body
  // goes on above the note, and the header row is not repeated there.
  it.each([
    [15 as const, ['H', 'T,1', '', 'H,R3', 'AFTER'], ['', '', 'NOTE', '', '']],
    [undefined, ['H', 'H,T,1', 'R3,AFTER'], ['', '', 'NOTE']],
  ] as const)('goes on after a footnoted over-page line in mode %s', (mode, body, notes) => {
    const pages = layout(overPageLineThen(row(para('R3'))) + para('AFTER'), { mode, footnote: true });
    expect(textsOf(pages)).toEqual(body);
    expect(textsOf(pages, 'notes').map((text) => text.replace(/^1,/, ''))).toEqual(notes);
  });

  // The note that waits keeps the ordinary footnote queue: a note of two
  // pages prints once and in order, and the next row follows it.
  it('continues a long note of a footnoted over-page line before the next row', () => {
    const pages = layout(overPageLineThen(row(para('R3'))) + para('AFTER'), { footnote: [lines('N', 15)] });
    expect(textsOf(pages, 'notes').join(',').match(/N\d\d/g)).toEqual(Array.from({ length: 15 }, (_, i) => `N${String(i + 1).padStart(2, '0')}`));
    expect(textsOf(pages).filter((text) => text.includes('R3'))).toEqual(['R3,AFTER']);
  });

  describe.each([11, 12, 13, 14, 15])('a %i-line default header', height => {
    const cantSplit = '<w:cantSplit/>';
    const first = row(lines('L', 15), cantSplit);
    const reference = para('N', true);
    it.each([
      ['same row', table(row(lines('L', 14) + reference, cantSplit))],
      ['following row', table(first + row(reference))],
      ['nested following row', table(first + nestedRow(row(reference)))],
      ['adjacent table', table(first) + table(row(reference))],
      ['following paragraph', table(first) + reference],
    ])('keeps the footnote exactly once in the %s', (where, body) => {
      const pages = layout(body + para('AFTER'), {
        mode: 15, headers: { first: para('First'), default: lines('H', height) }, footnote: true,
      });
      const notes = textsOf(pages, 'notes');
      const texts = textsOf(pages);
      expect(notes.filter(Boolean)).toEqual(['NOTE']);
      const labels = Array.from({ length: where === 'same row' ? 14 : 15 }, (_, i) => `L${String(i + 1).padStart(2, '0')}`);
      expect(texts.flatMap(text => text.split(',')).filter(Boolean)).toEqual([...labels, 'N', '1', 'AFTER']);
      // Eleven lines leave a positive band. From twelve on, a table
      // reaching a covered page defers the note to its own next page.
      if (height === 11) return;
      if (where === 'same row') {
        expect(textsOf(pages)).toEqual(['L01,L02,L03,L04,L05,L06,L07,L08,L09,L10,L11,L12,L13,L14,N,1', 'AFTER']);
        expect(pages.map(page => page.layers.notes.length)).toEqual([1, 0]);
      } else if (where !== 'following paragraph') {
        expect(notes.indexOf('NOTE')).toBe(texts.findIndex(text => text.includes('N')) + 1);
      }
    });
  });

  it('omits a band-filling header in the second column without compatibilityMode', () => {
    const header = row(para('H'), HEADER + '<w:trHeight w:val="2000" w:hRule="exact"/>');
    const pages = layout(table(header + row(lines('L', 4)) + row(para('R'))) + para('AFTER'), { columns: 2 });
    expect(textsOf(pages)).toEqual(['H,L01,L02,L03,L04,R,AFTER']);
    expect(extentsOf(pages)).toEqual([[100, 100, false], [50, 50, false]]);
  });

  it('continues cantSplit one line per covered page below the header story', () => {
    const pages = layout(table(row(lines('L', 15), '<w:cantSplit/>')), {
      mode: 15, headers: { first: para('First'), default: lines('H', 12) },
    });
    expect(tablesOf(pages).slice(1).map(t => [t.flowBounds.yPt, t.inkBounds.heightPt, t.clipBounds]))
      .toEqual(Array(5).fill([120, 10, undefined]));
    expect(textsOf(pages).slice(1)).toEqual(['L11', 'L12', 'L13', 'L14', 'L15']);
  });
});

describe('ordinary paragraph continuation beside a split footnote (#2505)', () => {
  it.each(['<w:keepLines/>', '<w:keepNext/>'])('does not reapply %s after the first split', property => {
    const rest = Array.from({ length: 9 }, (_, i) => `<w:br/><w:t>R${i + 1}</w:t>`).join('');
    const body = `<w:p><w:pPr>${property}</w:pPr><w:r><w:t>N</w:t></w:r>${NOTE_REF}<w:r>${rest}</w:r></w:p>`;
    const pages = layout(body + lines('Z', 5), { mode: 15, footnote: [lines('A', 10)] });
    expect(textsOf(pages)).toEqual(['N,1,R1', 'R2,R3,R4,R5,R6,R7', 'R8,R9,Z01,Z02,Z03,Z04,Z05']);
    expect(textsOf(pages, 'notes')[1]).toBe('A08,A09,A10');
  });
});

describe('paragraph continuation after a covered first page (#2505)', () => {
  const resume = (rest: readonly string[], property: string, noteLines: number) => {
    const continuation = rest.map(text => `<w:br/><w:t>${text}</w:t>`).join('');
    const body = `<w:p><w:pPr>${property}</w:pPr><w:r><w:t>N</w:t></w:r>${NOTE_REF}<w:r>${continuation}</w:r></w:p>${para('AFTER')}`;
    return layout(body, {
      mode: 15, headers: { first: lines('H', 12), default: para('D') }, footnote: [lines('A', noteLines)],
    });
  };

  // The remaining lines and AFTER fit together on a fresh page. The note
  // leaves just enough room for the keepNext paragraph alone.
  it.each([
    ['<w:keepNext/>', 8, ['MORE']],
    ['<w:keepLines/>', 1, ['MORE', 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']],
    ['<w:widowControl/>', 8, ['MORE', 'A', 'B']],
  ] as const)('honours %s above a deferred %i-line note', (property, count, rest) => {
    const pages = resume(rest, property, count);
    expect(textsOf(pages)).toEqual(['N,1', '', [...rest, 'AFTER'].join(',')]);
    expect(textsOf(pages, 'notes')).toEqual(['', count === 1 ? 'A01' : 'A01,A02,A03,A04,A05,A06,A07,A08', '']);
  });

  // The default header restores a 100pt body band. The note and separator
  // leave room for eight 10pt lines of the same paragraph. Where all lines of
  // a keepNext paragraph fit there but AFTER does not, its last two lines go
  // to AFTER's page (`word-keep-next-split`, mode 15; a Windows Word
  // 16.0.20625 control of this shape with 1 to 10 remaining lines agrees).
  it.each([
    ['', ['MORE'], ['MORE,AFTER']],
    ['<w:keepNext/>', ['MORE'], ['MORE,AFTER']],
    ['<w:keepNext/>', ['MORE', 'A', 'B', 'C', 'D', 'E', 'F', 'G'], ['MORE,A,B,C,D,E', 'F,G,AFTER']],
    ['', ['MORE', 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'], ['MORE,A,B,C,D,E,F,G', 'H,I,AFTER']],
  ] as const)('uses the space above the deferred note with %s for %j', (property, rest, expected) => {
    const pages = resume(rest, property, 1);
    expect(textsOf(pages)).toEqual(['N,1', ...expected]);
    expect(textsOf(pages, 'notes')).toEqual(['', 'A01', ...expected.slice(1).map(() => '')]);
  });
});

describe('paragraph footnotes after a row under a default header (#2505)', () => {
  const headers = { first: para('First'), default: lines('H', 12) };
  const sect = `<w:p><w:pPr><w:sectPr>
    <w:headerReference w:type="first" r:id="hFirst"/><w:headerReference w:type="default" r:id="hDefault"/>
    <w:pgSz w:w="4000" w:h="2800"/>
    <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>
    <w:titlePg/></w:sectPr></w:pPr></w:p>`;
  const first = row(lines('L', 15), '<w:cantSplit/>');
  const lead = ['L01,L02,L03,L04,L05,L06,L07,L08,L09,L10', 'L11', 'L12', 'L13', 'L14', 'L15'];
  const ref = para('N', true);

  it.each([
    ['ordinary flow', '', ['N,1,AFTER'], []],
    ['page break', '<w:p><w:r><w:br w:type="page"/></w:r></w:p>', ['N,1', 'AFTER'], []],
    ['next section', sect, ['N,1', 'AFTER'], []],
    ['three lines before the next section', lines('Y', 3) + sect, ['N,1,Y01,Y02', 'Y03', 'AFTER'], ['Y01', 'Y02', 'Y03']],
  ] as const)('keeps the reference and drains the note before following text in %s', (_, between, legacy, intervening) => {
    const body = table(first) + ref + between + para('AFTER');
    // Without compatibilityMode the header leaves room for the note on the reference page.
    const ordinary = layout(body, { headers, footnote: true });
    expect(textsOf(ordinary)).toEqual([lead.join(','), ...legacy]);
    expect(textsOf(ordinary, 'notes')).toEqual(['', 'NOTE', ...legacy.slice(1).map(() => '')]);

    const pages = layout(body, { mode: 15, headers, footnote: true });
    expect(textsOf(pages)).toEqual([...lead, 'N,1', '', ...intervening, 'AFTER']);
    expect(textsOf(pages, 'notes')).toEqual([...lead.map(() => ''), '', 'NOTE', ...intervening.map(() => ''), '']);
  });

  it.each([
    ['following row', table(first + row(ref)), [...lead, 'N,1']],
    ['over-page line', overPageLineTable, ['H', 'T,1']],
  ] as const)('drains cell and paragraph notes in order before the section changes (%s)', (_, body, start) => {
    const second = ref.replace('w:id="1"', 'w:id="2"');
    const pages = layout(body + second + sect + para('AFTER'), {
      mode: 15, headers, footnote: [lines('A', 4), lines('B', 3)],
    });
    expect(textsOf(pages)).toEqual([...start, '', '', '', '', 'N,2', '', '', '', 'AFTER']);
    expect(textsOf(pages, 'notes')).toEqual([...start.map(() => ''), 'A01', 'A02', 'A03', 'A04', '', 'B01', 'B02', 'B03', '']);
  });
});
