/// <reference types="node" />

import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import type { DocxDocumentModel } from './types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import * as intrinsicWidths from './layout/intrinsic-width.js';
import { storeZip } from './conformance/generate.js';

// WORD_AUTOFIT_CONTENT_RESOLUTION. The controls are A4 pages with 465.3 pt
// of text width in compatibility mode 15 and one AutoFit table of 10.5 pt
// text, 5.25 pt per character, single 0.5 pt rules and omitted cell margins,
// which keep the text half a point from either side of its cell. The
// expected widths are the ones Word draws.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const encoder = new TextEncoder();
const xml = (body: string) => encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${body}`);
const paragraph = (text: string) => `<w:p><w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;

const BORDERS = '<w:tblBorders>'
  + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4"/>`).join('')
  + '</w:tblBorders>';
const AUTO = '<w:tblW w:w="0" w:type="auto"/>';
const dxa = (pt: number) => `<w:tblW w:w="${pt * 20}" w:type="dxa"/>`;
const pct = (percent: number) => `<w:tblW w:w="${percent * 50}" w:type="pct"/>`;

/** Unbreakable text `pt` wide in its cell (the half points beside it included). */
const word = (pt: number) => 'W'.repeat(Math.round((pt - 1) / 5.25));
const TWO = 'A1'; // 11.5 pt
const SHORT = 'aaa bbb ccc ddd'; // 79.75 pt on one line, 16.75 pt at its widest word
const LONG = Array.from({ length: 60 }, () => 'word').join(' '); // 1570.75 pt, 22 pt
const HALF = Array.from({ length: 30 }, () => 'word').join(' '); // 783.25 pt, 22 pt

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
/** A run with a DrawingML picture anchored `x` pt from its column. */
function anchored(width: number, wrap: string, { x = 0, inCell = 1, percentWidth = null as number | null } = {}): string {
  const DML = 'http://schemas.openxmlformats.org/drawingml/2006';
  const extent = `cx="${width * 12700}" cy="381000"`;
  return `<w:r><w:drawing><wp:anchor xmlns:wp="${DML}/wordprocessingDrawing" distT="0" distB="0" distL="114300" distR="114300" `
    + `simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="${inCell}" allowOverlap="1"><wp:simplePos x="0" y="0"/>`
    + `<wp:positionH relativeFrom="column"><wp:posOffset>${x * 12700}</wp:posOffset></wp:positionH>`
    + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    + `<wp:extent ${extent}/>${wrap}<wp:docPr id="1" name="Picture"/>`
    + `<a:graphic xmlns:a="${DML}/main"><a:graphicData uri="${DML}/picture"><pic:pic xmlns:pic="${DML}/picture">`
    + '<pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>'
    + `<pic:blipFill><a:blip xmlns:r="${REL}" r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
    + '</pic:pic></a:graphicData></a:graphic>'
    + (percentWidth === null ? '' : '<wp14:sizeRelH xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" relativeFrom="margin">'
      + `<wp14:pctWidth>${percentWidth * 1000}</wp14:pctWidth></wp14:sizeRelH>`)
    + '</wp:anchor></w:drawing></w:r>';
}

type Width = number | `${number}%` | null;
function cell(text: string, width: Width = null, properties = '', inner = ''): string {
  const tcW = width === null ? ''
    : typeof width === 'number' ? `<w:tcW w:w="${width * 20}" w:type="dxa"/>`
      : `<w:tcW w:w="${parseFloat(width) * 50}" w:type="pct"/>`;
  return `<w:tc><w:tcPr>${tcW}${properties}</w:tcPr>${inner}${paragraph(text)}</w:tc>`;
}
function table(tableWidth: string, grid: readonly number[], rows: readonly string[], layout = ''): string {
  return `<w:tbl><w:tblPr>${tableWidth}${layout}${BORDERS}</w:tblPr><w:tblGrid>`
    + grid.map((width) => `<w:gridCol w:w="${width * 20}"/>`).join('')
    + `</w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
}
/** One row of cells over a 72 + 108 pt grid (the grid takes no part). */
const row = (tableWidth: string, ...cells: readonly [string, Width?][]) =>
  table(tableWidth, cells.length === 3 ? [60, 72, 108] : [72, 108], [cells.map(([text, width]) => cell(text, width ?? null)).join('')]);

function docx(body: string, mode: number | null): Uint8Array {
  const document = `<w:document xmlns:w="${W}"><w:body>${paragraph('before')}${body}${paragraph('after')}`
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
    + '<w:pgMar w:top="1200" w:right="1800" w:bottom="1600" w:left="800" w:header="720" w:footer="720" w:gutter="0"/>'
    + '</w:sectPr></w:body></w:document>';
  const settings = `<w:settings xmlns:w="${W}"><w:compat>`
    + (mode === null ? '' : `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>`)
    + '</w:compat></w:settings>';
  return storeZip(new Map([
    ['[Content_Types].xml', xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
      + '</Types>')],
    ['_rels/.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${REL}/settings" Target="settings.xml"/>`
      + `<Relationship Id="rId2" Type="${REL}/image" Target="media/image1.png"/></Relationships>`)],
    ['word/media/image1.png', new Uint8Array(Buffer.from(PNG, 'base64'))],
    ['word/document.xml', xml(document)],
    ['word/settings.xml', xml(settings)],
  ]));
}

/** Half-width Latin characters, as in the monospaced face of the controls. */
function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'normal',
    measureText(text: string) {
      const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...text].length * px / 2,
        fontBoundingBoxAscent: px * 0.8,
        fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8,
        actualBoundingBoxDescent: px * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

/** The laid-out table. */
function tableNode(body: string, mode: number | null = 15) {
  const archive = new DocxArchive(docx(body, mode));
  let model: DocxDocumentModel;
  try {
    model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
  const layout = layoutDocument(
    model,
    createLayoutServices(model, { measureContext: measureContext() }),
    { currentDateMs: 0 },
  );
  const laidOut = layout.pages[0]!.layers.body.find((node) => node.kind === 'table');
  if (laidOut?.kind !== 'table') throw new Error('expected a table');
  return laidOut;
}

/** Column widths of the table and of the table nested in its first cell. */
function columns(body: string, mode: number | null = 15): { outer: number[]; nested: number[] } {
  const laidOut = tableNode(body, mode);
  const inner = laidOut.rows[0]!.cells[0]!.blocks.map((block) => block.layout).find((block) => block.kind === 'table');
  return {
    outer: [...laidOut.columnWidthsPt],
    nested: inner?.kind === 'table' ? [...inner.columnWidthsPt] : [],
  };
}

/** Word's rule positions are on a 0.12 pt raster. */
function expectWidths(actual: readonly number[], expected: readonly number[]): void {
  expect(actual.length).toBe(expected.length);
  actual.forEach((width, index) => {
    expect(Math.abs(width - expected[index]!), `${actual.join(' / ')} against ${expected.join(' / ')}`).toBeLessThan(0.2);
  });
}

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

describe('AutoFit column widths from content and preferred widths', () => {
  it.each<[string, string, number[]]>([
    ['the saved grid takes no part', table(AUTO, [72, 108], [cell(TWO, 100) + cell(TWO, 100)]), [100, 100]],
    ['a cell without a width holds its content', row(AUTO, [TWO, 72], [TWO]), [72, 11.5]],
    ['a cell without a width holds its content on one line', row(AUTO, [TWO, 72], [SHORT]), [72, 79.75]],
    ['a width of type auto is no width', table(AUTO, [72, 108], [cell(TWO, 72) + `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${paragraph(TWO)}</w:tc>`]), [72, 11.5]],
    ['three columns, the middle one without a width', row(AUTO, [TWO, 72], [TWO], [TWO, 108]), [72, 11.5, 108]],
    ['content wider than its preferred width widens the table', row(AUTO, [word(106), 72], [TWO, 108]), [106, 108]],
    ['breakable text keeps its preferred width', row(AUTO, [LONG, 72], [TWO, 108]), [72, 108]],
    ['no widths at all', row(AUTO, [SHORT], [TWO]), [79.75, 11.5]],
    ['the largest preferred width of a column counts',
      table(AUTO, [72, 108], [cell(TWO, 72) + cell(TWO, 108), cell(TWO, 108) + cell(TWO, 72)]), [108, 108]],
    ['a preferred width in one row only',
      table(AUTO, [72, 108], [cell(TWO, 72) + cell(TWO, 108), cell(TWO) + cell(TWO)]), [72, 108]],
  ])('sizes an automatic table: %s', (_name, body, expected) => {
    expectWidths(columns(body).outer, expected);
  });

  it.each<[string, string, number[]]>([
    ['150 pt', row(dxa(150), [TWO, 72], [TWO, 108]), [60.5, 89.5]],
    ['120 pt', row(dxa(120), [TWO, 72], [TWO, 108]), [49, 71]],
    ['90 pt', row(dxa(90), [TWO, 72], [TWO, 108]), [37.3, 52.7]],
    ['30 pt', row(dxa(30), [TWO, 72], [TWO, 108]), [14.2, 15.8]],
    ['150 pt, a 64 pt word in the second cell', row(dxa(150), [TWO, 72], [word(64), 108]), [54.7, 95.3]],
    ['120 pt, four short words in the first cell', row(dxa(120), [SHORT, 72], [TWO, 108]), [50.2, 69.8]],
    ['150 pt, three columns', row(dxa(150), [TWO, 60], [TWO, 72], [TWO, 108]), [38.8, 45.5, 65.7]],
    ['180 pt, a 106 pt word in a 72 pt cell', row(dxa(180), [word(106), 72], [TWO, 108]), [106, 74]],
    ['150 pt, a 64 pt word in a 72 pt cell', row(dxa(150), [word(64), 72], [TWO, 108]), [69.7, 80.3]],
    ['180 pt, no widths, long text', row(dxa(180), [LONG], [TWO]), [168.5, 11.5]],
    ['180 pt, no widths, long text twice', row(dxa(180), [LONG], [LONG]), [90, 90]],
  ])('shares a table below its maxima between minimum and maximum: %s', (_name, body, expected) => {
    expectWidths(columns(body).outer, expected);
  });

  it('sizes the column of a rotated cell by the lines across it (WORD_ROTATED_CELL_AUTO_FIT_WIDTH)', () => {
    // Windows Word controls: text length, indents and noWrap take no part.
    const btLr = '<w:textDirection w:val="btLr"/>';
    const first = (rotated: string, mode = 15) => columns(table(AUTO, [25, 200], [rotated + cell('Body', 200)]), mode).outer[0]!;
    const one = first(cell(TWO, null, btLr));
    expect(one).toBeGreaterThan(11.4);
    expect(one).toBeLessThan(12.5);
    for (const text of [SHORT, LONG, 'W'.repeat(30)]) {
      expect(first(cell(text, null, btLr))).toBeCloseTo(one, 5);
      expect(first(cell(text, 5, btLr))).toBeCloseTo(one, 5);
      expect(first(cell(text, 25, btLr))).toBe(25);
      expect(first(cell(text, 25, btLr), 14)).toBe(25);
    }
    expect(first(cell(LONG, null, `<w:noWrap/>${btLr}`))).toBeCloseTo(one, 5);
    expect(first(cell('', null, btLr).replace(/<w:r>.*?<\/w:r>/, ''))).toBeLessThan(1.5);
    const line = first(cell(TWO, null, btLr, paragraph(TWO))) - one;
    expect(line).toBeCloseTo(one - 1, 5);
    const spaced = (properties: string) => cell(LONG, null, btLr).replace('<w:p>', `<w:p><w:pPr>${properties}</w:pPr>`);
    expect(first(spaced('<w:ind w:left="400"/>'))).toBeCloseTo(one, 5);
    expect(first(spaced('<w:spacing w:before="240" w:after="240"/>'))).toBeCloseTo(one + 24, 5);
    expect(first(cell(LONG, null, `<w:tcMar><w:left w:w="400" w:type="dxa"/><w:right w:w="400" w:type="dxa"/></w:tcMar>${btLr}`)))
      .toBeCloseTo(one - 1 + 40, 5);
  });

  it('holds a table to the text width the same way', () => {
    // The table's border box, half a 0.5 pt rule beyond the grid on either
    // side, is held to the 465.3 pt of text width.
    const band = 465.3 - 0.5;
    const interpolate = (minimums: number[], maximums: number[]) => {
      const fraction = (band - minimums.reduce((a, b) => a + b)) / maximums.reduce((sum, maximum, index) => sum + maximum - minimums[index]!, 0);
      return minimums.map((minimum, index) => minimum + fraction * (maximums[index]! - minimum));
    };
    expectWidths(columns(row(AUTO, [TWO, 300], [TWO, 300])).outer, [band / 2, band / 2]);
    expectWidths(columns(row(AUTO, [SHORT, 200], [TWO, 400])).outer, interpolate([16.75, 11.5], [200, 400]));
    expectWidths(columns(row(AUTO, [LONG], [SHORT])).outer, interpolate([22, 16.75], [1570.75, 79.75]));
    expectWidths(columns(row(AUTO, [LONG], [HALF])).outer, interpolate([22, 22], [1570.75, 783.25]));
    // A column without a width gives way before one with a width.
    expectWidths(columns(row(AUTO, [TWO, 72], [LONG])).outer, [72, band - 72]);
  });

  it.each<[string, string, number[]]>([
    ['every column has a width: all grow', row(dxa(240), [TWO, 72], [TWO, 108]), [96, 144]],
    ['every column has a width, one holds a wide word', row(dxa(300), [word(106), 72], [TWO, 108]), [148.6, 151.4]],
    ['a column without a width takes the room', row(dxa(180), [TWO, 72], [TWO]), [72, 108]],
    ['a column without a width takes the room, also with long text', row(dxa(300), [TWO, 72], [LONG]), [72, 228]],
    ['no widths: equal content', row(dxa(180), [TWO], [TWO]), [90, 90]],
    ['no widths: by one-line content', row(dxa(180), [SHORT], [TWO]), [157.3, 22.7]],
    ['no widths: a wide word', row(dxa(180), [word(106)], [TWO]), [162.4, 17.6]],
    ['no widths: three columns', row(dxa(300), [SHORT], [TWO], [TWO]), [232.9, 33.55, 33.55]],
  ])('shares the room of a table above its maxima: %s', (_name, body, expected) => {
    expectWidths(columns(body).outer, expected);
  });

  it('never goes below the content', () => {
    expectWidths(columns(row(dxa(60), [word(64)], [TWO])).outer, [64, 11.5]);
    expectWidths(columns(row(dxa(180), [word(106), 72], [word(158.5), 108])).outer, [106, 158.5]);
  });

  it.each<[string, string, number[]]>([
    ['two letters', row(AUTO, [TWO, '40%'], [TWO, '60%']), [11.5, 17.25]],
    ['four short words', row(AUTO, [SHORT, '40%'], [TWO, '60%']), [79.75, 119.6]],
    ['a 106 pt word', row(AUTO, [word(106), '40%'], [TWO, '60%']), [106, 159]],
    ['long text takes the text width', row(AUTO, [LONG, '40%'], [TWO, '60%']), [185.9, 278.9]],
    ['20% and 80%', row(AUTO, [TWO, '20%'], [TWO, '80%']), [11.5, 46]],
    ['30% and 30% share the table equally', row(AUTO, [TWO, '30%'], [TWO, '30%']), [19.2, 19.2]],
    ['30% and 30% under 180 pt', row(dxa(180), [TWO, '30%'], [TWO, '30%']), [90, 90]],
    ['40% beside a cell without a width', row(AUTO, [TWO, '40%'], [TWO]), [11.5, 17.25]],
    ['40% beside 108 pt', row(AUTO, [TWO, '40%'], [TWO, 108]), [72, 108]],
    ['under 180 pt', row(dxa(180), [TWO, '40%'], [TWO, '60%']), [72, 108]],
    ['under 50%', row(pct(50), [TWO, '40%'], [TWO, '60%']), [93.06, 139.59]],
  ])('sizes percentage cells as shares of the table: %s', (_name, body, expected) => {
    expectWidths(columns(body).outer, expected);
  });

  it.each<[string, string, number[]]>([
    ['a wide word over 72 + 108 pt',
      table(AUTO, [72, 108], [cell(word(237.25), 180, '<w:gridSpan w:val="2"/>'), cell(TWO, 72) + cell(TWO, 108)]), [97.6, 139.65]],
    ['the same under 180 pt, spanning row second',
      table(dxa(180), [72, 108], [cell(TWO, 72) + cell(TWO, 108), cell(word(237.25), 180, '<w:gridSpan w:val="2"/>')]), [97.6, 139.65]],
    ['a wide word over cells without widths',
      table(AUTO, [72, 108], [cell(word(237.25), null, '<w:gridSpan w:val="2"/>'), cell(TWO) + cell(TWO)]), [118.6, 118.6]],
    ['a wide word over unequal cells without widths',
      table(AUTO, [72, 108], [cell(word(237.25), null, '<w:gridSpan w:val="2"/>'), cell(SHORT) + cell(TWO)]), [191.6, 45.65]],
    ['a wide word over two of three columns',
      table(AUTO, [60, 72, 108], [cell(word(158.5), 132, '<w:gridSpan w:val="2"/>') + cell(TWO, 108), cell(TWO, 60) + cell(TWO, 72) + cell(TWO, 108)]),
      [73.1, 85.4, 108]],
    ['a preferred width beyond its columns goes to the last',
      table(AUTO, [72, 108], [cell(TWO, 240, '<w:gridSpan w:val="2"/>'), cell(TWO, 72) + cell(TWO, 108)]), [72, 168]],
    ['a preferred width within its columns changes nothing',
      table(AUTO, [72, 108], [cell(TWO, 120, '<w:gridSpan w:val="2"/>'), cell(TWO, 72) + cell(TWO, 108)]), [72, 108]],
    ['a vertically merged cell counts in its first row',
      table(AUTO, [72, 108], [cell(word(106), 72, '<w:vMerge w:val="restart"/>') + cell(TWO, 108), cell('', 72, '<w:vMerge/>') + cell(TWO, 108)]), [106, 108]],
  ])('resolves merged cells: %s', (_name, body, expected) => {
    expectWidths(columns(body).outer, expected);
  });

  // The shape of table B in the public specimen docx-021, whose Word PDFs
  // (Windows and Mac) give 39.7 / 40.6 / 89.1 pt for Noto Sans content of
  // maxima 24 / 24.5 / 53.8 pt under a 169.3 pt heading: the heading's one
  // line is shared by maximum, not by minimum plus maximum. Here the maxima
  // are 24 / 24 / 53.5 pt and the heading is 163.75 pt on one line.
  it('shares a spanning cell’s one-line content by the maxima of its columns', () => {
    const body = table(AUTO, [60, 72, 108], [
      cell('aaa bbb ccc ddd eee fff ggg hhh', null, '<w:gridSpan w:val="3"/>'),
      cell(TWO, 24) + cell(TWO, 24) + cell(word(53.5), 24),
    ]);
    expectWidths(columns(body).outer, [38.72, 38.72, 86.31]);
  });

  // Outside that measured shape a span keeps the minimum share alone: the
  // widths are those before the one-line share existed.
  const HEADING = 'aaa bbb ccc ddd eee fff ggg hhh';
  const spanThree = cell(HEADING, null, '<w:gridSpan w:val="3"/>');
  const dxaRow = cell(TWO, 24) + cell(TWO, 24) + cell(word(53.5), 24);
  it.each<[string, string, 'outer' | 'nested', number[]]>([
    ['over columns without widths', table(AUTO, [72, 108], [
      cell(HEADING, null, '<w:gridSpan w:val="2"/>'), cell('aaaa') + cell('aaaaaa')]), 'outer', [22, 32.5]],
    ['over a column with a width and one without', table(AUTO, [72, 108], [
      cell(HEADING, null, '<w:gridSpan w:val="2"/>'), cell(TWO, 24) + cell('aaaaaa')]), 'outer', [24, 32.5]],
    ['in a table with a preferred width', table(dxa(150), [60, 72, 108], [spanThree, dxaRow]), 'outer', [35.47, 35.47, 79.06]],
    ['in a nested table', table(AUTO, [300], [cell('', null, '', table(AUTO, [60, 72, 108], [spanThree, dxaRow]))]),
      'nested', [24, 24, 53.5]],
  ])('keeps a spanning cell’s one-line content out of the widths %s', (_name, body, which, expected) => {
    expectWidths(columns(body)[which], expected);
  });

  // The share was measured only where the table takes its maxima unbound.
  // Where the grown maxima would bind the ceiling (mode 14 here), the table
  // keeps the widths and row heights it has without the share.
  const headingOf = (pt: number) => Array.from({ length: Math.round((pt - 1) / 5.25 / 4) }, () => 'aaa').join(' ');
  const spanTwo = (text: string) => cell(text, null, '<w:gridSpan w:val="2"/>');
  it.each<[string, string, number[], number[]]>([
    ['overlapping headings that would bind the ceiling', table(AUTO, [150, 150, 150], [
      spanTwo(headingOf(400)) + cell(TWO, 150),
      cell(TWO, 150) + spanTwo(headingOf(290)),
      cell(TWO, 150) + cell(TWO, 150) + cell(TWO, 150)]), [150, 150, 150], [21.5, 11, 11.5]],
    ['a long heading beside a column without a width, centred', table(AUTO + '<w:jc w:val="center"/>', [100, 100, 50], [
      spanTwo(headingOf(600)) + cell(TWO),
      cell(TWO, 100) + cell(TWO, 100) + cell(TWO)]), [100, 100, 10.5], [42.5, 11.5]],
    ['a long heading over a noWrap column', table(AUTO, [100, 100], [
      spanTwo(headingOf(300)),
      cell(TWO, 100, '<w:noWrap/>') + cell(TWO, 100)]), [100, 100], [21.5, 11.5]],
  ])('keeps the widths without the one-line share: %s', (_name, body, widths, heights) => {
    const laidOut = tableNode(body, 14);
    expectWidths(laidOut.columnWidthsPt, widths);
    expectWidths(laidOut.rows.map((row) => row.heightPt), heights);
  });

  describe('nested tables', () => {
    const nested = (tableWidth: string, cells: readonly [string, Width?][], layout = '') =>
      table(tableWidth, [50, 50], [cells.map(([text, width]) => cell(text, width ?? null)).join('')], layout);
    const outer = (tableWidth: string, first: Width, second: Width, inner: string) =>
      table(tableWidth, [72, 108], [cell(TWO, first, '', inner) + cell(TWO, second)]);

    it('shrinks a nested table with preferred cell widths into its cell', () => {
      const result = columns(outer(AUTO, 72, 108, nested(AUTO, [['n1', 50], ['n2', 50]])));
      expectWidths(result.outer, [72, 108]);
      // The 72 pt cell less the half points beside its content and half the
      // nested table's own outer rules, shared equally.
      expectWidths(result.nested, [35.25, 35.25]);
    });

    it('widens the cell by nested content that cannot shrink', () => {
      const inner = nested(AUTO, [[word(64)], ['n2']]);
      const result = columns(outer(AUTO, 72, 108, inner));
      expectWidths(result.nested, [64, 11.5]);
      expectWidths(result.outer, [77, 108]);
      // Under a preferred table width the other cell gives way.
      expectWidths(columns(outer(dxa(180), 72, 108, inner)).outer, [77, 103]);
    });

    it('gives a cell without a width the unconstrained width of its nested table', () => {
      const inner = nested(AUTO, [['n1', 50], ['n2', 50]]);
      const result = columns(outer(dxa(180), null, null, inner));
      expectWidths(result.nested, [50, 50]);
      expectWidths(result.outer, [180 * 101.5 / 113, 180 * 11.5 / 113]);
    });

    it('counts a 100% nested table by its content', () => {
      const inner = nested(pct(100), [['n1'], ['n2']]);
      expectWidths(columns(outer(AUTO, null, null, inner)).outer, [24.5, 11.5]);
      // In a cell with a width it fills the cell.
      expectWidths(columns(outer(AUTO, 72, 108, inner)).nested, [35.25, 35.25]);
    });

    it('holds a fixed nested table at its width', () => {
      const inner = nested(dxa(100), [['n1', 50], ['n2', 50]], '<w:tblLayout w:type="fixed"/>');
      const result = columns(outer(AUTO, 72, 108, inner));
      expectWidths(result.nested, [50, 50]);
      expectWidths(result.outer, [101.5, 108]);
    });

    it('sizes nested percentage cells from their content', () => {
      const inner = nested(AUTO, [['n1', '40%'], ['n2', '60%']]);
      const result = columns(table(AUTO, [144, 108], [cell(TWO, 144, '', inner) + cell(TWO, 108)]));
      expectWidths(result.nested, [11.5, 17.25]);
      expectWidths(result.outer, [144, 108]);
    });
  });

  describe('cell margins and rules', () => {
    const margins = (pt: number, rightPt = pt) => `<w:tblCellMar><w:left w:w="${pt * 20}" w:type="dxa"/><w:right w:w="${rightPt * 20}" w:type="dxa"/></w:tblCellMar>`;
    const rules = (eighths: number) => BORDERS.replaceAll('w:sz="4"', `w:sz="${eighths}"`);
    const content = (properties: string) => `<w:tbl><w:tblPr>${AUTO}${properties}</w:tblPr><w:tblGrid>`
      + `<w:gridCol w:w="1440"/><w:gridCol w:w="2160"/></w:tblGrid><w:tr>${cell(SHORT)}${cell(TWO)}</w:tr></w:tbl>`;

    it.each<[string, string, number[]]>([
      // Text of 78.75 and 10.5 pt; each side keeps the larger of the margin
      // (0.5 pt when omitted) and half its rule.
      ['omitted margins, 0.5 pt rules', BORDERS, [79.75, 11.5]],
      ['omitted margins, 3 pt rules', rules(24), [81.75, 13.5]],
      ['zero margins, 0.5 pt rules', BORDERS + margins(0), [79.25, 11]],
      ['zero margins, 3 pt rules', rules(24) + margins(0), [81.75, 13.5]],
      ['2 pt margins, 0.5 pt rules', BORDERS + margins(2), [82.75, 14.5]],
      ['2 pt margins, 3 pt rules', rules(24) + margins(2), [82.75, 14.5]],
      // docx-168 B: the left margin holds the half rules of both sides.
      ['a 7.1 pt left and no right margin, 1 pt rules', rules(8) + margins(7.1, 0), [85.85, 17.6]],
      // Taken from the same rule, not measured.
      ['a 2 pt left and no right margin, 3 pt rules', rules(24) + margins(2, 0), [81.75, 13.5]],
      ['a 2.6 pt left and no right margin, 3 pt rules', rules(24) + margins(2.6, 0), [81.75, 13.5]],
      ['5.4 pt margins, 0.5 pt rules', BORDERS + margins(5.4), [89.55, 21.3]],
      ['5.4 pt margins, 3 pt rules', rules(24) + margins(5.4), [89.55, 21.3]],
    ])('adds to content what keeps it clear of the cell sides: %s', (_name, properties, expected) => {
      expectWidths(columns(content(properties)).outer, expected);
    });

    it('holds the border box of wide rules to the text width', () => {
      const wide = `<w:tbl><w:tblPr>${AUTO}${rules(24)}</w:tblPr><w:tblGrid>`
        + `<w:gridCol w:w="1440"/><w:gridCol w:w="2160"/></w:tblGrid><w:tr>${cell(LONG)}${cell(SHORT)}</w:tr></w:tbl>`;
      const widths = columns(wide).outer;
      expect(widths[0]! + widths[1]!).toBeCloseTo(465.3 - 3, 6);
    });

    it.each<[string, string, number[]]>([
      ['a cell without a width', `<w:tr>${cell(TWO, 72)}${cell(TWO)}</w:tr>`, [72, 21.3]],
      ['a table below its maxima', '', [60.9, 89.1]],
      ['no widths under 180 pt', '', [145.4, 34.6]],
      ['percentage cells', `<w:tr>${cell(SHORT, '40%')}${cell(TWO, '60%')}</w:tr>`, [89.55, 134.3]],
    ])('resolves tables with 5.4 pt margins alike: %s', (name, row, expected) => {
      const tableWidth = name === 'a table below its maxima' ? dxa(150) : name === 'no widths under 180 pt' ? dxa(180) : AUTO;
      const cells = row || (name === 'a table below its maxima'
        ? `<w:tr>${cell(TWO, 72)}${cell(TWO, 108)}</w:tr>` : `<w:tr>${cell(SHORT)}${cell(TWO)}</w:tr>`);
      const body = (extra: string) => `<w:tbl><w:tblPr>${extra.includes('bidiVisual') ? extra : ''}${tableWidth}${extra.includes('bidiVisual') ? '' : extra}${BORDERS}${margins(5.4)}</w:tblPr><w:tblGrid>`
        + `<w:gridCol w:w="1440"/><w:gridCol w:w="2160"/></w:tblGrid>${cells}</w:tbl>`;
      // The same widths whatever the justification, indent, direction or
      // compatibility mode.
      for (const extra of ['', '<w:jc w:val="center"/>', '<w:jc w:val="right"/>',
        '<w:tblInd w:w="400" w:type="dxa"/>', '<w:tblInd w:w="-400" w:type="dxa"/>', '<w:bidiVisual/>']) {
        expectWidths(columns(body(extra)).outer, expected);
      }
      for (const mode of [null, 11, 12, 14]) expectWidths(columns(body(''), mode).outer, expected);
    });
  });

  it('sizes and lays out a cell beside a vertical merge with the rule the merge opens with', () => {
    // The first column is one merged cell whose opening cell has a 6 pt
    // right rule; its continuation carries none of its own. The second
    // column has no width and holds its widest text in the second row.
    const sixWide = 'W'.repeat(6); // 31.5 pt
    const body = `<w:tbl><w:tblPr>${AUTO}${BORDERS}</w:tblPr><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="2160"/></w:tblGrid>`
      + `<w:tr>${cell(TWO, 72, '<w:vMerge w:val="restart"/><w:tcBorders><w:right w:val="single" w:sz="48"/></w:tcBorders>')}${cell(TWO)}</w:tr>`
      + `<w:tr>${cell('', 72, '<w:vMerge/>')}${cell(sixWide)}</w:tr></w:tbl>`;
    const laidOut = tableNode(body);
    // Sizing: the text, half the 6 pt rule on its left, half a point on its right.
    expect(laidOut.columnWidthsPt[1]).toBeCloseTo(31.5 + 3 + 0.5, 6);
    // Layout: the same inset, so the text has exactly its own width.
    const second = laidOut.rows[1]!.cells.at(-1)!;
    expect(second.contentBounds.xPt - second.flowBounds.xPt).toBeCloseTo(3, 6);
    expect(second.contentBounds.widthPt).toBeCloseTo(31.5, 6);
    const paragraphLayout = second.blocks[0]!.layout;
    if (paragraphLayout.kind !== 'paragraph') throw new Error('expected a paragraph');
    expect(paragraphLayout.lines.length).toBe(1);
  });

  describe('further shares', () => {
    it.each<[string, string, number[]]>([
      ['room goes to the columns without a width by their content',
        row(dxa(300), [TWO, 72], [SHORT], [TWO]), [72, 199.3, 28.7]],
      ['columns without a width give way together', row(AUTO, [TWO, 72], [LONG], [HALF]), [72, 255.9, 136.9]],
      ['a column with a width gives way once the other holds only its content',
        row(AUTO, [TWO, 300], [word(237.25)]), [227.55, 237.25]],
      ['a percentage below its content is raised to it', row(dxa(180), [word(106), '40%'], [TWO, '60%']), [106, 74]],
      ['percentages of 100 leave a third column its content',
        row(AUTO, [TWO, '50%'], [TWO, '50%'], [TWO, 72]), [226.65, 226.65, 11.5]],
      ['percentages past 100 are served in turn', row(AUTO, [SHORT, '60%'], [TWO, '60%']), [79.75, 53.2]],
    ])('%s', (_name, body, expected) => {
      expectWidths(columns(body).outer, expected);
    });
  });

  describe('a width that cannot be met', () => {
    const noWrap = (text: string, width: Width = null) => cell(text, width, '<w:noWrap/>');

    it('lets content that does not fit share the text width, each cell keeping its sides', () => {
      // A noWrap cell asks for its text on one line (1569.75 pt); the half
      // points beside each text stay, and the texts share the rest.
      const widths = columns(table(AUTO, [72, 108], [noWrap(LONG) + cell(TWO)])).outer;
      const content = 465.3 - 0.5 - 2;
      expectWidths(widths, [1 + content * 1569.75 / 1580.25, 1 + content * 10.5 / 1580.25]);
      // Word draws 460.8 and 4.1 pt.
      expectWidths(widths, [460.8, 4.1]);
    });

    it('keeps a noWrap cell with a preferred width on that width', () => {
      // Four short words (79.75 pt on one line) in a 72 pt cell.
      expectWidths(columns(table(AUTO, [72, 108], [noWrap(SHORT, 72) + cell(TWO, 108)])).outer, [72, 108]);
    });

    it.each<[string, number, string, Width, number]>([
      ['absolute', 15, dxa(400), '80%', 250],
      ['absolute', 14, dxa(400), '80%', 250],
      ['automatic', 15, AUTO, '80%', 315.3],
      ['relative', 15, pct(100), '70%', 315.3],
    ])('keeps main’s noWrap width beside a percentage cell with %s tblW (mode %i)',
      (_name, mode, tableWidth, cellWidth, expectedFirst) => {
        const body = table(tableWidth, [72, 108], [cell('a', cellWidth) + noWrap(SHORT, 150)]);
        const [first, second] = columns(body, mode).outer;
        expect(first).toBeCloseTo(expectedFirst, 6);
        expect(second).toBeCloseTo(150, 6);
      });

    it('keeps an absolute table width past the text width', () => {
      expectWidths(columns(row(dxa(600), [TWO, 72], [TWO, 108])).outer, [240, 360]);
      // Not only a leading table of mode 15.
      for (const jc of ['', '<w:jc w:val="center"/>', '<w:jc w:val="right"/>']) {
        for (const mode of [14, 15]) {
          expectWidths(columns(row(dxa(600) + jc, [TWO, 72], [TWO, 108]), mode).outer, [240, 360]);
        }
      }
      // A share of the text width is not held to it either (WORD_TABLE_PERCENT_WIDTH).
      const band = 465.3 - 0.5;
      expectWidths(columns(row(pct(150), [TWO, 72], [TWO, 108])).outer, [band * 0.6, band * 0.9]);
    });
  });

  describe('outside the rule', () => {
    const below = row(dxa(150), [TWO, 72], [TWO, 108]);

    it('measures a ragged AutoFit table only once per layout pass', () => {
      const body = table(AUTO, [60, 80], [cell('abc', 60) + cell('def', 80), cell('ghijk', 60)]);
      const measure = vi.spyOn(intrinsicWidths, 'measureTableCellIntrinsicWidths');
      try {
        expect(columns(body).outer).toEqual([60, 80]);
        expect(measure).toHaveBeenCalledTimes(3);
      } finally {
        measure.mockRestore();
      }
    });

    it('keeps nested columns measurable when percentage cells exhaust the width', () => {
      const inner = row(AUTO, ['A', '100%'], ['one two three four', 100]);
      const body = table(AUTO, [200, 100], [cell('A', null, '<w:noWrap/>', inner) + cell('B')]);
      const { outer, nested } = columns(body);
      expect(nested).toHaveLength(2);
      for (const width of [...outer, ...nested]) {
        expect(width).toBeGreaterThan(0);
        expect(Number.isFinite(width)).toBe(true);
      }
    });

    it.each([
      ['auto', AUTO],
      ['300 pt', dxa(300)],
    ])('keeps the grid when staggered spans are the only cells covering a column under %s', (_name, width) => {
      const spanTwo = '<w:gridSpan w:val="2"/>';
      const first = cell('a', 100) + cell('ab', 200, spanTwo);
      const second = cell('bc', 200, spanTwo) + cell('c', 100);
      for (const rows of [[first, second], [second, first]]) {
        expect(columns(table(width, [100, 100, 100], rows)).outer).toEqual([100, 100, 100]);
      }
    });

    it('keeps the grid under a full-width header and staggered spans', () => {
      const spanTwo = '<w:gridSpan w:val="2"/>';
      const header = '<w:trPr><w:tblHeader/></w:trPr>' + cell('Header', 400, '<w:gridSpan w:val="4"/>');
      const first = cell('a', 100) + cell('bc', 200, spanTwo) + cell('d', 100);
      const second = cell('ab', 200, spanTwo) + cell('c', 100) + cell('d', 100);
      const grid = [100, 100, 100, 100];
      expect(columns(table(AUTO, grid, [header, first, second])).outer).toEqual(grid);
    });

    it('keeps main’s widths and text position for a percentage span in mode 15', () => {
      const spanning = cell('W'.repeat(19), '100%', '<w:gridSpan w:val="2"/>');
      const margins = '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>';
      const body = table(AUTO, [50, 50], [spanning, cell('a', 50) + cell('b', 50)])
        .replace(BORDERS, BORDERS.replaceAll('w:sz="4"', 'w:sz="24"') + margins);
      const laidOut = tableNode(body);
      const first = laidOut.rows[0]!.cells[0]!;
      const paragraphLayout = first.blocks[0]!.layout;
      if (paragraphLayout.kind !== 'paragraph') throw new Error('expected a paragraph');
      const text = paragraphLayout.lines[0]!.placements[0]!;
      if (text.kind !== 'text') throw new Error('expected text');
      expect({
        widths: laidOut.columnWidthsPt,
        inset: first.contentBounds.xPt - first.flowBounds.xPt,
        textX: text.origin.xPt,
      }).toEqual({ widths: [50, 50], inset: 0, textX: 0 });
    });

    it('keeps the proportional reduction in a compatibility mode that was not measured', () => {
      expectWidths(columns(below, 13).outer, [60, 90]);
    });

    it('keeps fixed tables on their widths', () => {
      expectWidths(columns(table(dxa(150), [72, 108], [cell(TWO, 72) + cell(TWO, 108)], '<w:tblLayout w:type="fixed"/>')).outer, [60, 90]);
    });
  });
});

describe('WORD_AUTOFIT_WRAPPING_PICTURE_WIDTH', () => {
  const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>';
  const TIGHT = '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/>'
    + '<wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/></wp:wrapPolygon></wp:wrapTight>';
  /** Width of the first column: `runs` before `text` in a cell of a two column table. */
  const first = (runs: string, { text = TWO, mode = 15, tcW = null as Width, direction = '', layout = '' } = {}) => {
    const holder = cell(text, tcW, direction && `<w:textDirection w:val="${direction}"/>`)
      .replace('<w:p>', `<w:p>${runs}`);
    return columns(table(layout ? dxa(180) : AUTO, [72, 108], [holder + cell(TWO)], layout), mode).outer[0]!;
  };

  it.each([12, 14, 15])('gives an AutoFit column the width of its widest wrapping picture in mode %i', (mode) => {
    const text = first('', { mode });
    const inset = text - 2 * 5.25;
    for (const wrap of [SQUARE, TIGHT, '<wp:wrapTopAndBottom/>']) {
      expect(first(anchored(40, wrap), { mode })).toBeCloseTo(40 + inset, 1);
      // Neither the offset nor the text beside it takes part.
      expect(first(anchored(40, wrap, { x: 50 }), { mode })).toBeCloseTo(40 + inset, 1);
      // Word writes a relative width of 0 for "use the extent".
      expect(first(anchored(40, wrap, { percentWidth: 0 }), { mode })).toBeCloseTo(40 + inset, 1);
      expect(first(anchored(40, wrap, { percentWidth: 20 }), { mode })).toBeCloseTo(text, 1);
      expect(first(anchored(40, wrap) + anchored(60, wrap, { x: 50 }), { mode })).toBeCloseTo(60 + inset, 1);
      expect(first(anchored(40, wrap), { mode, tcW: 25 })).toBeCloseTo(40 + inset, 1);
      expect(first(anchored(40, wrap), { mode, tcW: 60 })).toBeCloseTo(60, 1);
      expect(first(anchored(40, wrap, { inCell: 0 }), { mode })).toBeCloseTo(text, 1);
      expect(first(anchored(40, wrap), { mode, tcW: 25, layout: '<w:tblLayout w:type="fixed"/>' }))
        .toBeCloseTo(first('', { mode, tcW: 25, layout: '<w:tblLayout w:type="fixed"/>' }), 1);
    }
    expect(first(anchored(40, '<wp:wrapNone/>'), { mode })).toBeCloseTo(text, 1);
  });

  it.each([14, 15])('takes the width on the page in a rotated cell in mode %i', (mode) => {
    for (const direction of ['btLr', 'tbRl']) {
      const text = first('', { mode, direction });
      const inset = first(anchored(40, SQUARE), { mode, direction }) - 40;
      expect(first(anchored(90, SQUARE), { mode, direction })).toBeCloseTo(90 + inset, 1);
      expect(inset).toBeLessThan(text);
      expect(first(anchored(90, '<wp:wrapNone/>'), { mode, direction })).toBeCloseTo(text, 1);
    }
  });
});
