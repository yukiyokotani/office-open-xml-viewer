/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, expect, it } from 'vitest';
// @ts-ignore — shared synthetic ZIP fixture is a plain JavaScript module.
import { storedZip } from '../../../tests/fixtures/chart-ex-packages.mjs';
import { initSync, XlsxArchive } from './wasm/xlsx_parser.js';
import { renderViewport } from './renderer.js';
import type { ParsedWorkbook, Row, Worksheet } from './types.js';

// ECMA-376 §12.3.20: a package has "no more than one Styles part", so a
// workbook without one is valid. Its cells may still name styles.

beforeAll(() => {
  initSync({ module: new Uint8Array(readFileSync(new URL('./wasm/xlsx_parser_bg.wasm', import.meta.url))) });
});

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CONTENT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

function workbookWithoutStyles(): Uint8Array {
  return storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/xl/workbook.xml" ContentType="${CONTENT}.sheet.main+xml"/>`
      + `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CONTENT}.worksheet+xml"/></Types>`],
    ['_rels/.rels', `<Relationships xmlns="${REL}">`
      + `<Relationship Id="rId1" Type="${OFFICE_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE_REL}">`
      + '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', `<Relationships xmlns="${REL}">`
      + `<Relationship Id="rId1" Type="${OFFICE_REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`],
    ['xl/worksheets/sheet1.xml', `<worksheet xmlns="${MAIN}"><cols><col min="3" max="3" width="9" style="5"/></cols>`
      + '<sheetData><row r="1" s="5" customFormat="1"><c r="A1" s="5"><v>7.5</v></c>'
      + '<c r="B1" s="5" t="inlineStr"><is><t>text</t></is></c><c r="C1"><v>3</v></c></row></sheetData>'
      + '<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1">'
      + '<formula>A1=7.5</formula></cfRule></conditionalFormatting></worksheet>'],
  ]) as Uint8Array;
}

function parse(bytes: Uint8Array): { workbook: ParsedWorkbook; worksheet: Worksheet } {
  const archive = new XlsxArchive(bytes, undefined, undefined, undefined);
  const decode = (data: Uint8Array) => JSON.parse(new TextDecoder().decode(data));
  try {
    const workbook = decode(archive.parse()) as ParsedWorkbook;
    archive.open_sheet_cursor(0, 'Sheet1');
    const rows: Row[] = [];
    for (let pull = 0; pull < 4; pull++) {
      const unit = decode(archive.pull_sheet_cursor(128)) as
        | { kind: 'preview' }
        | { kind: 'rows'; rows: Row[] }
        | { kind: 'finished'; worksheet: Worksheet };
      if (unit.kind === 'rows') rows.push(...unit.rows);
      if (unit.kind === 'finished') {
        archive.acknowledge_sheet_cursor_terminal();
        return { workbook, worksheet: { ...unit.worksheet, rows } };
      }
    }
    throw new Error('single-row worksheet did not finish');
  } finally {
    archive.free();
  }
}

it('paints a workbook without a styles part in the default format', () => {
  const { workbook, worksheet } = parse(workbookWithoutStyles());
  expect(workbook.styles.cellXfs).toEqual([]);
  expect(worksheet.rows[0].cells[0].styleIndex).toBe(5);

  const painted: { text: string; font: string; color: unknown }[] = [];
  const noop = () => {};
  const ctx: Record<string, unknown> = {
    canvas: { width: 400, height: 200 },
    font: '11px sans-serif',
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textBaseline: 'alphabetic', textAlign: 'left', letterSpacing: '0px', direction: 'ltr', globalAlpha: 1,
    measureText: (s: string) => ({ width: [...s].length * 8 }),
    fillText: (text: string) => { painted.push({ text, font: String(ctx.font), color: ctx.fillStyle }); },
    strokeText: noop, fillRect: noop, strokeRect: noop, clearRect: noop, beginPath: noop, closePath: noop,
    moveTo: noop, lineTo: noop, rect: noop, arc: noop, fill: noop, stroke: noop, clip: noop, save: noop,
    restore: noop, translate: noop, rotate: noop, scale: noop, setLineDash: noop, setTransform: noop,
    createLinearGradient: () => ({ addColorStop: noop }),
  };
  renderViewport(ctx as unknown as CanvasRenderingContext2D, worksheet, workbook.styles,
    { row: 1, col: 1, rows: 1, cols: 3 });
  const cells = ['7.5', 'text', '3'].map(text => painted.find(entry => entry.text === text));
  // 11 pt, black, neither bold nor italic, for the styled and the plain cells.
  for (const cell of cells) {
    expect(cell).toMatchObject({ color: '#000000' });
    expect(cell!.font).toBe(cells[0]!.font);
    expect(cell!.font).not.toMatch(/bold|italic/);
  }
});
