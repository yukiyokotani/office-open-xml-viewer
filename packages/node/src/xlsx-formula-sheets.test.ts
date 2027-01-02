import { expect, it, vi } from 'vitest';
import type { Cell, Worksheet } from '@silurus/ooxml-xlsx';
import { storedZip } from './test-ooxml-package.ts';
import { materializeXlsxWorkbook, materializeXlsxWorksheet, openXlsxWorkbook } from './xlsx.ts';
// Test-only direct relative import of the evaluator.
import { FormulaCells, formulaSheetsOf } from '@silurus/ooxml-xlsx/internal/session';
import { compileCf, evaluateCf } from '../../xlsx/src/conditional-format.ts';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** Sheets `Data`, `Data2` and so on with some filled columns behind `others` sheets with
 * one cell, whose rule is `formula`. */
function workbook(rows: number, others: number, formula: string, filled = 1, cols = 'AB', damage = ''): Uint8Array {
  const ids = Array.from({ length: others + filled }, (_, i) => i + 1);
  const sheet = (data: string, rule = '') => `<worksheet xmlns="${MAIN}"><sheetData>${data}</sheetData>${rule}</worksheet>`;
  const rule = `<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`;
  const data = Array.from({ length: rows }, (_, i) => `<row r="${i + 1}">${[...cols].map((col) => `<c r="${col}${i + 1}"><v>${i}</v></c>`).join('')}</row>`).join('');
  return storedZip({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
    '_rels/.rels': `<Relationships xmlns="${PACKAGE}"><Relationship Id="r" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets>${ids.map((id) => `<sheet name="${id > others ? `Data${id === others + 1 ? '' : id - others}` : `S${id}`}" sheetId="${id}" r:id="r${id}"/>`).join('')}</sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PACKAGE}">${ids.map((id) => `<Relationship Id="r${id}" Type="${OFFICE}/worksheet" Target="worksheets/s${id}.xml"/>`).join('')}</Relationships>`,
    ...Object.fromEntries(ids.map((id) => [`xl/worksheets/s${id}.xml`, id > others ? sheet(data + damage) : sheet('<row r="1"><c r="A1"><v>1</v></c></row>', rule)])),
  });
}

/** The cells that the worksheets hold, and those of them that formulas need. */
function retained(worksheets: readonly Worksheet[]) {
  const needed = new Set<Cell>();
  let cells = 0;
  for (const worksheet of worksheets) {
    for (const row of worksheet.rows) cells += row.cells.length;
    for (const { source } of formulaSheetsOf(worksheet)) for (const cell of source?.cells ?? []) needed.add(cell);
  }
  for (const worksheet of worksheets) for (const row of worksheet.rows) for (const cell of row.cells) if (needed.has(cell)) cells -= 1;
  return { cells: cells + needed.size, needed: needed.size };
}

/** The worksheets that a session gives for the sheets, one after the other. */
async function stream(bytes: Uint8Array, sheets: readonly number[]): Promise<Worksheet[]> {
  const session = await openXlsxWorkbook(bytes);
  const worksheets: Worksheet[] = [];
  for (const index of sheets) {
    const rows: Worksheet['rows'] = [];
    for await (const unit of session.worksheetRows(index)) {
      if (unit.kind === 'rows') rows.push(...unit.rows);
      else worksheets.push(Object.assign(unit.worksheet, { rows }));
    }
  }
  await session.close();
  return worksheets;
}

/** Whether the rule of a worksheet applies to its first cell. */
function applies(worksheet: Worksheet): boolean {
  const cf = compileCf(worksheet, undefined, []);
  const rule = cf.compiled[0]!.rule as { dxf?: unknown };
  rule.dxf = { font: null, fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: null }, border: null };
  return evaluateCf(worksheet.rows[0]!.cells[0]!, 1, 1, cf, []).fill !== undefined;
}

it('reads the cells that the formulas of sixteen sheets name once, and keeps them once', async () => {
  const bytes = workbook(60_000, 16, 'COUNTIF(Data!$A$1:$B$60000,A1)=2');
  const add = vi.spyOn(FormulaCells.prototype, 'add');
  expect(retained((await materializeXlsxWorkbook(bytes)).worksheets)).toEqual({ cells: 120_016, needed: 120_000 });
  // The worksheet `Data` has them.
  expect(add).not.toHaveBeenCalled();
  const worksheets = await stream(bytes, Array.from({ length: 16 }, (_, i) => i));
  expect(retained(worksheets)).toEqual({ cells: 120_016, needed: 120_000 });
  expect(add).toHaveBeenCalledTimes(1);
  expect(worksheets.every(applies)).toBe(true);
}, 60_000);

it('opens a worksheet that has no room for the cells that formulas name', async () => {
  const bytes = workbook(100, 4, 'COUNTIF(Data!$A$1:$B$100,A1)=2');
  const open = (maxCells: number) => materializeXlsxWorksheet(bytes, 0, { xlsxWorksheetLimits: { maxCells } });
  expect(applies(await open(200))).toBe(true);
  expect(applies(await open(199))).toBe(false);
});

it('evaluates formulas on other sheets in a workbook that fills the limits', async () => {
  const { worksheets } = await materializeXlsxWorkbook(workbook(40_000, 1, 'COUNTIF(Data!$A$1:$C$40000,A1)=3', 4, 'ABC'));
  expect(retained(worksheets)).toEqual({ cells: 480_001, needed: 120_000 });
  expect(applies(worksheets[0]!)).toBe(true);
  expect(applies(structuredClone(worksheets[0]!))).toBe(true);
}, 60_000);

it('gives each worksheet only the cells that its formulas name', async () => {
  const bytes = workbook(1000, 2, 'COUNT(Data!$A$2)=1');
  const all = await materializeXlsxWorkbook(bytes);
  for (const worksheets of [all.worksheets.slice(0, 2), await stream(bytes, [0, 1])]) {
    expect(worksheets.every(applies)).toBe(true);
    expect(worksheets.map((worksheet) => formulaSheetsOf(worksheet)[0]!.source!.cells!.length)).toEqual([1, 1]);
  }
});

it('leaves the cells that worksheets share out of JSON, and in a structured clone', async () => {
  const bytes = workbook(2000, 16, 'COUNTIF(Data!$A$1:$B$2000,A1)=2');
  const model = await materializeXlsxWorkbook(bytes);
  // The cells of `Data` are written once, as its rows. With those of each `source` it would be 17 times.
  const rows = JSON.stringify(model.worksheets[16]!.rows).length;
  const text = JSON.stringify(model);
  expect(JSON.stringify(formulaSheetsOf(model.worksheets[0]!)[0]!.source!.cells).length).toBeGreaterThan(rows / 2);
  expect(text.length).toBeLessThan(rows * 1.5);
  for (const worksheet of [...model.worksheets.slice(0, 2), ...await stream(bytes, [0, 1])]) {
    expect(applies(worksheet)).toBe(true);
    expect(applies(structuredClone(worksheet))).toBe(true);
    const read = JSON.parse(JSON.stringify(worksheet)) as Worksheet;
    expect(formulaSheetsOf(read)).toEqual([{ name: 'Data', ranges: [{ top: 1, left: 1, bottom: 2000, right: 2 }] }]);
    expect(applies(read)).toBe(false);
  }
});

it('reads the named cells of a sheet that is damaged behind them', async () => {
  const bytes = workbook(30, 1, 'COUNT(Data!$A$1:$A$9)=9', 1, 'AB', '</oops>');
  const { worksheets } = await materializeXlsxWorkbook(bytes);
  expect(worksheets[1]!.parseError).toBeTruthy();
  expect(applies(worksheets[0]!)).toBe(true);
  expect((await stream(bytes, [0])).map(applies)).toEqual([true]);
});

it.each([
  // Row 3 of the sheet holds 2 in both columns. Its second argument makes them match.
  ['SUMIF(Data!$A$1:$A$3,"&gt;0",Data!$B$1)=3', true],
  ['AVERAGEIF(Data!$A$1:$A$3,2,Data!$B$1)=2', true],
  ['SUMIF(Data!$A$1:$A$3,"&gt;0",Data!$B$1)=0', false],
])('resizes the sum range on another sheet: %s', async (formula, result) => {
  const { worksheets: [worksheet] } = await materializeXlsxWorkbook(workbook(5, 1, formula));
  expect(applies(worksheet!)).toBe(result);
});
