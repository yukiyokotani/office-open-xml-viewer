import { afterEach, describe, expect, it, vi } from 'vitest';
import { acquireXlsxWorksheet, acquireXlsxWorksheetPreview, XlsxWorkbook, xlsxCellDisplayTexts } from './workbook.js';
import { formulaSheetsOf } from './formula-cells.js';
import { DEFAULT_XLSX_WORKSHEET_POLICY } from './internal/worksheet-policy.js';
import type { PullSessionCommand } from '@silurus/ooxml-core/worker';
import type { Worksheet, WorkerRequest } from './types.js';

const mocks = vi.hoisted(() => ({ render: vi.fn() }));
vi.mock('./render-orchestrator.js', async (load) => ({
  ...await load<typeof import('./render-orchestrator.js')>(),
  renderWorksheetViewport: mocks.render,
}));

const SHEETS = 30;
const DXFS = [
  { font: null, fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: null }, border: null },
  { font: null, fill: null, border: null, numFmt: { numFmtId: 200, formatCode: '0.00' } },
];

/** A workbook whose sheets each have a cell with the value 2 and a rule that counts it in
 * the same areas of `Data`. */
function makeWorkbook(dxfId: number, policy = DEFAULT_XLSX_WORKSHEET_POLICY, source = (_sheet: number) => 'Data') {
  const sheetBySession = new Map<number, number>();
  const reads: unknown[] = [];
  let id = 1;
  const json = (value: unknown) => new TextEncoder().encode(JSON.stringify(value)).buffer;
  const respond = async (message: WorkerRequest | PullSessionCommand<number>): Promise<unknown> => {
    if ('type' in message) {
      if (message.type === 'openSheetSession') {
        sheetBySession.set(message.sessionId, message.sheetIndex);
        return { type: 'sheetSessionOpened', id: message.id };
      }
      if (message.type === 'toMarkdown') return { type: 'markdownRendered', id: message.id, markdown: '' };
      if (message.type !== 'readFormulaCells') throw new Error(message.type);
      reads.push(message.request);
      const cells = [1, 2, 2].map((number, i) => ({ row: i + 1, col: 1, value: { type: 'number', number } }));
      return { type: 'imageExtracted', id: message.id, bytes: json({ cells, textBytes: 0, all: false }) };
    }
    if (message.kind !== 'pull') return { ...message, kind: 'accepted', command: message.kind };
    const sheet = sheetBySession.get(message.sessionId)!;
    const payload = json(message.sequence === 0
      ? { kind: 'rows', rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, value: { type: 'number', number: 2 } }] }] }
      : { kind: 'finished', worksheet: {
        name: `Sheet${sheet}`, rows: [], colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
        mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
        conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom: 1, right: 1 }], rules: [{ type: 'expression', formula: `COUNTIF(${source(sheet)}!$A$1:$A$3,A1)=2`, dxfId, priority: 1, stopIfTrue: false }] }],
        formulaSheets: [{ name: source(sheet), ranges: [{ top: 1, left: 1, bottom: 3, right: 1 }] }],
      } });
    return { ...message, kind: 'chunk', byteLength: payload.byteLength, done: message.sequence === 1, payload };
  };
  const bridge = { request: (build: (id: number) => never) => respond(build(id++)), transport: () => bridge, forgetOrphaned: vi.fn(), terminate: vi.fn() };
  const workbook = Object.assign(Object.create(XlsxWorkbook.prototype) as object, {
    _mode: 'main', bridge, resourceFailure: null, worksheetPolicy: policy,
    parsedWorkbook: { workbook: { sheets: Array.from({ length: SHEETS }, (_, i) => ({ name: `Sheet${i}` })) }, sharedStrings: [], styles: { dxfs: DXFS, cellXfs: [{}], numFmts: [] } },
    sheetCache: new Map(), sheetCacheUsage: new Map(), sheetLeases: new Map(), evictingSheets: new Map(), sheetLoads: new Map(),
    retainedSheetUsage: { rows: 0, cells: 0, ownedUtf8Bytes: 0, jsonBytes: 0 }, retainedFontSets: new Map(), rawParts: { clear: vi.fn() },
  }) as unknown as XlsxWorkbook;
  const text = (worksheet: Worksheet) => workbook[xlsxCellDisplayTexts](worksheet)(worksheet.rows[0]!.cells[0]!).text;
  return { workbook, reads, text };
}

afterEach(() => { mocks.render.mockReset(); });

describe('the cells of other sheets that formulas name', () => {
  it('are not read to open, search or export sheets whose rules change no text', async () => {
    const { workbook, reads, text } = makeWorkbook(0);
    for (let i = 0; i < SHEETS; i += 1) {
      const { worksheet, release } = await acquireXlsxWorksheet(workbook, i);
      expect(text(worksheet)).toBe('2');
      release();
      await workbook.getWorksheet(i);
      const preview = await acquireXlsxWorksheetPreview(workbook, i);
      await preview.completion;
      preview.release();
    }
    await workbook.toMarkdown();
    expect(reads).toEqual([]);
  });

  it('are read once to paint all sheets', async () => {
    const { workbook, reads } = makeWorkbook(0);
    for (let i = 0; i < SHEETS; i += 1) await workbook.renderViewport({} as OffscreenCanvas, i, { row: 1, col: 1, rows: 1, cols: 1 });
    expect(reads).toEqual([['Data', new Uint32Array([1, 1, 3, 1]), false, 250_000, 32 * 2 ** 20]]);
    const painted = mocks.render.mock.calls.map(([{ ws }]) => formulaSheetsOf(ws)[0]!.source?.cells);
    expect(painted).toHaveLength(SHEETS);
    expect(painted[0]).toHaveLength(3);
    expect(new Set(painted).size).toBe(1);
  });

  it.each([acquireXlsxWorksheet, acquireXlsxWorksheetPreview])('are read once for texts that a rule changes: %o', async (acquire) => {
    const { workbook, reads, text } = makeWorkbook(1);
    for (let i = 0; i < SHEETS; i += 1) {
      const { worksheet, release } = await acquire(workbook, i);
      expect(text(worksheet)).toBe('2.00');
      release();
    }
    expect(reads).toHaveLength(1);
  });

  it('never count as blank for a search that goes on after they were given up', async () => {
    const policy = { ...DEFAULT_XLSX_WORKSHEET_POLICY, worksheet: { ...DEFAULT_XLSX_WORKSHEET_POLICY.worksheet, maxCells: 5 } };
    const { workbook } = makeWorkbook(1, policy, (sheet) => `Data${sheet}`);
    const { worksheet } = await acquireXlsxWorksheet(workbook, 0);
    // The value 9 is in none of the three cells.
    Object.assign(worksheet.conditionalFormats[0]!.rules[0]!, { formula: 'COUNTIF(Data0!$A$1:$A$3,9)=0' });
    const cell = worksheet.rows[0]!.cells[0]!;
    const texts = workbook[xlsxCellDisplayTexts](worksheet);
    expect(texts(cell).text).toBe('2.00');
    await workbook.renderViewport({} as OffscreenCanvas, 1, { row: 1, col: 1, rows: 1, cols: 1 });
    // Without room for both the rule is unsupported until the next search reads them.
    expect(texts({ ...cell }).text).toBe('2');
    const next = await acquireXlsxWorksheet(workbook, 0);
    expect(workbook[xlsxCellDisplayTexts](next.worksheet)(cell).text).toBe('2.00');
  });
});
