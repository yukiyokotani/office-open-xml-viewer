import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ModelSource, ModelSourceModuleDescriptor } from '@silurus/ooxml-core';
import { buildCfbFixture } from '@silurus/ooxml-core/testing';
import { XlsxWorkbook } from './workbook.js';
import { XLSX_HOST_LAYOUT_REQUEST, XLSX_HOST_LAYOUT_RESULT } from './internal/host-layout.js';
import type { ParsedWorkbook, Worksheet } from './types.js';
import { GridGeometry } from './internal/grid-geometry.js';

const mocks = vi.hoisted(() => ({ computeMdw: vi.fn(() => 8) }));
vi.mock('./renderer.js', async (load) => ({
  ...await load<typeof import('./renderer.js')>(),
  computeMdw: mocks.computeMdw,
}));

type Message = Record<string, unknown>;
type Script = (worker: ProtocolWorker, message: Message) => void;

/** A worker that answers the XLSX parse protocol from a test script. */
class ProtocolWorker {
  static instances: ProtocolWorker[] = [];
  static script: Script = () => undefined;
  terminated = false;
  readonly messages: Message[] = [];
  readonly transfers: (Transferable[] | undefined)[] = [];
  private readonly listeners = new Set<(event: MessageEvent) => void>();
  constructor() { ProtocolWorker.instances.push(this); }
  postMessage(message: unknown, transfer?: Transferable[]): void {
    this.messages.push(message as Message);
    this.transfers.push(transfer);
    const script = ProtocolWorker.script;
    queueMicrotask(() => script(this, message as Message));
  }
  addEventListener(type: string, listener: (event: MessageEvent) => void): void {
    if (type === 'message') this.listeners.add(listener);
  }
  removeEventListener(type: string, listener: (event: MessageEvent) => void): void {
    if (type === 'message') this.listeners.delete(listener);
  }
  reply(data: unknown): void {
    for (const listener of [...this.listeners]) listener({ data } as MessageEvent);
  }
  terminate(): void { this.terminated = true; }
}

const globals = globalThis as Record<string, unknown>;
const originals = { Worker: globals.Worker, location: globals.location };
const descriptor: ModelSourceModuleDescriptor = {
  protocol: 'ooxml-model-source-module/v2',
  target: 'xlsx',
  moduleUrl: 'https://example.test/source.mjs',
  config: {},
};
const CALIBRI_11 = { family: 'Calibri', sizePt: 11, bold: false, italic: false };
const cfbBytes = () => buildCfbFixture(['Root Entry', 'Workbook']);
const workbookJson = () => new TextEncoder().encode(JSON.stringify({
  workbook: { sheets: [{ name: 'Sheet1' }] }, styles: {}, sharedStrings: [],
})).buffer;

/**
 * The parse worker's side of a model-source load: ask the page to measure the
 * Normal font, then answer the parse with the width the page returned.
 */
function parseWorkerScript(): Script {
  let pendingParse: number | undefined;
  return (worker, message) => {
    if (message.type === 'parse') {
      pendingParse = message.id as number;
      worker.reply({ type: XLSX_HOST_LAYOUT_REQUEST, requestId: 41, font: CALIBRI_11 });
    } else if (message.type === XLSX_HOST_LAYOUT_RESULT && pendingParse !== undefined) {
      const width = message.maximumDigitWidth as number | undefined;
      worker.reply({
        type: 'parsed', id: pendingParse, workbookJson: workbookJson(), usage: undefined,
        ...(width === undefined ? {} : { layoutMetrics: { maximumDigitWidth: width } }),
      });
    } else if (message.type === 'toMarkdown') {
      worker.reply({
        type: 'error', id: message.id, name: 'Error',
        message: 'Markdown conversion is unsupported for this source',
      });
    }
  };
}

function fakeSource(claim = true) {
  const release = vi.fn();
  const beginLoad = vi.fn(() => ({ module: descriptor, release }));
  const source = { target: 'xlsx', claim: vi.fn(() => claim), beginLoad } as unknown as ModelSource<'xlsx'>;
  return { source, beginLoad, release };
}

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  globals.Worker = originals.Worker;
  globals.location = originals.location;
  ProtocolWorker.instances = [];
  mocks.computeMdw.mockClear();
});

function install(script: Script): void {
  globals.Worker = ProtocolWorker;
  globals.location = { href: 'http://localhost/' };
  ProtocolWorker.script = script;
}

describe('XlsxWorkbook.load with model sources', () => {
  it('forwards a claimed load and answers its host layout request with the renderer measurement', async () => {
    install(parseWorkerScript());
    const sheet = { name: 'Sheet1', rows: [], colWidths: {}, rowHeights: {},
      defaultColWidth: 8.43, defaultRowHeight: 15, mergeCells: [],
      freezeRows: 0, freezeCols: 0, conditionalFormats: [], images: [], charts: [] } as Worksheet;
    vi.spyOn(XlsxWorkbook.prototype, 'getWorksheet').mockResolvedValue(sheet);
    const { source, release } = fakeSource();
    const workbook = await XlsxWorkbook.load(cfbBytes(), { legacyXls: source });

    const worker = ProtocolWorker.instances[0]!;
    expect(worker.messages.filter((message) => message.type === 'parse')).toEqual([
      expect.objectContaining({ source: descriptor }),
    ]);
    expect(mocks.computeMdw).toHaveBeenCalledExactlyOnceWith('Calibri', 11, undefined, undefined, 400, 'normal',
      undefined, undefined, undefined, { family: undefined, charset: undefined });
    expect(worker.messages).toContainEqual({
      type: XLSX_HOST_LAYOUT_RESULT, requestId: 41, maximumDigitWidth: 8,
    });
    // The parse response's width becomes the workbook's authoritative MDW input.
    expect((workbook as unknown as { parsedWorkbook: ParsedWorkbook }).parsedWorkbook.layoutMetrics)
      .toEqual({ maximumDigitWidth: 8 });
    expect(workbook.sheetNames).toEqual(['Sheet1']);
    // The source subclass must keep the measured host scalar after resolving
    // its renderer dependency; a later realm measurement must not replace it.
    const projected = await workbook.getWorksheet(0);
    expect(GridGeometry.forWorksheetMeasured(projected, () => 20).col.sizeOf(1)).toBe(67);
    expect(release).toHaveBeenCalledOnce();
    await expect(workbook.toMarkdown()).rejects.toThrow('Markdown conversion is unsupported for this source');
    workbook.destroy();
  });

  it('formats grouped cells and built-in short dates independently for two workbooks', async () => {
    vi.stubGlobal('navigator', { languages: ['en-US'] });
    const bootstrap = JSON.parse(new TextDecoder().decode(workbookJson()));
    bootstrap.styles.cellXfs = [{ numFmtId: 4 }, { numFmtId: 14 }, { numFmtId: 0 }];
    install((worker, msg) => {
      if (msg.type === 'parse') {
        worker.reply({
          type: 'parsed', id: msg.id,
          workbookJson: new TextEncoder().encode(JSON.stringify(bootstrap)).buffer,
        });
      }
    });
    const legacyXls = fakeSource().source;
    const [german, french] = await Promise.all([
      XlsxWorkbook.load(cfbBytes(), { legacyXls, regionalFormat: 'DE-de' }),
      XlsxWorkbook.load(cfbBytes(), { legacyXls, regionalFormat: 'fr-FR' }),
    ]);
    try {
      const sheet = { date1904: false } as Worksheet;
      const number = { row: 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number: 1234.5 } };
      const date = { ...number, styleIndex: 1, value: { ...number.value, number: 45_659 } };
      const general = { ...number, styleIndex: 2 };
      expect(german.cellText(sheet, number)).toBe('1.234,50');
      expect(french.cellText(sheet, number)).toBe('1\u202f234,50');
      expect(german.cellText(sheet, date)).toBe('2.1.2025');
      expect(french.cellText(sheet, date)).toBe('02/01/2025');
      expect(german.cellText(sheet, general)).toBe('1234,5');
    } finally {
      german.destroy();
      french.destroy();
    }
  });

  it('terminates an opened worker when release throws after a successful parse', async () => {
    install(parseWorkerScript());
    const failure = new Error('release failed');
    const { source, release } = fakeSource();
    release.mockImplementation(() => { throw failure; });
    await expect(XlsxWorkbook.load(cfbBytes(), { legacyXls: source })).rejects.toBe(failure);
    expect(release).toHaveBeenCalledOnce();
    expect(ProtocolWorker.instances[0]!.terminated).toBe(true);
  });

  it('keeps unclaimed input on the OOXML path and releases a failed load once', async () => {
    install(() => undefined);
    const unclaimed = fakeSource(false);
    await expect(XlsxWorkbook.load(cfbBytes(), { legacyXls: unclaimed.source }))
      .rejects.toMatchObject({ code: 'legacy-binary-format' });
    expect(unclaimed.beginLoad).not.toHaveBeenCalled();
    expect(ProtocolWorker.instances).toEqual([]);

    install((worker, message) => {
      if (message.type === 'parse') {
        worker.reply({ type: 'error', id: message.id, name: 'Error', message: 'source parse failed' });
      }
    });
    const failing = fakeSource();
    await expect(XlsxWorkbook.load(cfbBytes(), { legacyXls: failing.source }))
      .rejects.toThrow('source parse failed');
    expect(failing.release).toHaveBeenCalledOnce();
    expect(ProtocolWorker.instances[0]!.terminated).toBe(true);
  });
});
