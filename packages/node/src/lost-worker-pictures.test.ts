// A picture whose bytes no longer arrive because the parser worker failed is a
// good picture: the render must reject instead of painting the page without it.
// The real parser worker modules run here over a WASM stand-in that traps.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { WorkerBridge, deserializeWorkerError, type WorkerLike } from '@silurus/ooxml-core/worker';
import type { Slide } from '@silurus/ooxml-pptx';
import type { ImageAnchor, Worksheet } from '../../xlsx/src/types.js';
import { syntheticDocxModel } from '../../docx/src/testing/synthetic-document.js';
import { loadDocxRendererForTests, importForTests } from './test-imports.js';

const extract = vi.hoisted(() => ({ image: (): Uint8Array => { throw new Error('not set'); } }));
const wasm = vi.hoisted(() => () => {
  const json = new TextEncoder().encode(JSON.stringify({
    slideCount: 0, slides: [], embeddedFonts: [], sheets: [], slideWidth: 1, slideHeight: 1,
    defaultTextColor: null, majorFont: null, minorFont: null, hlinkColor: null, folHlinkColor: null,
    archiveEntryCount: 0, declaredInflatedBytes: 0, distinctInflatedBytes: 0, operationInflatedBytes: 0,
  }));
  class Archive {
    presentation_bootstrap() { return json.slice(); }
    parse() { return json.slice(); }
    resource_usage() { return json.slice(); }
    set_worksheet_limits() {}
    open_document_cursor() {}
    close_document_cursor() {}
    close_presentation_session() {}
    assert_healthy() {}
    extract_image() { return extract.image(); }
    free() {}
  }
  const init = async () => ({});
  return { default: init, reinit: init, DocxArchive: Archive, PptxArchive: Archive, XlsxArchive: Archive };
});
vi.mock('../../docx/src/wasm/docx_parser.js', wasm);
vi.mock('../../pptx/src/wasm/pptx_parser.js', wasm);
vi.mock('../../xlsx/src/wasm/xlsx_parser.js', wasm);

const docx = await loadDocxRendererForTests();
const pptx = await importForTests(() => import('../../pptx/src/renderer.js'), 'PPTX renderer');
const xlsx = await importForTests(() => import('../../xlsx/src/render-orchestrator.js'), 'XLSX renderer');
const formats = ['DOCX', 'PPTX', 'XLSX'] as const;
type Format = typeof formats[number];
type FetchImage = (path: string, mimeType: string) => Promise<Blob>;
type Response = { id?: number; type?: string; kind?: string; message: string; bytes: ArrayBuffer };

const workers = {
  DOCX: { worker: () => import('../../docx/src/worker.js'), source: () => import('../../docx/src/worker-source.js') },
  PPTX: { worker: () => import('../../pptx/src/worker.js'), source: () => import('../../pptx/src/worker-source.js') },
  XLSX: { worker: () => import('../../xlsx/src/worker.js'), source: () => import('../../xlsx/src/worker-source.js') },
};

/** Loads a format's parser worker in this realm behind the Worker interface. */
async function parserWorker(format: Format, module: 'worker' | 'source') {
  const listeners = new Map<string, (event: unknown) => void>();
  const scope = {
    postMessage: (data: unknown) => queueMicrotask(() => listeners.get('message')?.({ data })),
    onmessage: undefined as ((event: unknown) => unknown) | undefined,
  };
  vi.resetModules();
  vi.stubGlobal('self', scope);
  await workers[format][module]();
  const worker = {
    postMessage: (data: unknown) => { void scope.onmessage!({ data }); },
    addEventListener: (type: string, listener: (event: unknown) => void) => { listeners.set(type, listener); },
    removeEventListener: (type: string) => { listeners.delete(type); },
    terminate() {},
  } as unknown as WorkerLike;
  const bridge = new WorkerBridge<Response>(worker, {
    correlate: response => response.id,
    toError: response => (response.kind ?? response.type) === 'error' ? deserializeWorkerError(response) : undefined,
  });
  const message = (name: string, fields: object) => ({ type: name, kind: name, ...fields });
  bridge.post(message('init', { wasmUrl: 'https://example.test/parser.wasm' }));
  const data = new ArrayBuffer(1);
  await bridge.request(id => message('parse', { id, data, buffer: data, resourcePolicy: {
    maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null, internalLimitScale: 1,
  } }));
  const fetchImage = (timeoutMs?: number): FetchImage => async (path, mimeType) => {
    const response = await bridge.request(id => message('extractImage', { id, path }), [], { timeoutMs });
    return new Blob([response.bytes], { type: mimeType });
  };
  return { fetchImage, die: () => listeners.get('error')?.({ type: 'error', message: 'out of memory' }) };
}

async function render(format: Format, fetchImage: FetchImage): Promise<void> {
  const picture = { imagePath: 'media/good.png', mimeType: 'image/png' };
  if (format === 'XLSX') {
    const anchor = { ...picture, fromCol: 0, fromColOff: 0, fromRow: 0, fromRowOff: 0, toCol: 2, toColOff: 0, toRow: 2, toRowOff: 0 };
    const sheet = { name: 'S', rows: [], colWidths: {}, rowHeights: {}, defaultColWidth: 8, defaultRowHeight: 15, images: [anchor as ImageAnchor], charts: [], shapeGroups: [] };
    await xlsx!.prefetchImages(sheet as unknown as Worksheet, new Map(), fetchImage);
    return;
  }
  const context = new Proxy({ measureText: () => ({ width: 0 }) } as Record<string, unknown>, {
    get: (target, key: string) => target[key] ?? (() => undefined),
    set: () => true,
  });
  const canvas = { width: 0, height: 0, style: {}, getContext: () => context } as unknown as HTMLCanvasElement;
  if (format === 'PPTX') {
    const slide = { index: 0, slideNumber: 1, background: null, elements: [{ type: 'picture', ...picture, x: 0, y: 0, width: 952500, height: 952500 }] };
    await pptx!.renderSlide(canvas, slide as unknown as Slide, 952500, 952500, { width: 100, dpr: 1, fetchImage });
    return;
  }
  const model = syntheticDocxModel('plain', { paragraphs: 1, wordsPerParagraph: 1 });
  const [paragraph] = model.body;
  if (paragraph?.type !== 'paragraph') throw new Error('Expected paragraph');
  paragraph.runs = [{ type: 'image', ...picture, widthPt: 20, heightPt: 20 }] as typeof paragraph.runs;
  await docx!.renderDocumentToCanvas(model, canvas, 0, { fetchImage, dpr: 1, currentDate: 0 });
}

describe.skipIf(!docx || !pptx || !xlsx).each(formats)('%s pictures of a lost worker', format => {
  afterEach(() => { vi.unstubAllGlobals(); });

  it('rejects the render when the worker dies', async () => {
    const { fetchImage, die } = await parserWorker(format, 'worker');
    extract.image = () => { die(); return new Uint8Array(1); };
    await expect(render(format, fetchImage())).rejects.toThrow('Worker error: out of memory');
    await expect(render(format, fetchImage())).rejects.toThrow('Worker error: out of memory');
  });

  it('rejects the render when the worker does not answer in time', async () => {
    const { fetchImage } = await parserWorker(format, 'worker');
    // Holds the worker's answer back beyond the request's own limit.
    const slow = fetchImage(0);
    extract.image = () => new Uint8Array(1);
    vi.stubGlobal('queueMicrotask', (task: () => void) => { setTimeout(task, 50); });
    await expect(render(format, slow)).rejects.toThrow('worker request timed out after 0ms');
  });

  it.each(['worker', 'source'] as const)('rejects the render that traps the parser and every later one (%s module)', async module => {
    const { fetchImage } = await parserWorker(format, module);
    extract.image = () => { throw new WebAssembly.RuntimeError('unreachable'); };
    await expect(render(format, fetchImage())).rejects.toThrow('WASM parser trapped');
    // The trap discarded the opened file, so no picture can be read any more.
    await expect(render(format, fetchImage())).rejects.toThrow(/loaded/);
  });

  it('skips a picture the archive cannot read', async () => {
    const { fetchImage } = await parserWorker(format, 'worker');
    extract.image = () => { throw new Error('missing part'); };
    await expect(render(format, fetchImage())).resolves.toBeUndefined();
  });
});
