import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import type { ModelSource } from '@silurus/ooxml-core';
import { buildCfbFixture } from '@silurus/ooxml-core/testing';
import { DocxDocument, docxViewerLoadSignal, type LoadOptions } from './document.js';
import { PaginationAbortError } from './layout/pagination-scheduler.js';
import { layoutSourceStore } from './layout-source-model-adapter.js';
import { installStubCanvas, syntheticDocxModel } from './testing/synthetic-document.js';
import { installDeterministicPaginationHost } from './testing/deterministic-pagination-host.js';

const hook = vi.hoisted(() => ({ ticks: 0, abort: () => {} }));
vi.mock('./served-face-lines.js', async (load) => {
  const actual = await load<typeof import('./served-face-lines.js')>();
  return {
    ...actual,
    prepareServedFaceLines: (...args: Parameters<typeof actual.prepareServedFaceLines>) => {
      const pending = actual.prepareServedFaceLines(...args);
      void pending.then(async () => {
        for (let tick = 0; tick < hook.ticks; tick++) await null;
        hook.abort();
      });
      return pending;
    },
  };
});

beforeAll(() => { installStubCanvas(); });
afterEach(() => { vi.restoreAllMocks(); vi.unstubAllGlobals(); });

const modelSource: ModelSource<'docx'> = {
  target: 'docx',
  claim: () => true,
  beginLoad: () => ({
    module: {
      protocol: 'ooxml-model-source-module/v2', target: 'docx',
      moduleUrl: 'https://example.test/source.mjs', config: {},
    },
    release: () => {},
  }),
};
const loads: [string, () => ArrayBuffer, LoadOptions][] = [
  ['an ordinary load', () => new Uint8Array([0x50, 0x4b, 3, 4, 0, 0, 0, 0]).buffer, {}],
  ['a model source load', () => buildCfbFixture(['Root Entry', 'WordDocument', '1Table']), { legacyDoc: modelSource }],
];

// destroy() clears the parsed source, so a step that reads it after an await
// without a check of its own would fail with a TypeError instead.
describe.each(loads)('%s', (_name, bytes, loadOptions) => {
  it.each([0, 1, 2, 3])('rejects an abort %s microtasks after the served faces with the abort error', async (ticks) => {
    vi.stubGlobal('Worker', class {
      postMessage(): void {}
      addEventListener(): void {}
      removeEventListener(): void {}
      terminate(): void {}
    });
    vi.stubGlobal('location', { href: 'http://localhost/' });
    installDeterministicPaginationHost();
    vi.spyOn(DocxDocument.prototype as unknown as { _parse(): Promise<void> }, '_parse')
      .mockImplementation(async function (this: unknown) {
        const model = syntheticDocxModel('plain', { paragraphs: 3, wordsPerParagraph: 120 });
        Object.assign(this as object, { _document: model, _source: layoutSourceStore(model), _meta: null });
      });
    const controller = new AbortController();
    hook.ticks = ticks;
    hook.abort = () => controller.abort();
    const options = {
      ...loadOptions,
      [docxViewerLoadSignal]: {
        signal: controller.signal, requestedView: () => undefined, subscribeViewChange: () => () => {},
      },
    } as LoadOptions;
    await expect(DocxDocument.load(bytes(), options))
      .rejects.toBeInstanceOf(PaginationAbortError);
  });
});
