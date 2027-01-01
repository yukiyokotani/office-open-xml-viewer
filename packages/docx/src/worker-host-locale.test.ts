import { afterEach, expect, it, vi } from 'vitest';
import { DocxDocument } from './document.js';

vi.mock('./wasm/docx_parser.js', () => ({
  default: async () => undefined, reinit: async () => undefined, DocxArchive: class { free(): void {} },
}));

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

// Main mode parses in a worker that paints nothing, so only worker mode (the
// render worker) needs the locale.
it('sends the explicit regional format with the worker-mode parse request', async () => {
  const posted: Record<string, unknown>[] = [];
  vi.stubGlobal('navigator', { language: 'en-US' });
  vi.stubGlobal('location', { href: 'http://localhost/' });
  vi.stubGlobal('OffscreenCanvas', class {});
  vi.stubGlobal('Worker', class {
    postMessage(message: Record<string, unknown>): void { posted.push(message); }
    addEventListener(): void {}
    removeEventListener(): void {}
    terminate(): void {}
  });
  const loading = DocxDocument.load(new ArrayBuffer(8), { mode: 'worker', regionalFormat: 'FR-fr' }).catch(() => undefined);
  await vi.waitFor(() => expect(posted.some(message => message.type === 'parse')).toBe(true));
  expect(posted.find(message => message.type === 'parse')).toMatchObject({ regionalFormat: 'fr-FR' });
  void loading;
});
