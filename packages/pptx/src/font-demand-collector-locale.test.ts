import { afterEach, expect, it, vi } from 'vitest';

afterEach(() => {
  vi.resetModules();
  vi.doUnmock('@silurus/ooxml-core/internal/worker-sidecar');
});

it('demands the request locale\'s group separator from an isolated sidecar graph', async () => {
  vi.resetModules();
  const sidecar = await import('./internal/font-demand-sidecar.js');
  vi.resetModules();
  vi.doMock('@silurus/ooxml-core/internal/worker-sidecar', () => ({ importWorkerSidecar: async () => sidecar }));
  const { importFontDemandCollector } = await import('./font-demand-collector.js');
  const slide = { index: 0, slideNumber: 1, background: null, elements: [{ type: 'chart', chart: { chartType: 'bar', series: [] } }] } as never;

  const collector = await importFontDemandCollector('https://example.test/font-demand.mjs', 'fr-FR');
  const demand = collector(slide, new Set(), 100000);
  expect(demand).not.toBe('all');
  expect(demand).toContain(0x202f);

  const english = (await importFontDemandCollector('https://example.test/font-demand.mjs', 'en-US'))(slide, new Set(), 100000);
  expect(english).not.toContain(0x202f);
});
