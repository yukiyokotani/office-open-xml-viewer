import { createHash } from 'node:crypto';
import { test, expect } from '@playwright/test';
import { manyChartsXlsxBytes } from '../../../../tests/fixtures/many-charts-xlsx.mjs';

// #2138 benchmark: a sheet of many charts drawing from one large data sheet.
// Opt-in (XLSX_MANY_CHARTS_BENCH=1) because it measures time, which is not a
// pass/fail property of the renderer. It prints, per mode, the sheet-switch
// time (goToSheet() until the next animation frame after it resolves), the
// main-thread JS heap after GC, and a hash of the painted canvas at several
// scroll positions so two renderers can be compared frame for frame.
test.skip(process.env.XLSX_MANY_CHARTS_BENCH !== '1', 'set XLSX_MANY_CHARTS_BENCH=1 to run');

const RUNS = Number(process.env.XLSX_MANY_CHARTS_RUNS ?? 5);

for (const mode of ['main', 'worker'] as const) {
  test(`many-charts sheet switch (${mode})`, async ({ page }) => {
    test.setTimeout(600_000);
    const bytes = manyChartsXlsxBytes(JSON.parse(process.env.XLSX_MANY_CHARTS_OPTIONS ?? '{}'));
    await page.route('**/generated/many-charts.xlsx', (route) => route.fulfill({
      status: 200, contentType: 'application/octet-stream', body: Buffer.from(bytes),
    }));
    await page.route('**/many-charts-probe.html', (route) => route.fulfill({
      contentType: 'text/html',
      body: '<html><body style="margin:0"><div id="host" style="width:1200px;height:700px"></div></body></html>',
    }));
    const cdp = await page.context().newCDPSession(page);
    await cdp.send('Performance.enable');
    const heapAfterGc = async (): Promise<number> => {
      await cdp.send('HeapProfiler.collectGarbage');
      const { metrics } = await cdp.send('Performance.getMetrics');
      return metrics.find((metric) => metric.name === 'JSHeapUsedSize')?.value ?? 0;
    };
    const switches: number[] = [];
    let frames: string[] = [];
    let heapAfterSwitch = 0;
    let heapAfterScroll = 0;
    for (let run = 0; run < RUNS; run++) {
      await page.goto('/many-charts-probe.html');
      await page.evaluate(async (mode) => {
        await import('/@vite/env');
        const { XlsxViewer } = await import('/src/index.ts');
        const host = document.getElementById('host') as HTMLDivElement;
        const viewer = new XlsxViewer(host, { mode });
        (window as unknown as { viewer: unknown }).viewer = viewer;
        await viewer.load('/generated/many-charts.xlsx');
      }, mode);
      const elapsed = await page.evaluate(async () => {
        const viewer = (window as unknown as { viewer: { goToSheet(i: number): Promise<void> } }).viewer;
        const start = performance.now();
        await viewer.goToSheet(1);
        await new Promise(requestAnimationFrame);
        return performance.now() - start;
      });
      switches.push(elapsed);
      if (run === RUNS - 1) {
        heapAfterSwitch = await heapAfterGc();
        frames = await page.evaluate(async () => {
          const viewer = (window as unknown as {
            viewer: {
              setViewportOffset(offset: { x: number; y: number }): Promise<void>;
              canvasElement: HTMLCanvasElement;
            };
          }).viewer;
          const out: string[] = [];
          for (const y of [0, 1200, 4000, 9000, 20000, 0]) {
            await viewer.setViewportOffset({ x: 0, y });
            await new Promise(requestAnimationFrame);
            await new Promise(requestAnimationFrame);
            out.push(viewer.canvasElement.toDataURL('image/png'));
          }
          return out;
        });
        heapAfterScroll = await heapAfterGc();
      }
    }
    const hashes = frames.map((url) => createHash('sha256').update(url).digest('hex').slice(0, 16));
    const sorted = [...switches].sort((a, b) => a - b);
    console.log(JSON.stringify({
      mode,
      switchMs: switches.map((ms) => Math.round(ms)),
      medianMs: Math.round(sorted[Math.floor(sorted.length / 2)]),
      heapAfterSwitchMB: Math.round(heapAfterSwitch / 1e5) / 10,
      heapAfterScrollMB: Math.round(heapAfterScroll / 1e5) / 10,
      frameHashes: hashes,
    }));
    expect(frames.length).toBe(6);
  });
}
