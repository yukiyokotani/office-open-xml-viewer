import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { chromium, type Browser, type Page } from '@playwright/test';
import { build } from 'vite';
import { existsSync } from 'node:fs';

// Exercise the production chart adapter with real stroke/blur rasterization.
describe.skipIf(!existsSync(chromium.executablePath()))('chart effect coverage pixels', () => {
  let browser: Browser;
  let page: Page;
  beforeAll(async () => {
    const root = new URL('../', import.meta.url).pathname;
    const entry = '/__coverage-test.ts';
    const result = await build({
      configFile: false, logLevel: 'error',
      plugins: [{ name: 'coverage-test', resolveId: id => id === entry ? id : null,
        load: id => id === entry ? [
          `export { renderChart } from ${JSON.stringify(`${root}chart/renderer.ts`)};`,
          `export * from ${JSON.stringify(`${root}chart/style-effects.ts`)};`,
          `export { applySoftEdge } from ${JSON.stringify(`${root}shape/effects.ts`)};`,
        ].join('\n') : null }],
      build: { write: false, minify: false,
        lib: { entry, formats: ['iife'], name: 'coverageTest' } },
    });
    const outputs = Array.isArray(result) ? result : [result];
    const chunk = outputs.flatMap(output => 'output' in output ? output.output : [])
      .find(output => output.type === 'chunk');
    if (!chunk || chunk.type !== 'chunk') throw new Error('Chart bundle missing');
    browser = await chromium.launch({ channel: 'chromium' });
    page = await browser.newPage();
    await page.setContent('<!doctype html><canvas width="400" height="400"></canvas>');
    await page.addScriptTag({ content: chunk.code });
  }, 60_000);
  afterAll(async () => { await browser?.close(); });

  it('preserves a single-slice pie with a 20pt outline and 10pt soft edge', async () => {
    const pixels = await page.evaluate(() => {
      const api = (globalThis as unknown as { coverageTest: typeof import('./renderer') }).coverageTest;
      const canvas = document.querySelector('canvas') as HTMLCanvasElement;
      const ctx = canvas.getContext('2d') as CanvasRenderingContext2D;
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, 400, 400);
      api.renderChart(ctx, {
        chartType: 'pie', title: null, categories: ['A'],
        series: [{ name: 'S', values: [1], color: 'FF0000',
          chartexStyle: { lineColors: ['FF0000'], lineWidthEmu: 20 * 12700,
            softEdges: [{ radius: 10 * 12700 }], effectAuthored: true } }],
        showLegend: false, showDataLabels: false,
      } as import('../types/chart').ChartModel, { x: 0, y: 0, w: 400, h: 400 }, 1);
      return [...ctx.getImageData(0, 200, 20, 1).data];
    });
    // The outline covers x = 1 to 21, half of it outside the circle, and the edge
    // feathers inward from the outline's own rim: gone at the rim, half there 0.9
    // of the radius inside it, whole at the inner side. A geometry-only coverage
    // raster leaves everything up to x = 11 nearly white.
    const green = pixels.filter((_, i) => i % 4 === 1);
    expect(pixels.filter((_, i) => i % 4 === 0).every(red => red === 255)).toBe(true);
    expect(green[2]).toBeGreaterThan(245);
    expect(green[8]).toBeGreaterThan(127);
    expect(green[11]).toBeLessThan(127);
    expect(green[19]).toBeLessThanOrEqual(2);
    for (let x = 2; x < 20; x++) expect(green[x]).toBeLessThanOrEqual(green[x - 1]);
  });

  it('retains miter joins and square caps through softEdge', async () => {
    const missing = await page.evaluate(() => {
      const api = (globalThis as unknown as { coverageTest:
        typeof import('./style-effects') & typeof import('../shape/effects') }).coverageTest;
      const make = () => {
        const canvas = document.createElement('canvas');
        canvas.width = canvas.height = 400;
        return canvas.getContext('2d') as CanvasRenderingContext2D;
      };
      const actual = make(), reference = make();
      // The feather is as deep as its radius, so the line is thicker than that and
      // the box holds half its width; the miter tip still lies 6 px beyond it.
      const bbox = { x: 95.25, y: 95.25, w: 110, h: 110 };
      const softEdge = { radius: 4.2 * 12700 };
      const paint = (ctx: import('../canvas/aux-canvas').AuxContext) => {
        ctx.setTransform({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 });
        ctx.strokeStyle = '#ff0000';
        ctx.lineWidth = 10;
        ctx.lineCap = 'square';
        ctx.lineJoin = 'miter';
        ctx.beginPath();
        ctx.moveTo(100.25, 200.25);
        ctx.lineTo(150.25, 100.25);
        ctx.lineTo(200.25, 200.25);
        ctx.stroke();
      };
      api.withChartEffectBudget(actual, () => api.paintChartStyleEffects(
        actual, { effectAuthored: true, softEdges: [softEdge] }, undefined, 0, bbox, 1, paint,
      ));
      // The old adapter let the effect consumer rasterize the entire body
      // directly. This independent reference uses the same public primitive,
      // with an opaque vector silhouette authored from the stroked path.
      api.applySoftEdge(reference, paint, bbox, softEdge, 1 / 12700, 400, 400, paint);
      const a = actual.getImageData(0, 0, 400, 400).data;
      const b = reference.getImageData(0, 0, 400, 400).data;
      // Inspect cap/miter interiors outside the geometry's box.
      return [[150, 97], [99, 202], [201, 202]].filter(([x, y]) => {
        const p = (y * 400 + x) * 4;
        if (b[p + 3] <= 20) throw new Error('Reference probe missed the painted outline');
        return a[p + 3] < b[p + 3] - 5;
      }).length;
    });
    expect(missing).toBe(0);
  });

  it('casts the inner shadow from the fill and paints the outline over it', async () => {
    const [plain, thin, thick, line] = await page.evaluate(() => {
      const api = (globalThis as unknown as { coverageTest: typeof import('./style-effects') }).coverageTest;
      const innerShadow = { color: '000000', alpha: 0.5, blur: 10 * 12700, dist: 5 * 12700, dir: 45 };
      return [[0, true], [2, true], [12, true], [12, false]].map(([lineWidth, filled]) => {
        const canvas = document.createElement('canvas');
        canvas.width = canvas.height = 200;
        const ctx = canvas.getContext('2d') as CanvasRenderingContext2D;
        api.withChartEffectBudget(ctx, () => api.paintChartStyleEffects(
          ctx, { effectAuthored: true, innerShadows: [innerShadow] }, undefined, 0,
          { x: 50, y: 50, w: 100, h: 100 }, 1, (target) => {
            target.beginPath();
            target.rect(50, 50, 100, 100);
            target.fillStyle = '#ffffff';
            if (filled) target.fill();
            target.strokeStyle = '#ff0000';
            target.lineWidth = lineWidth as number;
            if (lineWidth) target.stroke();
          },
        ));
        // From the centre of the box through its right edge and outline.
        const row = ctx.getImageData(100, 100, 60, 1).data;
        return Array.from({ length: 60 }, (_, x) => [...row.slice(x * 4, x * 4 + 4)]);
      });
    });
    // The fill is shaded towards its edge, alike under every outline.
    expect(plain[0][0]).toBe(255);
    expect(plain[48][0]).toBeLessThan(190);
    expect(thin.slice(0, 49)).toEqual(plain.slice(0, 49));
    expect(thick.slice(0, 44)).toEqual(plain.slice(0, 44));
    // No outline is, with a fill or without one.
    for (const row of [thick, line])
      expect(row.slice(44, 56)).toEqual(Array.from({ length: 12 }, () => [255, 0, 0, 255]));
  });
});
