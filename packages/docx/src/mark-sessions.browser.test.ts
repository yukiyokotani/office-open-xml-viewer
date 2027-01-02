import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { chromium, type Browser, type Page } from '@playwright/test';
import { createServer, type ViteDevServer } from 'vite';
import { existsSync } from 'node:fs';
import { storeZip } from './conformance/generate.js';

const encode = (text: string) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${text}`);
const para = (id: string, text: string, pPr = '') => `<w:p w14:paraId="${id}"><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

function specimen(): number[] {
  const pkg = 'http://schemas.openxmlformats.org/package/2006';
  const body = para('00000001', 'First paragraph with a word') + para('00000002', 'Second page here', '<w:pageBreakBefore/>');
  return [...storeZip(new Map([
    ['[Content_Types].xml', encode(`<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', encode(`<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" `
      + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', encode('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      + `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr><w:pgSz w:w="6000" w:h="6000"/>`
      + '<w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>')],
  ]))];
}

type Viewers = typeof import('./viewer') & typeof import('./scroll-viewer');

describe.skipIf(!existsSync(chromium.executablePath()))('marks in a browser', () => {
  let server: ViteDevServer;
  let browser: Browser;
  let page: Page;

  beforeAll(async () => {
    server = await createServer({
      configFile: new URL('../vite.config.ts', import.meta.url).pathname,
      server: { host: '127.0.0.1', port: 0 }, logLevel: 'error',
    });
    await server.listen();
    const address = server.httpServer?.address();
    browser = await chromium.launch();
    page = await browser.newPage({ viewport: { width: 800, height: 500 } });
    await page.addInitScript(() => { (window as unknown as { __OOXML_MODEL_SOURCES__: boolean }).__OOXML_MODEL_SOURCES__ = true; });
    await page.route('**/marks.html', (route) => route.fulfill({
      contentType: 'text/html', body: '<!doctype html><body style="margin:0"><div id="host" style="width:600px;height:400px"></div></body>',
    }));
    await page.goto(`http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}/marks.html`);
    await page.addScriptTag({ type: 'module', content: `
      import { DocxViewer } from '/src/viewer.ts';
      import { DocxScrollViewer } from '/src/scroll-viewer.ts';
      window.marksTest = { DocxViewer, DocxScrollViewer };
    ` });
    await page.waitForFunction(() => 'marksTest' in window, undefined, { timeout: 60_000 });
  }, 90_000);
  afterAll(async () => { await browser?.close(); await server?.close(); });

  it.each(['DocxViewer', 'DocxScrollViewer'] as const)('measures the marks of %s where it paints them, alike in both modes', async (name) => {
    const modes = [];
    for (const mode of ['main', 'worker'] as const) {
      modes.push(await page.evaluate(async ({ name, mode, bytes }) => {
        const api = (window as unknown as { marksTest: Viewers }).marksTest;
        const host = document.getElementById('host') as HTMLDivElement;
        host.replaceChildren();
        const findHighlightColors = { match: 'rgb(1, 2, 3)', active: 'rgb(4, 5, 6)' };
        const canvas = document.createElement('canvas');
        if (name === 'DocxViewer') host.append(canvas);
        const viewer = name === 'DocxViewer' ? new api.DocxViewer(canvas, { mode, findHighlightColors })
          : new api.DocxScrollViewer(host, { mode, findHighlightColors });
        await viewer.load(new Uint8Array(bytes).buffer);
        const painted = () => [...host.querySelectorAll('div')]
          .filter((box) => Object.values(findHighlightColors).includes(box.style.background));
        const list = (rects: DOMRect[]) => rects.map(({ x, y, width, height }) => [x, y, width, height].map(Math.round));
        const session = viewer.createMarkSession();
        const results = await session.show([
          { paragraphId: '00000001', quote: { text: 'word' } },
          { place: { paragraphId: '00000001', quote: { text: 'First' } }, color: null },
          { paragraphId: '00000002', quote: { text: 'Second' } },
        ]);
        const before = {
          // The boxes of the first page against what is drawn, in pixels.
          off: [0, 1].map((index) => {
            const page = (host.querySelector('canvas') as HTMLCanvasElement).getBoundingClientRect();
            const [box] = results[index].boxes!;
            const [rect] = session.getClientRects(index);
            return Math.max(...[page.x + box.x * page.width - rect.x, page.y + box.y * page.height - rect.y,
              box.width * page.width - rect.width, box.height * page.height - rect.height].map(Math.abs));
          }),
          boxes: results.map(({ boxes }) => boxes),
          statuses: results.map(({ status, location }) => [status, location?.page]),
          painted: list(painted().map((box) => box.getBoundingClientRect())),
          marks: [0, 1].map((index) => list(session.getClientRects(index))),
          drawn: painted().length,
        };
        // Before the page is rendered at the new zoom, as in onScaleChange.
        const share = () => {
          const page = (painted()[0].closest('div[style*=\"100%\"]') ?? host).getBoundingClientRect();
          const [mark] = session.getClientRects(0);
          return [(mark.x - page.x) / page.width, mark.width / page.width].map((value) => Math.round(value * 100));
        };
        const zoom = [share()];
        if (viewer instanceof api.DocxScrollViewer) {
          viewer.setScale(viewer.getScale() * 2);
          zoom.push(share());
          viewer.setScale(viewer.getScale() / 2);
        }
        await session.reveal(2);
        const after = async () => {
          for (let i = 0; i < 100 && !painted().some((box) => box.style.background === findHighlightColors.active); i++) {
            await new Promise((resolve) => setTimeout(resolve, 20));
          }
          return list(session.getClientRects(2));
        };
        const revealed = await after();
        // While the marks are looked up again in a new layout.
        (viewer as unknown as { _find: { invalidate(): void } })._find.invalidate();
        const kept = list(session.getClientRects(2));
        const area = host.getBoundingClientRect();
        viewer.destroy();
        return { ...before, zoom, revealed, kept, inView: revealed.every(([, y]) => y >= area.top && y < area.bottom) };
      }, { name, mode, bytes: specimen() }));
    }
    const [main, worker] = modes;
    expect(main.statuses).toEqual([['shown', 0], ['shown', 0], ['shown', 1]]);
    expect(main.marks[0]).toHaveLength(1);
    expect(main.marks[1]).toHaveLength(1);
    expect(main.marks[0][0][0]).toBeGreaterThan(main.marks[1][0][0]);
    expect(main.painted).toContainEqual(main.marks[0][0]);
    expect(main.painted).not.toContainEqual(main.marks[1][0]);
    expect(main.drawn).toBe(main.painted.length);
    expect(Math.max(...main.off)).toBeLessThan(0.5);
    expect(main.boxes[2]).toMatchObject([{ index: 1 }]);
    expect(main.zoom.at(-1)).toEqual(main.zoom[0]);
    expect(main.revealed).toHaveLength(1);
    expect(main.kept).toEqual(main.revealed);
    expect(main.inView).toBe(true);
    expect(worker).toEqual(main);
  }, 60_000);
});
