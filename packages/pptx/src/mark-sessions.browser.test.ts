import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { chromium, type Browser, type Page } from '@playwright/test';
import { createServer, type ViteDevServer } from 'vite';
import { existsSync } from 'node:fs';
import { deck, para, run } from './test-support/synthetic-deck.js';

const HEBREW = 'אבג';
const plain = (text: string, pPr = '') => para(run(text), `<a:pPr${pPr}><a:buNone/></a:pPr>`);

const box = (id: number, xfrm: string, paragraphs: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${xfrm}</a:xfrm>`
  + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;

function specimen(): number[] {
  const table = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
    + '<p:xfrm><a:off x="457200" y="4000000"/><a:ext cx="6000000" cy="500000"/></p:xfrm><a:graphic>'
    + '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>'
    + '<a:gridCol w="3000000"/><a:gridCol w="3000000"/></a:tblGrid><a:tr h="500000">'
    + ['first cell', 'second cell'].map((text) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${plain(text)}</a:txBody><a:tcPr/></a:tc>`).join('')
    + '</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
  return [...deck([
    box(2, '><a:off x="457200" y="457200"/><a:ext cx="3200400" cy="2743200"/>', plain('First paragraph that wraps in its box') + plain(`${HEBREW} abc ${HEBREW}`, ' rtl="1"')) + table,
    box(2, ' rot="1800000"><a:off x="4572000" y="5000000"/><a:ext cx="3000000" cy="800000"/>', plain('Turned text')),
  ])];
}

type Viewers = typeof import('./viewer') & typeof import('./scroll-viewer');

describe.skipIf(!existsSync(chromium.executablePath()))('marks in a browser', () => {
  let server: ViteDevServer;
  let browser: Browser;
  let page: Page;

  beforeAll(async () => {
    server = await createServer({
      root: new URL('..', import.meta.url).pathname, configFile: new URL('../vite.config.ts', import.meta.url).pathname,
      server: { host: '127.0.0.1', port: 0 }, logLevel: 'error',
    });
    await server.listen();
    const address = server.httpServer?.address();
    browser = await chromium.launch();
    page = await browser.newPage({ viewport: { width: 800, height: 600 } });
    await page.addInitScript(() => { (window as unknown as { __OOXML_MODEL_SOURCES__: boolean }).__OOXML_MODEL_SOURCES__ = true; });
    await page.route('**/marks.html', (route) => route.fulfill({
      contentType: 'text/html', body: '<!doctype html><body style="margin:0"><div id="host" style="width:600px;height:400px"></div></body>',
    }));
    await page.goto(`http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}/marks.html`);
    await page.addScriptTag({ type: 'module', content: `
      import { PptxViewer } from '/src/viewer.ts';
      import { PptxScrollViewer } from '/src/scroll-viewer.ts';
      window.marksTest = { PptxViewer, PptxScrollViewer };
    ` });
    await page.waitForFunction(() => 'marksTest' in window, undefined, { timeout: 60_000 });
  }, 90_000);
  afterAll(async () => { await browser?.close(); await server?.close(); });

  it.each(['PptxViewer', 'PptxScrollViewer'] as const)('marks in %s what is selected, alike in both modes', async (name) => {
    const modes = [];
    for (const mode of ['main', 'worker'] as const) {
      modes.push(await page.evaluate(async ({ name, mode, bytes }) => {
        const api = (window as unknown as { marksTest: Viewers }).marksTest;
        const host = document.getElementById('host') as HTMLDivElement;
        host.replaceChildren();
        const findHighlightColors = { match: 'rgb(1, 2, 3)', active: 'rgb(4, 5, 6)' };
        const options = { mode, findHighlightColors, enableTextSelection: true, width: 600 };
        const canvas = document.createElement('canvas');
        if (name === 'PptxViewer') host.append(canvas);
        const viewer = name === 'PptxViewer' ? new api.PptxViewer(canvas, options) : new api.PptxScrollViewer(host, options);
        await viewer.load(new Uint8Array(bytes).buffer);
        type Rect = [number, number, number, number];
        const list = (rects: Iterable<DOMRect>) => [...rects].map(({ x, y, width, height }) => [x, y, width, height].map(Math.round) as Rect);
        const session = viewer.createMarkSession();
        const spans = () => [...host.querySelectorAll<HTMLElement>('[data-ooxml-selection-run]')];
        for (let i = 0; i < 200 && spans().length === 0; i++) await new Promise((resolve) => setTimeout(resolve, 20));

        /** What is selected from `start` in the run `from` to `end` in the run `to`, and what its places mark. */
        const roundTrip = async (from: string, start: number, to: string, end: number) => {
          const text = (part: string) => spans().find((span) => span.textContent!.includes(part))!.firstChild!;
          const range = document.createRange();
          range.setStart(text(from), start);
          range.setEnd(text(to), end);
          const selection = getSelection()!;
          selection.removeAllRanges();
          selection.addRange(range);
          const context = viewer.getSelectionContext();
          if (context?.kind !== 'text') throw new Error('No text is selected');
          const { places } = context;
          const selected = spans().flatMap((span) => {
            if (!range.intersectsNode(span.firstChild!)) return [];
            const part = document.createRange();
            part.selectNodeContents(span);
            if (span.firstChild === range.startContainer) part.setStart(span.firstChild!, start);
            if (span.firstChild === range.endContainer) part.setEnd(span.firstChild!, end);
            return part.toString() === '' ? [] : list([part.getBoundingClientRect()]);
          });
          selection.removeAllRanges();
          const shown = await session.show(places);
          return { places, selected, shown: shown.map(({ status }) => status), marked: places.flatMap((_, index) => list(session.getClientRects(index))) };
        };
        const words = await roundTrip('First', 6, 'First', 9);
        const wrapped = await roundTrip('First', 2, 'wraps', 3);
        const hebrew = [await roundTrip('אבג', 0, 'אבג', 1), await roundTrip('אבג', 1, 'אבג', 3)];
        const cells = await roundTrip('first cell', 6, 'second cell', 6);

        const painted = () => [...host.querySelectorAll('div')]
          .filter((box) => Object.values(findHighlightColors).includes(box.style.background));
        const results = await session.show([
          { slideId: 256, shapeId: '2', quote: { text: 'First' } },
          { slideId: 256, shapeId: '2', quote: { text: 'אבג abc' } },
          { place: { slideId: 256, shapeId: '9', cell: { row: 0, column: 1 } }, color: null },
          { slideId: 257, shapeId: '2', quote: { text: 'Turned' } },
        ]);
        const before = {
          off: [0, 1].map((index) => {
            const slide = (host.querySelector('canvas') as HTMLCanvasElement).getBoundingClientRect();
            const rects = session.getClientRects(index);
            return Math.max(...results[index].boxes!.flatMap((box, at) => [
              slide.x + box.x * slide.width - rects[at].x, slide.y + box.y * slide.height - rects[at].y,
              box.width * slide.width - rects[at].width, box.height * slide.height - rects[at].height]).map(Math.abs));
          }),
          turned: results[3].boxes!,
          statuses: results.map(({ status, location }) => [status, location?.slide]),
          marks: [0, 1, 2].map((index) => list(session.getClientRects(index))),
          painted: list(painted().map((box) => box.getBoundingClientRect())),
        };
        // Before the slide is rendered at the new zoom, as in onScaleChange.
        const share = () => {
          const slide = painted()[0].parentElement!.parentElement!.getBoundingClientRect();
          const [mark] = session.getClientRects(0);
          return [(mark.x - slide.x) / slide.width, (mark.y - slide.y) / slide.height, mark.width / slide.width]
            .map((value) => Math.round(value * 100));
        };
        const zoom = [share()];
        if (viewer instanceof api.PptxScrollViewer) {
          viewer.setScale(viewer.getScale() * 2);
          zoom.push(share());
          await new Promise((resolve) => setTimeout(resolve, 300));
          zoom.push(share());
        }
        await session.reveal(3);
        for (let i = 0; i < 100 && !painted().some((box) => box.style.background === findHighlightColors.active); i++) {
          await new Promise((resolve) => setTimeout(resolve, 20));
        }
        const revealed = list(session.getClientRects(3));
        const [turned] = before.turned;
        const canvases = [...host.querySelectorAll('canvas')].map((element) => element.getBoundingClientRect());
        const turnedOff = Math.min(...canvases.map((slide) => {
          const [rect] = session.getClientRects(3);
          return Math.max(...[slide.x + turned.x * slide.width - rect.x, slide.y + turned.y * slide.height - rect.y,
            turned.width * slide.width - rect.width, turned.height * slide.height - rect.height].map(Math.abs));
        }));
        const area = host.getBoundingClientRect();
        const inView = revealed.every(([x, y, w, h]) => y + h / 2 >= area.top && y + h / 2 < area.bottom
          && x + w / 2 >= area.left && x + w / 2 < area.right);
        const matches = (await viewer.findText('cell')).map(({ place }) => place);
        viewer.destroy();
        return { words, wrapped, cells, hebrew, ...before, zoom, revealed, turnedOff, inView, matches };
      }, { name, mode, bytes: specimen() }));
    }
    const [main, worker] = modes;
    expect(main.words.places).toEqual([{ slideId: 256, shapeId: '2',
      quote: { text: 'par', occurrence: 0, before: 'First ', after: expect.stringContaining('agraph that wraps in') } }]);
    expect(main.wrapped.places).toHaveLength(1);
    expect(main.cells.places).toMatchObject([
      { shapeId: '9', cell: { row: 0, column: 0 }, quote: { text: 'cell' } },
      { shapeId: '9', cell: { row: 0, column: 1 }, quote: { text: 'second' } },
    ]);
    for (const { selected, marked, shown } of [main.words, main.wrapped, main.cells, ...main.hebrew]) {
      expect(shown.every((status) => status === 'shown')).toBe(true);
      expect(marked).toHaveLength(selected.length);
      for (const [index, [x, , width]] of marked.entries()) {
        expect(Math.abs(x - selected[index][0])).toBeLessThanOrEqual(1);
        expect(Math.abs(width - selected[index][2])).toBeLessThanOrEqual(1);
      }
    }
    expect(main.wrapped.marked.length).toBeGreaterThan(1);
    expect(main.statuses).toEqual([['shown', 0], ['shown', 0], ['shown', 0], ['shown', 1]]);
    for (const index of [0, 1]) for (const rect of main.marks[index]) expect(main.painted).toContainEqual(rect);
    expect(main.painted).not.toContainEqual(main.marks[2][0]);
    for (const share of main.zoom) for (const [index, value] of share.entries()) {
      expect(Math.abs(value - main.zoom[0][index])).toBeLessThanOrEqual(1);
    }
    expect(Math.max(...main.off, main.turnedOff)).toBeLessThan(0.5);
    expect(main.revealed).toHaveLength(1);
    expect(main.inView).toBe(true);
    expect(main.matches).toHaveLength(2);
    expect(worker).toEqual(main);
  }, 60_000);

  it.each(['PptxViewer', 'PptxScrollViewer'] as const)('keeps marks and matches of %s on their words when a zoom wraps the text otherwise', async (name) => {
    const words = 'the quick brown fox jumps over the lazy dog and the fox runs off'.split(' ');
    const boxes = Array.from({ length: 12 }, (_, index) => box(index + 2,
      `><a:off x="${(index % 6) * 1480000 + 50000}" y="${Math.floor(index / 6) * 3300000 + 50000}"/><a:ext cx="${1100000 + index * 27000}" cy="3000000"/>`,
      plain(words.join(' ')).replace('sz="2400"', 'sz="900"'))).join('');
    for (const mode of ['main', 'worker'] as const) {
      const result = await page.evaluate(async ({ name, mode, bytes, words }) => {
        const api = (window as unknown as { marksTest: Viewers }).marksTest;
        const host = document.getElementById('host') as HTMLDivElement;
        host.replaceChildren();
        const options = { mode, width: 600 };
        const canvas = document.createElement('canvas');
        if (name === 'PptxViewer') host.append(canvas);
        const viewer = name === 'PptxViewer' ? new api.PptxViewer(canvas, options) : new api.PptxScrollViewer(host, options);
        await viewer.load(new Uint8Array(bytes).buffer);
        const session = viewer.createMarkSession();
        const marks = Array.from({ length: 12 }, (_, index) => words.slice(0, 9).map((text) =>
          ({ slideIndex: 0, shapeId: `${index + 2}`, quote: { text, occurrence: 0 } }))).flat();
        await session.show(marks);
        const { _find: find } = viewer as unknown as { _find: import('./find').PptxFindController };
        const marked = (): string[] => find.slideHighlights(0).map(({ slices }) =>
          slices.map(({ runIndex, start, end }) => find.slideRuns(0)![runIndex].text.slice(start, end)).join(''));
        const wait = async (ready: () => boolean) => {
          for (let i = 0; i < 200 && !ready(); i++) await new Promise((resolve) => setTimeout(resolve, 20));
        };
        const division = () => JSON.stringify(find.slideRuns(0)?.map(({ text }) => text));
        const wanted = marks.map(({ quote }) => quote.text).join();
        const out = { first: marked().join() === wanted, divided: 0, wrong: [] as string[], matches: [] as unknown[] };
        await viewer.findText('fox');
        await viewer.findNext();
        const active = await viewer.findNext();
        for (const scale of [0.5, 1, 0.7]) {
          const before = find.slideRuns(0);
          const old = division();
          await viewer.setScale(viewer.getScale() * scale);
          await wait(() => find.slideRuns(0) !== before);
          if (division() !== old) out.divided++;
          // At no time other words.
          for (let i = 0; i < 20 || (i < 200 && marked().length !== marks.length + 24); i++) {
            out.wrong.push(...marked().filter((text) => !words.includes(text)));
            await new Promise((resolve) => setTimeout(resolve, 10));
          }
          if (marked().slice(0, marks.length).join() !== wanted) out.wrong.push('marks');
          const [next, back] = [await viewer.findNext(), await viewer.findPrev()];
          out.matches.push([next?.text, next?.place?.quote?.text, back?.matchIndex === active?.matchIndex
            && JSON.stringify(back?.place) === JSON.stringify(active?.place)]);
        }
        viewer.destroy();
        return out;
      }, { name, mode, bytes: [...deck([boxes])], words });
      expect(result.divided).toBeGreaterThan(0);
      expect(result).toMatchObject({ first: true, wrong: [], matches: Array.from({ length: 3 }, () => ['fox', 'fox', true]) });
    }
  }, 60_000);
});
