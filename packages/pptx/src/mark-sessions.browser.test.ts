import { afterAll, beforeAll, describe, expect, it, onTestFinished } from 'vitest';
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

/** Makes text wrap at other words at another size, whatever the host's fonts:
 * a letter's width does not grow in proportion to its size. */
const unevenWidths = `
  for (const { prototype } of [globalThis.CanvasRenderingContext2D, globalThis.OffscreenCanvasRenderingContext2D].filter(Boolean)) {
    const measure = prototype.measureText;
    prototype.measureText = function (text) {
      const metrics = measure.call(this, text);
      Object.defineProperty(metrics, 'width', { value: metrics.width + text.length });
      return metrics;
    };
  }`;

type Viewers = typeof import('./viewer') & typeof import('./scroll-viewer');

describe.skipIf(!existsSync(chromium.executablePath()))('marks in a browser', () => {
  let server: ViteDevServer;
  let browser: Browser;
  let page: Page;
  let url: string;

  const open = async (): Promise<Page> => {
    const page = await browser.newPage({ viewport: { width: 800, height: 600 } });
    await page.addInitScript(() => { (window as unknown as { __OOXML_MODEL_SOURCES__: boolean }).__OOXML_MODEL_SOURCES__ = true; });
    await page.route('**/marks.html', (route) => route.fulfill({
      contentType: 'text/html', body: '<!doctype html><body style="margin:0"><div id="host" style="width:600px;height:400px"></div></body>',
    }));
    await page.goto(`${url}/marks.html`);
    await page.addScriptTag({ type: 'module', content: `
      import { PptxViewer } from '/src/viewer.ts';
      import { PptxScrollViewer } from '/src/scroll-viewer.ts';
      window.marksTest = { PptxViewer, PptxScrollViewer };
    ` });
    await page.waitForFunction(() => 'marksTest' in window, undefined, { timeout: 60_000 });
    return page;
  };

  beforeAll(async () => {
    server = await createServer({
      root: new URL('..', import.meta.url).pathname, configFile: new URL('../vite.config.ts', import.meta.url).pathname,
      server: { host: '127.0.0.1', port: 0 }, logLevel: 'error',
    });
    await server.listen();
    const address = server.httpServer?.address();
    url = `http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}`;
    browser = await chromium.launch();
    page = await open();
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

  it('marks parts of text of both directions where a browser sets them', async () => {
    const lines: [text: string, rtl: boolean, parts: string[]][] = [
      ['\u05e9\u05dc\u05d5\u05dd \u05e2\u05d5\u05dc\u05dd Microsoft Office tools 2024 \u05d8\u05d5\u05d1', true,
        ['\u05e9', '\u05d5\u05dd', '\u05e2\u05d5\u05dc', 'Microsoft', 'tools', '2024', 'ols 20', '\u05d8', '\u05d5\u05d1', '\u05dc\u05dd Micro']],
      ['\u05de\u05d7\u05d9\u05e8 1,234.56 (\u05d1\u05e2\u05e8\u05da) 7-8!', true, ['1,234', '234.56', '(', '\u05d1\u05e2', ')', '7-8', '!']],
      ['\u0645\u0631\u062d\u0628\u0627 \u0627\u0644\u0639\u0627\u0644\u0645 Word 2024', true, ['\u0645\u0631', '\u0645\u0631\u062d\u0628\u0627', '\u0627\u0644\u0639\u0627\u0644\u0645', 'Word', '2024']],
      ['say \u05e9\u05dc\u05d5\u05dd \u05e2\u05d5\u05dc\u05dd one 12 \u05d8\u05d5\u05d1 end', false, ['say', '\u05e9\u05dc', '\u05dd \u05e2', 'one', '12', '\u05d5\u05d1', 'end']],
    ];
    const bytes = [...deck([lines.map(([text, rtl], index) => box(index + 2,
      `><a:off x="100000" y="${100000 + index * 1000000}"/><a:ext cx="8900000" cy="800000"/>`, plain(text, rtl ? ' algn="r" rtl="1"' : ''))).join('')])];
    for (const mode of ['main', 'worker'] as const) {
      const results = await page.evaluate(async ({ mode, bytes, lines }) => {
        const api = (window as unknown as { marksTest: Viewers }).marksTest;
        const host = document.getElementById('host') as HTMLDivElement;
        host.replaceChildren();
        const canvas = document.createElement('canvas');
        host.append(canvas);
        const viewer = new api.PptxViewer(canvas, { mode, width: 960 });
        await viewer.load(new Uint8Array(bytes).buffer);
        const session = viewer.createMarkSession();
        const { _find: find } = viewer as unknown as { _find: import('./find').PptxFindController };
        const out: { part: string; status: string; off: number }[] = [];
        for (const [index, [text, , parts]] of lines.entries()) {
          const shown = await session.show(parts.map((part) => ({ slideIndex: 0, shapeId: `${index + 2}`, quote: { text: part, occurrence: 0 } })));
          const runs = find.slideRuns(0)!.filter(({ shapeId }) => shapeId === `${index + 2}`);
          const left = canvas.getBoundingClientRect().x;
          // Each run as the browser sets it, in the run's own font, where the run is.
          const line = document.createElement('div');
          line.style.cssText = 'position:absolute;top:0;left:0';
          document.body.append(line);
          const placed = runs as import('./render/context').InternalTextRunInfo[];
          let offset = 0;
          const set = [...placed].sort((one, other) => (one.__order ?? 0) - (other.__order ?? 0)).map((run) => {
            const element = document.createElement('div');
            element.dir = run.__rtl ? 'rtl' : 'ltr';
            element.style.font = run.font;
            element.style.position = 'absolute';
            element.style.whiteSpace = 'pre';
            element.style.left = `${run.shapeX + run.inShapeX}px`;
            element.textContent = run.text;
            line.append(element);
            const start = offset;
            offset += run.text.length;
            return { node: element.firstChild!, start, end: offset };
          });
          const drawn = set.map(({ node }) => node.textContent).join('');
          if (drawn !== text) throw new Error(`The runs of ${text} are ${drawn}`);
          for (const [at, part] of parts.entries()) {
            const from = text.indexOf(part);
            const to = from + part.length;
            const wanted = set.filter(({ start, end }) => start < to && end > from).flatMap(({ node, start, end }) => {
              const range = document.createRange();
              range.setStart(node, Math.max(from, start) - start);
              range.setEnd(node, Math.min(to, end) - start);
              return [...range.getClientRects()];
            });
            const measured = (rects: Iterable<DOMRect>, origin: number) => {
              const all = [...rects].filter(({ width }) => width > 0);
              return [Math.min(...all.map(({ x }) => x)) - origin, Math.max(...all.map(({ right }) => right)) - origin, all.reduce((sum, { width }) => sum + width, 0)];
            };
            const expected = measured(wanted, 0);
            out.push({ part, status: shown[at].status,
              off: Math.max(...measured(session.getClientRects(at), left).map((value, each) => Math.abs(value - expected[each]))) });
          }
          line.remove();
        }
        viewer.destroy();
        return out;
      }, { mode, bytes, lines });
      expect(results.filter(({ status, off }) => status !== 'shown' || !(off < 3))).toEqual([]);
    }
  }, 60_000);

  it.each(['PptxViewer', 'PptxScrollViewer'] as const)('keeps marks and matches of %s on their words when a zoom wraps the text otherwise', async (name) => {
    const words = 'the quick brown fox jumps over the lazy dog and the fox runs off'.split(' ');
    const boxes = Array.from({ length: 12 }, (_, index) => box(index + 2,
      `><a:off x="${(index % 6) * 1480000 + 50000}" y="${Math.floor(index / 6) * 3300000 + 50000}"/><a:ext cx="${1100000 + index * 27000}" cy="3000000"/>`,
      plain(words.join(' ')).replace('sz="2400"', 'sz="900"'))).join('');
    // A page of its own: a pool keeps the workers of a page that are idle.
    const page = await open();
    onTestFinished(() => page.close());
    await page.route((url) => url.pathname.endsWith('/render-worker.ts') && url.searchParams.has('worker_file'), async (route) => {
      const response = await route.fetch();
      await route.fulfill({ response, body: `${await response.text()}\n${unevenWidths}` });
    });
    await page.evaluate(unevenWidths);
    for (const mode of ['main', 'worker'] as const) {
      const result = await page.evaluate(async ({ name, mode, bytes, words }) => {
        const api = (window as unknown as { marksTest: Viewers }).marksTest;
        const host = document.getElementById('host') as HTMLDivElement;
        host.replaceChildren();
        let onSlideChange = () => {};
        const options = { mode, width: 600, onSlideChange: () => onSlideChange() };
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
        const places = (index: number) => session.getClientRects(index).map(({ x, y }) => [x, y].map(Math.round).join()).join();
        const out = { first: marked().join() === wanted, divided: 0, wrong: [] as string[], matches: [] as unknown[] };
        await viewer.findText('fox');
        await viewer.findNext();
        const active = await viewer.findNext();
        for (const scale of [0.5, 2, 0.7]) {
          const before = find.slideRuns(0);
          const old = division();
          let during: string[] = [];
          onSlideChange = () => { during = marks.map((_, index) => places(index)); };
          await viewer.setScale(viewer.getScale() * scale);
          await wait(() => find.slideRuns(0) !== before);
          if (division() !== old) out.divided++;
          // At no time other words.
          for (let i = 0; i < 20 || (i < 200 && marked().length !== marks.length + 24); i++) {
            out.wrong.push(...marked().filter((text) => !words.includes(text)));
            await new Promise((resolve) => setTimeout(resolve, 10));
          }
          if (marked().slice(0, marks.length).join() !== wanted) out.wrong.push('marks');
          if (during.some((each, index) => each !== '' && each !== places(index))) out.wrong.push('in the callback');
          const [next, back] = [await viewer.findNext(), await viewer.findPrev()];
          out.matches.push([next?.text, next?.place?.quote?.text, back?.matchIndex === active?.matchIndex
            && JSON.stringify(back?.place) === JSON.stringify(active?.place)]);
        }
        viewer.destroy();
        return out;
      }, { name, mode, bytes: [...deck([boxes])], words });
      expect(result.divided).toBe(3);
      expect(result).toMatchObject({ first: true, wrong: [], matches: Array.from({ length: 3 }, () => ['fox', 'fox', true]) });
    }
  }, 60_000);
});
