import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { chromium, type Browser, type Page } from '@playwright/test';
import { createServer, type ViteDevServer } from 'vite';
import { existsSync } from 'node:fs';
import { storeZip } from './conformance/generate.js';

const encode = (text: string) => new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${text}`);
const para = (id: string, text: string, pPr = '') => `<w:p w14:paraId="${id}"><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

function specimen(body: string): number[] {
  const pkg = 'http://schemas.openxmlformats.org/package/2006';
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
      }, { name, mode, bytes: specimen(para('00000001', 'First paragraph with a word') + para('00000002', 'Second page here', '<w:pageBreakBefore/>')) }));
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

  it('marks parts of text of both directions where a browser sets them', async () => {
    const lines: [text: string, rtl: boolean, parts: string[]][] = [
      ['\u05e9\u05dc\u05d5\u05dd \u05e2\u05d5\u05dc\u05dd Microsoft Office tools 2024 \u05d8\u05d5\u05d1', true,
        ['\u05e9', '\u05d5\u05dd', '\u05e2\u05d5\u05dc', 'Microsoft', 'tools', '2024', 'ols 20', '\u05d8', '\u05d5\u05d1', '\u05dc\u05dd Micro']],
      ['\u05de\u05d7\u05d9\u05e8 1,234.56 (\u05d1\u05e2\u05e8\u05da) 7-8!', true, ['1,234', '234.56', '(', '\u05d1\u05e2', ')', '7-8', '!']],
      ['\u0645\u0631\u062d\u0628\u0627 \u0627\u0644\u0639\u0627\u0644\u0645 Word 2024', true, ['\u0645\u0631\u062d\u0628\u0627', '\u0645\u0631\u062d', '\u0627\u0644\u0639\u0627\u0644\u0645', 'Word', '2024']],
      ['say \u05e9\u05dc\u05d5\u05dd \u05e2\u05d5\u05dc\u05dd one 12 \u05d8\u05d5\u05d1 end', false, ['say', '\u05e9\u05dc', '\u05dd \u05e2', 'one', '12', '\u05d5\u05d1', 'end']],
    ];
    const bytes = specimen(lines.map(([text, rtl], index) => para(`0000000${index + 1}`, text, rtl ? '<w:bidi/>' : '')
      .replace('<w:r>', `<w:r><w:rPr>${rtl ? '<w:rtl/>' : ''}<w:sz w:val="14"/><w:szCs w:val="14"/></w:rPr>`)).join(''));
    for (const mode of ['main', 'worker'] as const) {
      const results = await page.evaluate(async ({ mode, bytes, lines }) => {
        const api = (window as unknown as { marksTest: Viewers }).marksTest;
        const host = document.getElementById('host') as HTMLDivElement;
        host.replaceChildren();
        const canvas = document.createElement('canvas');
        host.append(canvas);
        const viewer = new api.DocxViewer(canvas, { mode, width: 960 });
        await viewer.load(new Uint8Array(bytes).buffer);
        const session = viewer.createMarkSession();
        const { _find: find } = viewer as unknown as { _find: import('./find').DocxFindController };
        const out: { part: string; status: string; off: number }[] = [];
        for (const [index, [text, , parts]] of lines.entries()) {
          const shown = await session.show(parts.map((part) => ({ paragraphId: `0000000${index + 1}`, quote: { text: part, occurrence: 0 } })));
          const runs = find.pageRuns(0)!.filter(({ paragraphId }) => paragraphId === `0000000${index + 1}`);
          const left = canvas.getBoundingClientRect().x;
          // Each run as the browser sets it, in the run's own font, where the run is.
          const line = document.createElement('div');
          line.style.cssText = 'position:absolute;top:0;left:0';
          document.body.append(line);
          const placed = runs as (typeof runs[number] & import('./text-places').InternalTextRunInfo)[];
          let offset = 0;
          const set = [...placed].sort((one, other) => one.__textStart! - other.__textStart!).map((run) => {
            const element = document.createElement('div');
            element.dir = run.direction ?? 'ltr';
            element.style.font = run.font;
            element.style.position = 'absolute';
            element.style.whiteSpace = 'pre';
            element.style.left = `${run.x}px`;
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

  it.each(['DocxViewer', 'DocxScrollViewer'] as const)('marks what is selected in %s by its places, alike in both modes', async (name) => {
    const run = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const lines = Array.from({ length: 16 }, () => '<w:r><w:br/></w:r>').join('');
    const body = `<w:p w14:paraId="00000001">${run('one two one two ')}${run('bold words', '<w:b/>')}${run(' that wrap after one line, and one two again')}</w:p>`
      + `<w:p>${run('ab ')}${run('\u05e9\u05dc\u05d5\u05dd', '<w:rtl/>')}${run(' cd last')}</w:p>`
      + '<w:tbl><w:tblPr><w:tblW w:w="1700" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="1700"/></w:tblGrid>'
      + `<w:tr><w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p w14:paraId="0000000C"><w:pPr><w:jc w:val="both"/></w:pPr>${run('cells can wrap their text as well you see')}</w:p></w:tc></w:tr></w:tbl>`
      + `<w:p w14:paraId="0000000D"><w:pPr><w:bidi/></w:pPr>${run('\u0645\u0631\u062d\u0628\u0627 \u0628\u064a\u062a \u05e9\u05dc\u05d5\u05dd', '<w:rtl/>')}</w:p>`
      + `<w:p w14:paraId="00000003">${run('start')}${lines}${run('end')}</w:p>`
      + `<w:p w14:paraId="00000004">${run('split')}<w:r><w:br w:type="page"/></w:r>${run('split')}</w:p>`;
    const modes = [];
    for (const mode of ['main', 'worker'] as const) {
      modes.push(await page.evaluate(async ({ name, mode, bytes }) => {
        const api = (window as unknown as { marksTest: Viewers }).marksTest;
        const host = document.getElementById('host') as HTMLDivElement;
        host.replaceChildren();
        const options = { mode, enableTextSelection: true };
        const canvas = document.createElement('canvas');
        if (name === 'DocxViewer') host.append(canvas);
        const viewer = name === 'DocxViewer' ? new api.DocxViewer(canvas, options) : new api.DocxScrollViewer(host, options);
        await viewer.load(new Uint8Array(bytes).buffer);
        const session = viewer.createMarkSession();
        const spans = () => [...host.querySelectorAll<HTMLElement>('[data-ooxml-selection-run]')];
        const wait = async (ready: () => boolean) => {
          for (let i = 0; i < 200 && !ready(); i++) await new Promise((resolve) => setTimeout(resolve, 20));
        };
        /** The left and right end on each line. */
        const linesOf = (rects: readonly DOMRect[]) => {
          const found: { y: number; left: number; right: number }[] = [];
          for (const { x, y, width, height } of rects) {
            if (width < 0.5) continue;
            const line = found.find((each) => Math.abs(each.y - y - height / 2) < 5);
            if (!line) found.push({ y: y + height / 2, left: x, right: x + width });
            else Object.assign(line, { left: Math.min(line.left, x), right: Math.max(line.right, x + width) });
          }
          return found.sort((left, right) => left.y - right.y).map(({ left, right }) => [left, right]);
        };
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
            if (!span.firstChild || !range.intersectsNode(span.firstChild)) return [];
            const part = document.createRange();
            part.selectNodeContents(span);
            if (span.firstChild === range.startContainer) part.setStart(span.firstChild, start);
            if (span.firstChild === range.endContainer) part.setEnd(span.firstChild, end);
            return part.toString().trim() === '' ? [] : [part.getBoundingClientRect()];
          });
          selection.removeAllRanges();
          const shown = await session.show(places);
          const marked = linesOf(places.flatMap((_, index) => session.getClientRects(index)));
          const wanted = linesOf(selected);
          return {
            text: context.text, hidden: host.querySelectorAll('[data-clipped-away]').length, places, statuses: shown.map(({ status }) => status), lines: [marked.length, wanted.length],
            off: Math.max(...marked.flat().map((value, index) => Math.abs(value - wanted.flat()[index]))),
          };
        };
        const placeOf = async (query: string) => (await viewer.findText(query)).map(({ place }) => place);
        await wait(() => spans().length > 4);
        const first = spans().find((span) => span.textContent!.includes('bold'))!.textContent!;
        const trips = [await roundTrip('bold', first.indexOf('bold') + 1, 'bold', first.indexOf('bold') + 3), await roundTrip('bold', 0, 'last', 3), await roundTrip('cells', 0, 'see', 2),
          // The space after a right-to-left word lies on its left.
          await roundTrip('\u0645\u0631\u062d\u0628\u0627', 0, '\u0645\u0631\u062d\u0628\u0627', 5), await roundTrip('\u0628\u064a\u062a', 0, '\u0628\u064a\u062a', 3)];
        const found = await placeOf('one two');
        const split = await placeOf('split');
        viewer.clearFind();
        if (viewer instanceof api.DocxScrollViewer) {
          await wait(() => spans().some((span) => span.textContent === 'end'));
          trips.push(await roundTrip('start', 2, 'end', 2));
        } else {
          await viewer.nextPage();
          await wait(() => spans().some((span) => span.textContent === 'end'));
        }
        const end = await roundTrip('end', 1, 'end', 3);
        viewer.destroy();
        return { trips, found, split, end };
      }, { name, mode, bytes: specimen(body) }));
    }
    const [main, worker] = modes;
    for (const { statuses, lines: [marked, selected], off } of [...main.trips, main.end]) {
      expect(statuses.every((status) => status === 'shown')).toBe(true);
      expect(marked).toBe(selected);
      expect(off).toBeLessThanOrEqual(1);
    }
    const story = { story: 'body', storyInstance: 'body' };
    const quote = { text: 'one two', occurrence: 0, before: '', after: expect.stringMatching(/^ one two bold words/) };
    expect(main.found).toMatchObject([
      { paragraphId: '00000001', story, quote }, { paragraphId: '00000001', story, quote: { occurrence: 1 } }, { quote: { occurrence: 2 } },
    ]);
    // The parser splits this paragraph at its page break. Find reads each page
    // alone, so it does not count the second part as the first occurrence.
    expect(main.split).toMatchObject([{ paragraphId: '00000004', quote: { occurrence: 0 } }, { paragraphId: '00000004' }]);
    expect(main.split[1]!.quote).toEqual({ text: 'split', before: '', after: '' });
    expect(main.trips[0].places).toMatchObject([{ paragraphId: '00000001', quote: { text: 'ol' } }]);
    expect(main.trips[1].places.at(-1)).toMatchObject({ source: { ...story, path: [1] } });
    // The spaces where it wraps hang out of the cell.
    expect(main.trips[2].hidden).toBeGreaterThan(0);
    expect(main.trips[2].places).toMatchObject([{ paragraphId: '0000000C', quote: { text: expect.stringMatching(/^cells can wrap their text as well/) } }]);
    if (name === 'DocxScrollViewer') {
      expect(main.trips[5].places).toMatchObject([{ paragraphId: '00000003', quote: { text: 'arten', occurrence: 0 } }]);
      expect(main.end.places).toMatchObject([{ quote: { text: 'nd', occurrence: 0 } }]);
    } else {
      // The page before is not there to count from.
      expect(main.end.places).toEqual([{ paragraphId: '00000003', story, quote: { text: 'nd', before: 'e', after: '' } }]);
    }
    expect(worker).toEqual(main);
  }, 60_000);
});
