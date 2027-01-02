import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { chromium, type Browser, type Page } from '@playwright/test';
import { createServer, type ViteDevServer } from 'vite';
import { existsSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** Two sheets, the second right to left, with B2:D7 and the merged cell F9:G11
 * filled, row 4 hidden, and the first two columns and two rows frozen. */
function specimen(): number[] {
  const filled = (row: number) => row >= 2 && row <= 7 ? ['B', 'C', 'D'] : row >= 9 && row <= 11 ? ['F', 'G'] : [];
  const sheet = (rtl: boolean) => `<worksheet xmlns="${MAIN}"><sheetViews><sheetView workbookViewId="0" showGridLines="0"${rtl ? ' rightToLeft="1"' : ''}>`
    + '<pane xSplit="2" ySplit="2" topLeftCell="C3" state="frozen"/></sheetView></sheetViews><sheetData>'
    + Array.from({ length: 60 }, (_, index) => index + 1).map((row) => `<row r="${row}"${row === 4 ? ' hidden="1"' : ''}>`
      + filled(row).map((col) => `<c r="${col}${row}" s="${col < 'F' ? 1 : 2}"/>`).join('') + (row === 60 ? '<c r="AD60"><v>1</v></c>' : '') + '</row>').join('')
    + '</sheetData><mergeCells count="1"><mergeCell ref="F9:G11"/></mergeCells></worksheet>';
  const fill = (rgb: string) => `<fill><patternFill patternType="solid"><fgColor rgb="${rgb}"/></patternFill></fill>`;
  const files: [string, string][] = [
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + [1, 2].map((n) => `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')
      + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
    ['_rels/.rels', `<Relationships xmlns="${PACKAGE_REL}"><Relationship Id="r1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Left" sheetId="1" r:id="r1"/><sheet name="Right" sheetId="2" r:id="r2"/></sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', `<Relationships xmlns="${PACKAGE_REL}">`
      + [1, 2].map((n) => `<Relationship Id="r${n}" Type="${REL}/worksheet" Target="worksheets/sheet${n}.xml"/>`).join('')
      + `<Relationship Id="r3" Type="${REL}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>`
      + `<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fill('FFFF0000')}${fill('FF0000FF')}</fills>`
      + '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
      + '<cellXfs count="3"><xf/><xf fillId="2" applyFill="1"/><xf fillId="3" applyFill="1"/></cellXfs></styleSheet>'],
    ['xl/worksheets/sheet1.xml', sheet(false)],
    ['xl/worksheets/sheet2.xml', sheet(true)],
  ];
  return [...storedZip(files)];
}

type Viewers = typeof import('./viewer');

describe.skipIf(!existsSync(chromium.executablePath()))('marks in a browser', () => {
  let server: ViteDevServer;
  let browser: Browser;
  let page: Page;

  beforeAll(async () => {
    server = await createServer({
      root: new URL('..', import.meta.url).pathname, configFile: new URL('../vite.config.ts', import.meta.url).pathname,
      server: { host: '127.0.0.1', port: 0, strictPort: false }, logLevel: 'error',
    });
    await server.listen();
    const address = server.httpServer?.address();
    const url = `http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}`;
    browser = await chromium.launch();
    page = await browser.newPage({ viewport: { width: 800, height: 600 } });
    await page.addInitScript(() => { (window as unknown as { __OOXML_MODEL_SOURCES__: boolean }).__OOXML_MODEL_SOURCES__ = true; });
    await page.route('**/marks.html', (route) => route.fulfill({
      contentType: 'text/html', body: '<!doctype html><body style="margin:0"><div id="host"></div></body>',
    }));
    await page.goto(`${url}/marks.html`);
    await page.addScriptTag({ type: 'module', content: "import * as viewers from '/src/viewer.ts'; window.marksTest = viewers;" });
    await page.waitForFunction(() => 'marksTest' in window, undefined, { timeout: 60_000 });
  }, 90_000);
  afterAll(async () => { await browser?.close(); await server?.close(); });

  it.each([
    ['XlsxViewer', 'main'], ['XlsxViewer', 'worker'], ['XlsxSheetViewer', 'main'], ['XlsxSheetViewer', 'worker'],
  ] as const)('frames in %s, %s mode, the cells that are painted', async (name, mode) => {
    const states = await page.evaluate(async ({ name, mode, bytes }) => {
      const api = (window as unknown as { marksTest: Viewers }).marksTest;
      const host = document.getElementById('host') as HTMLDivElement;
      host.replaceChildren();
      host.style.cssText = 'width:420px;height:300px;margin:30px';
      const canvas = document.createElement('canvas');
      canvas.style.cssText = 'width:420px;height:300px';
      if (name === 'XlsxSheetViewer') host.append(canvas);
      const options = { mode, dpr: 1, findHighlightColors: { match: 'rgb(1, 2, 3)', active: 'rgb(4, 5, 6)' } };
      const viewer = name === 'XlsxViewer' ? new api.XlsxViewer(host, options) : new api.XlsxSheetViewer(canvas, options);
      await viewer.load(new Uint8Array(bytes).buffer);
      const session = viewer.createMarkSession();
      const settle = async () => {
        for (let i = 0; i < 4; i++) await new Promise((resolve) => requestAnimationFrame(resolve));
        await new Promise((resolve) => setTimeout(resolve, 60));
      };

      /** How many painted pixels of a colour the rectangles hold and miss, and
       *  whether all of theirs, away from the edge, have it. */
      const compare = (index: number, red: boolean) => {
        const painted = name === 'XlsxSheetViewer' ? canvas : host.querySelector('canvas')!;
        const at = painted.getBoundingClientRect();
        const copy = new OffscreenCanvas(painted.width, painted.height);
        const context = copy.getContext('2d')!;
        context.drawImage(painted, 0, 0);
        const { data } = context.getImageData(0, 0, copy.width, copy.height);
        const dpr = painted.width / at.width;
        const rects = session.getClientRects(index).map(({ left, top, right, bottom }) => ({
          left: (left - at.left) * dpr, top: (top - at.top) * dpr, right: (right - at.left) * dpr, bottom: (bottom - at.top) * dpr,
        }));
        let inside = 0, missed = 0, wrong = 0;
        for (let y = 0; y < copy.height; y++) for (let x = 0; x < copy.width; x++) {
          const i = (y * copy.width + x) * 4;
          const match = (red ? data[i] : data[i + 2]) > 200 && data[i + 1] < 60 && (red ? data[i + 2] : data[i]) < 60;
          const within = (by: number) => rects.some(({ left, top, right, bottom }) =>
            x >= left + by && x + 1 <= right - by && y >= top + by && y + 1 <= bottom - by);
          if (match && within(-1)) inside++;
          else if (match) missed++;
          else if (within(1.5)) wrong++;
        }
        // The line along the frozen panes runs over the cells.
        const line = Math.max(...rects.map(({ right }) => right)) - Math.min(...rects.map(({ left }) => left))
          + Math.max(...rects.map(({ bottom }) => bottom)) - Math.min(...rects.map(({ top }) => top));
        return { rects: rects.length, inside: inside > 0, missed, filled: wrong <= line };
      };
      const boxes = () => [...host.querySelectorAll<HTMLElement>('div')].filter((element) => element.style.background.startsWith('rgb('));

      const states: Record<string, unknown> = {};
      const places = (sheet: string) => [{ sheet, ref: 'B2:D7' }, { sheet, ref: 'G10' }, { sheet, ref: 'AC58' }];
      for (const sheet of ['Left', 'Right']) {
        await viewer.goToSheet(sheet === 'Left' ? 0 : 1);
        for (const scale of [1, 0.75, 1.5]) {
          viewer.setScale(scale);
          await viewer.setViewportOffset({ x: 0, y: 0 });
          const statuses = (await session.show(places(sheet))).map(({ status }) => status);
          const key = `${sheet} ${scale}`;
          await settle();
          states[`${key} at the start`] = { statuses, range: compare(0, true) };
          await viewer.setViewportOffset({ x: 30 * scale, y: 50 * scale });
          await settle();
          states[`${key} scrolled`] = { range: compare(0, true) };
          const revealed = await session.reveal(1);
          await settle();
          states[`${key} merged`] = { status: revealed?.status, location: revealed?.location?.ref, merged: compare(1, false) };
          const far = await session.reveal(2);
          await settle();
          const at = host.getBoundingClientRect();
          states[`${key} far`] = {
            status: far?.status,
            seen: session.getClientRects(2).map(({ left, top, right, bottom }) =>
              left >= at.left && top >= at.top && right <= at.right && bottom <= at.bottom),
            active: boxes().filter((box) => box.style.background === 'rgb(4, 5, 6)').length,
          };
        }
      }
      viewer.setScale(1);
      await viewer.setViewportOffset({ x: 0, y: 0 });
      await session.show(places('Right'));
      await settle();
      const [before] = session.getClientRects(0);
      host.style.transformOrigin = '0 0';
      host.style.transform = 'scale(0.5)';
      const [after] = session.getClientRects(0);
      host.style.transform = '';
      states.transformed = [after.width / before.width, after.height / before.height];
      viewer.destroy();
      return states;
    }, { name, mode, bytes: specimen() });

    const { transformed, ...grids } = states;
    expect(transformed).toEqual([0.5, 0.5]);
    for (const [key, state] of Object.entries(grids)) {
      const whole = (rects: number) => ({ rects, inside: true, missed: 0, filled: true });
      expect({ key, ...state as object }).toEqual({ key, ...(
        key.endsWith('start') ? { statuses: ['shown', 'shown', 'shown'], range: whole(1) }
          : key.endsWith('scrolled') ? { range: whole(4) }
            : key.endsWith('merged') ? { status: 'shown', location: 'F9', merged: whole(1) }
              : { status: 'shown', seen: [true], active: 1 }) });
    }
  }, 120_000);
});
