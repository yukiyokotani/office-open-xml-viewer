import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { chromium, firefox, webkit, type Browser, type Page } from '@playwright/test';
import { createServer, type ViteDevServer } from 'vite';
import { existsSync, readFileSync } from 'node:fs';
import { storeZip } from './conformance/generate.js';

type Api = typeof import('./native-route-line-metrics') & typeof import('./layout-runtime')
  & typeof import('./line-layout') & typeof import('./index') & typeof import('@silurus/ooxml-core');

// An authored family that no host installs. Its native list is the face's
// name followed by the sans fallback tail; the face that paints is whichever
// tail family the host has first. The assertions below are conditional on
// that face being Arial, whose hhea line the CSS normal line of
// Chromium on macOS reproduces; other hosts skip the numeric checks.
const ABSENT = 'Ooxml Absent Sans 1843';

const run = (text: string, family = ABSENT, bold = false) => `<w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}" w:eastAsia="${family}"/>${bold ? '<w:b/>' : ''}<w:sz w:val="22"/></w:rPr><w:t>${text}</w:t></w:r>`;
const paragraph = (body: string) => `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${body}</w:p>`;

/** A one-section document; `farEastFamily` is recorded in its font table with
 * the Japanese code page. */
function documentParts(body: string, farEastFamily?: string, familyClass = ''): Map<string, Uint8Array> {
  const encoder = new TextEncoder();
  const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
  const relationship = (id: string, type: string, target: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/></Relationships>`;
  const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  return new Map(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${part('document', 'document.main')}${farEastFamily ? part('fontTable', 'fontTable') : ''}</Types>`,
    '_rels/.rels': relationship('rId1', 'officeDocument', 'word/document.xml'),
    'word/document.xml': `<w:document ${w}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
    ...(farEastFamily ? {
      'word/_rels/document.xml.rels': relationship('rId1', 'fontTable', 'fontTable.xml'),
      'word/fontTable.xml': `<w:fonts ${w}><w:font w:name="${farEastFamily}">${familyClass}<w:sig w:usb0="00000000" w:usb1="00000000" w:usb2="00000000" w:usb3="00000000" w:csb0="00020000" w:csb1="00000000"/></w:font></w:fonts>`,
    } : {}),
  }).map(([name, xml]) => [name, encoder.encode(xml)]));
}

/** The CJK fixture font as a Japanese face with the line box of a tall CJK
 * sans (1.16 + 0.288 em). */
function tallFixture(): number[] {
  const bytes = readFileSync(new URL('../../../tests/fixtures/fonts/ooxml-fixture-jp.ttf', import.meta.url));
  for (let record = 12; record < 12 + 16 * bytes.readUInt16BE(4); record += 16) {
    const tag = bytes.toString('latin1', record, record + 4), at = bytes.readUInt32BE(record + 8);
    if (tag === 'hhea') { bytes.writeInt16BE(1160, at + 4); bytes.writeInt16BE(-288, at + 6); bytes.writeInt16BE(0, at + 8); }
    if (tag === 'OS/2') {
      bytes.writeInt16BE(1160, at + 68); bytes.writeInt16BE(-288, at + 70); bytes.writeInt16BE(0, at + 72);
      bytes.writeUInt16BE(1160, at + 74); bytes.writeUInt16BE(288, at + 76);
      bytes.writeUInt32BE(1 << 17, at + 78); // Japanese code page
    }
  }
  return Array.from(bytes);
}

describe.skipIf(!existsSync(chromium.executablePath()))('DOCX native route line geometry', () => {
  let server: ViteDevServer;
  let browser: Browser;
  let page: Page;

  beforeAll(async () => {
    server = await createServer({
      configFile: new URL('../vite.config.ts', import.meta.url).pathname,
      server: { host: '127.0.0.1', port: 6685, strictPort: true },
      logLevel: 'error',
    });
    await server.listen();
    browser = await chromium.launch();
    page = await browser.newPage();
    await page.addInitScript(() => { (window as unknown as { __OOXML_MODEL_SOURCES__: boolean }).__OOXML_MODEL_SOURCES__ = true; });
    await page.route('**/native-route.html', route => route.fulfill({
      contentType: 'text/html', body: '<!doctype html><body></body>',
    }));
    await page.goto('http://127.0.0.1:6685/native-route.html');
    await page.addScriptTag({ type: 'module', content: `
      import * as native from '/src/native-route-line-metrics.ts';
      import * as runtime from '/src/layout-runtime.ts';
      import * as lines from '/src/line-layout.ts';
      import { DocxDocument, fontFiles } from '/src/index.ts';
      import * as core from ${JSON.stringify('/@fs' + new URL('../../core/src/index.ts', import.meta.url).pathname)};
      window.nativeRouteTest = { ...core, ...native, ...runtime, ...lines, DocxDocument, fontFiles };
    ` });
    await page.waitForFunction(() => 'nativeRouteTest' in window);
  }, 60_000);
  afterAll(async () => { await browser?.close(); await server?.close(); });

  it('admits the painting face line only for clusters that face draws', async (test) => {
    const result = await page.evaluate(async (absent) => {
      const api = (window as unknown as { nativeRouteTest: Api }).nativeRouteTest;
      const model = {
        section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
          marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
        body: [], headers: {}, footers: {}, fontFamilyClasses: { [absent]: 'swiss' },
      } as unknown as import('./types').DocxDocumentModel;
      const ctx = document.createElement('canvas').getContext('2d') as CanvasRenderingContext2D;
      const plain = api.createLayoutServices(model, { measureContext: ctx });
      const route = plain.text.resolve({ fonts: { ascii: absent }, slot: 'ascii', weight: 400, style: 'normal' });
      const prepared = await api.measureDocxNativeRouteLines([{
        familyList: route.route.familyList, weight: 400, style: 'normal',
      }], true);
      const line = prepared.lines[0];
      const admitted = api.admitDocxNativeRouteLines(prepared.lines, document.fonts);
      const measured = api.createLayoutServices(model, { measureContext: ctx, nativeRouteMetrics: admitted });
      const values = ['ABC', '漢字', 'ABC漢字', 'e\u0301', '\u0905\u0915', '\u2764\ufe0f'].map(text => {
        const run = { type: 'text' as const, text, fontFamily: absent, fontFamilyHighAnsi: absent,
          fontFamilyEastAsia: absent, fontFamilyCs: absent, fontSize: 20, bold: false, italic: false,
          underline: false, strikethrough: false, color: null, isLink: false,
          background: null, vertAlign: null, hyperlink: null };
        return [measured, plain].map(layoutServices => {
          const segments = api.buildSegments([run], { pageIndex: 0, totalPages: 1, layoutServices });
          const lines = api.layoutLines(ctx, segments, 400, 0, 1);
          return {
            owned: segments.filter(segment => 'text' in segment).map(segment => ({
              text: segment.text, resource: segment.resolvedResourceVerticalMetric === true,
            })),
            sides: lines.map(entry => [entry.ascent, entry.descent]),
          };
        });
      });
      api.releaseFontFaces(prepared.faces);
      return { primary: line?.primaryFamily ?? null, admitted: Object.keys(admitted).length, values };
    }, ABSENT);
    if (result.primary !== 'Arial' || result.admitted !== 1) test.skip();
    const [latin, han, mixed, combining, devanagari, emoji] = result.values;
    expect(latin![0].owned.every(value => value.resource)).toBe(true);
    // 20 pt Arial: (1854 + 434 + 67) / 2048 em, the face's own normal line.
    const extent = (sides: number[][]) => sides[0]![0]! + sides[0]![1]!;
    expect(extent(latin![0].sides)).toBeCloseTo(20 * 2355 / 2048, 6);
    expect(extent(latin![1].sides)).toBeLessThan(extent(latin![0].sides));
    // Han and Devanagari fall through to later faces: no borrowed geometry,
    // exactly the Canvas-box result of the route without a measurement.
    for (const value of [han!, devanagari!, emoji!]) {
      expect(value[0].owned.every(entry => !entry.resource)).toBe(true);
      expect(value[0].sides).toEqual(value[1].sides);
    }
    expect(mixed![0].owned.some(value => value.text.includes('ABC') && value.resource)).toBe(true);
    expect(mixed![0].owned.filter(value => !value.text.includes('ABC')).every(value => !value.resource)).toBe(true);
    expect(combining![0].owned.every(value => value.resource)).toBe(true);
  });

  it('paginates identically in main and worker mode with the measured line', async (test) => {
    const body = [
      paragraph(run('Absent face pagination')).repeat(120),
      paragraph(run('Bold absent face', ABSENT, true)).repeat(20),
      paragraph(run('漢字')).repeat(20),
    ].join('');
    const bytes = Array.from(storeZip(documentParts(body)));
    const result = await page.evaluate(async ({ bytes, absent }) => {
      const api = (window as unknown as { nativeRouteTest: Api }).nativeRouteTest;
      const values = [];
      for (const mode of ['main', 'worker'] as const) {
        const doc = await api.DocxDocument.load(new Uint8Array(bytes).buffer, { mode });
        try {
          const runs = [];
          for (let index = 0; index < doc.pageCount; index++) runs.push(await doc.collectPageRuns(index));
          values.push({ pages: doc.pageCount, runs });
        } finally { doc.destroy(); }
      }
      // Independent identification of the painting face for the expectation.
      const context = document.createElement('canvas').getContext('2d') as CanvasRenderingContext2D;
      context.font = `100px "${absent}", "Noto Sans", "Noto Sans Hebrew", "Noto Sans Thai", "Arial"`;
      const listBox = context.measureText('');
      context.font = '100px "Arial"';
      const arialBox = context.measureText('');
      const arialPaints = listBox.fontBoundingBoxAscent === arialBox.fontBoundingBoxAscent
        && listBox.fontBoundingBoxDescent === arialBox.fontBoundingBoxDescent;
      return { values, arialPaints };
    }, { bytes, absent: ABSENT });
    expect(result.values[1]).toEqual(result.values[0]);
    if (!result.arialPaints) test.skip();
    expect(result.values[0].runs[0][0].h).toBeCloseTo(11 * 4 / 3 * 2355 / 2048, 6);
  }, 60_000);

  // The oracle itself, in every engine: clusters an engine draws outside the
  // family list (emoji presentation, unsupported variation sequences) or with
  // a zero-advance fallback mark must never count as owned.
  for (const engine of [chromium, firefox, webkit]) {
    it(`judges cluster ownership soundly in ${engine.name()}`, async (test) => {
      if (!existsSync(engine.executablePath())) test.skip();
      const other = await engine.launch();
      try {
        const enginePage = await other.newPage();
        await enginePage.route('**/native-route.html', route => route.fulfill({
          contentType: 'text/html', body: '<!doctype html><body></body>',
        }));
        await enginePage.goto('http://127.0.0.1:6685/native-route.html');
        await enginePage.addScriptTag({ type: 'module', content: `
          import * as oracle from ${JSON.stringify('/@fs' + new URL('../../core/src/fonts/native-route-line-metrics.ts', import.meta.url).pathname)};
          window.oracle = oracle;
        ` });
        await enginePage.waitForFunction(() => 'oracle' in window, undefined, { timeout: 30_000 });
        const result = await enginePage.evaluate(async (absent) => {
          const oracle = (window as unknown as { oracle: Pick<typeof import('@silurus/ooxml-core'),
            'loadNativeRouteSentinels' | 'measureNativeRouteNormalLines'> & {
            nativeRouteOwnershipFonts(list: string, weight: number, style: 'normal'): readonly [string, string];
            nativeRouteClusterOwned(fonts: readonly [string, string], cluster: string): boolean | undefined;
          } }).oracle;
          const faces = await oracle.loadNativeRouteSentinels(document.fonts);
          if (!faces) return null;
          const list = `"${absent}", "Arial"`;
          const [line] = oracle.measureNativeRouteNormalLines([{ familyList: list, weight: 400, style: 'normal' }],
            document, () => true);
          if (line?.primaryFamily !== 'Arial') return null;
          // Stacked marks whose own ink could hide a sentinel bar.
          const STACKED = '\u0174' + '\u0301'.repeat(100) + '\u0323'.repeat(100) + '\ufe2e';
          const fonts = oracle.nativeRouteOwnershipFonts(line.primaryFamilyText, 400, 'normal');
          return Object.fromEntries(['A', 'e\u0301', ' ', '\u6f22', '\u2764\ufe0f', '1\ufe0f\u20e3', 'a\u1ab0', '\u041c\u1ab0', '\u0174\ufe2e', '\u2764\ufe0f\u0301', '\u{1f600}', STACKED]
            .map(cluster => [cluster, oracle.nativeRouteClusterOwned(fonts, cluster)]));
        }, ABSENT);
        if (!result) test.skip();
        const STACKED = '\u0174' + '\u0301'.repeat(100) + '\u0323'.repeat(100) + '\ufe2e';
        expect(result!['A']).toBe(true);
        expect(result![' ']).toBe(true);
        for (const cluster of ['\u6f22', '\u2764\ufe0f', '1\ufe0f\u20e3', 'a\u1ab0', '\u041c\u1ab0', '\u0174\ufe2e', '\u2764\ufe0f\u0301', '\u{1f600}', STACKED]) {
          expect(result![cluster], cluster).not.toBe(true);
        }
      } finally {
        await other.close();
      }
    }, 60_000);
  }

  // A list whose named families are all absent ends at its generic keyword.
  // An engine resolves that keyword by content language, so the page's own
  // language must not change what is measured, verified and laid out.
  for (const engine of [chromium, firefox, webkit]) {
    it(`measures the face of a generic keyword whatever the page language in ${engine.name()}`, async (test) => {
      if (!existsSync(engine.executablePath())) test.skip();
      const other = await engine.launch();
      try {
        const results = [];
        for (const lang of ['', 'en', 'ko', 'ja']) {
          const enginePage = await other.newPage();
          await enginePage.route('**/native-route.html', route => route.fulfill({
            contentType: 'text/html', body: `<!doctype html><html${lang && ` lang="${lang}"`}><body></body></html>`,
          }));
          await enginePage.goto('http://127.0.0.1:6685/native-route.html');
          await enginePage.addScriptTag({ type: 'module', content: `
            import * as oracle from ${JSON.stringify('/@fs' + new URL('../../core/src/fonts/native-route-line-metrics.ts', import.meta.url).pathname)};
            window.oracle = oracle;
          ` });
          await enginePage.waitForFunction(() => 'oracle' in window, undefined, { timeout: 30_000 });
          results.push(await enginePage.evaluate(async (absent) => {
            const oracle = (window as unknown as { oracle: Pick<typeof import('@silurus/ooxml-core'),
              'loadNativeRouteSentinels' | 'measureNativeRouteNormalLines' | 'verifyNativeRouteNormalLines'> }).oracle;
            const faces = await oracle.loadNativeRouteSentinels(document.fonts);
            if (!faces) return null;
            const lines = oracle.measureNativeRouteNormalLines(['serif', 'sans-serif', 'monospace'].map(generic =>
              ({ familyList: `"${absent}", ${generic}, "Arial"`, weight: 400, style: 'normal' as const })), document, () => true);
            const context = document.createElement('canvas').getContext('2d')!;
            return {
              lines,
              verified: oracle.verifyNativeRouteNormalLines(lines.map(line => line!), document.fonts),
              boxes: lines.map(line => {
                context.font = `${line!.emPx}px ${line!.primaryFamilyText}`;
                const box = context.measureText('');
                return [box.fontBoundingBoxAscent / line!.emPx, box.fontBoundingBoxDescent / line!.emPx];
              }),
            };
          }, ABSENT));
          await enginePage.close();
        }
        if (results.some(result => !result)) test.skip();
        for (const result of results) {
          expect(result!.lines.map(line => line!.primaryFamily)).toEqual(['serif', 'sans-serif', 'monospace']);
          expect(result!.verified).toEqual([true, true, true]);
          expect(result!.lines.map(line => [line!.ascentRatio, line!.descentRatio])).toEqual(result!.boxes);
          expect(result).toEqual(results[0]);
        }
      } finally {
        await other.close();
      }
    }, 60_000);
  }

  it('sizes every line of an absent Far East face alike, with and without a line grid', async () => {
    const mark = `<w:rPr><w:rFonts w:ascii="${ABSENT}" w:hAnsi="${ABSENT}" w:eastAsia="${ABSENT}"/><w:sz w:val="22"/></w:rPr>`;
    const empty = `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>${mark}</w:pPr></w:p>`;
    const body = [run('\u3042\u6f22'), run('Hxg'), run('\u3042\u{1f600}\u6f22'), run('\u3042')].map(paragraph).join('')
      + empty.repeat(4) + paragraph(run('\u3042'));
    // Both generic classes: whichever face of its list the host paints with.
    for (const family of ['roman', 'swiss']) {
      const parts = (grid: string) => {
        const result = documentParts(body, ABSENT, `<w:charset w:val="80"/><w:family w:val="${family}"/>`);
        const name = 'word/document.xml';
        return Array.from(storeZip(result.set(name, new TextEncoder().encode(
          new TextDecoder().decode(result.get(name)).replace('</w:sectPr>', `${grid}</w:sectPr>`)))));
      };
      // 11 pt: 1.3 em is 14.3 pt, one cell of a 14.6 pt grid.
      for (const [grid, linePt] of [['', 14.3], ['<w:docGrid w:type="lines" w:linePitch="292"/>', 14.6]] as const) {
        const tops = await page.evaluate(async (bytes) => {
          const api = (window as unknown as { nativeRouteTest: Api }).nativeRouteTest;
          const results = [];
          for (const mode of ['main', 'worker'] as const) {
            const doc = await api.DocxDocument.load(new Uint8Array(bytes).buffer, { mode });
            try { results.push([...new Set((await doc.collectPageRuns(0)).map(run => run.y))]); } finally { doc.destroy(); }
          }
          return results;
        }, parts(grid));
        expect(tops[1]).toEqual(tops[0]);
        const steps = tops[0]!.slice(1).map((top, index) => (top - tops[0]![index]!) * 3 / 4);
        [1, 1, 1, 5].forEach((lines, index) => expect(steps[index], `${family} ${grid} ${index}`).toBeCloseTo(lines * linePt, 3));
      }
    }
  }, 60_000);

  it('sizes every line of an absent Far East face alike when a declared substitute paints', async () => {
    const body = [run('\u3042\u4e00'), run('Hxg'), run('\u3042x\u4e00'), run('\u3042')].map(paragraph).join('');
    const parts = (grid: string) => {
      const result = documentParts(body, ABSENT, '<w:charset w:val="80"/><w:family w:val="swiss"/>');
      const name = 'word/document.xml';
      return Array.from(storeZip(result.set(name, new TextEncoder().encode(
        new TextDecoder().decode(result.get(name)).replace('</w:sectPr>', `${grid}</w:sectPr>`)))));
    };
    for (const [grid, linePt] of [['', 14.3], ['<w:docGrid w:type="lines" w:linePitch="292"/>', 14.6]] as const) {
      const tops = await page.evaluate(async ({ bytes, font, absent }) => {
        const api = (window as unknown as { nativeRouteTest: Api }).nativeRouteTest;
        const family = 'Served Substitute';
        const results = [];
        for (const mode of ['main', 'worker'] as const) {
          const doc = await api.DocxDocument.load(new Uint8Array(bytes).buffer, { mode, fonts: [api.fontFiles({
            faces: [{ family, data: new Uint8Array(font).buffer }],
            substitutions: [{ for: absent, use: family }],
          })] });
          try { results.push([...new Set((await doc.collectPageRuns(0)).map(run => run.y))]); } finally { doc.destroy(); }
        }
        return results;
      }, { bytes: parts(grid), font: tallFixture(), absent: ABSENT });
      expect(tops[1]).toEqual(tops[0]);
      expect(tops[0]).toHaveLength(4);
      tops[0]!.slice(1).forEach((top, index) =>
        expect((top - tops[0]![index]!) * 3 / 4, `${grid} ${index}`).toBeCloseTo(linePt, 3));
    }
  }, 60_000);

  // The class of an unrecorded family, in every engine. Which families a host
  // has decides what each check can show: an absent one is judged everywhere.
  for (const engine of [chromium, firefox, webkit]) {
    it(`classes an unrecorded family by its installed face in ${engine.name()}`, async (test) => {
      if (!existsSync(engine.executablePath())) test.skip();
      const other = await engine.launch();
      try {
        const enginePage = await other.newPage();
        await enginePage.route('**/native-route.html', route => route.fulfill({
          contentType: 'text/html', body: '<!doctype html><body></body>',
        }));
        await enginePage.goto('http://127.0.0.1:6685/native-route.html');
        await enginePage.addScriptTag({ type: 'module', content: `
          import * as native from '/src/native-route-line-metrics.ts';
          window.native = native;
        ` });
        await enginePage.waitForFunction(() => 'native' in window, undefined, { timeout: 30_000 });
        const result = await enginePage.evaluate(async (absent) => {
          const { measureDocxNativeRouteLines } = (window as unknown as { native: Api }).native;
          const farEast = ['Hiragino Mincho ProN', 'MS Mincho', 'Noto Sans CJK JP'];
          const latin = ['Arial', 'Liberation Sans'];
          let probes = 0;
          for (const type of [CanvasRenderingContext2D, OffscreenCanvasRenderingContext2D]) {
            const measureText = type.prototype.measureText;
            type.prototype.measureText = function (text: string) {
              if (/[\u3042\u6f22\uac00]/u.test(text)) probes += 1;
              return measureText.call(this, text);
            };
          }
          // The absent family falls back to each of the others in turn.
          const requests = [...farEast, ...latin].flatMap(family => [
            { familyList: `"${family}", sans-serif`, weight: 400, style: 'normal' as const, family },
            { familyList: `"${absent}", "${family}", sans-serif`, weight: 700, style: 'normal' as const, family: absent },
          ]);
          const measure = async (unrecorded: boolean) => {
            // Released after every measurement, as a worker's document does.
            const { lines } = await measureDocxNativeRouteLines(requests.map(({ family, ...request }) =>
              ({ ...request, ...(unrecorded ? { unrecordedFamily: family } : {}) })), false);
            const counted = probes;
            probes = 0;
            return { probes: counted, lines: lines.map(line => line && { family: line.primaryFamily, farEast: line.farEast }) };
          };
          return { farEast, latin, recorded: await measure(false), first: await measure(true), again: await measure(true) };
        }, ABSENT);
        // A document that records every class measures no probe.
        expect(result.recorded.probes).toBe(0);
        expect(result.recorded.lines.every(line => line?.farEast === undefined)).toBe(true);
        [...result.farEast, ...result.latin].forEach((family, index) => {
          const [own, fallback] = result.first.lines.slice(index * 2, index * 2 + 2);
          // A family the host lacks, or finds under another name, is no evidence.
          if (own?.family === family) {
            expect(own.farEast, family).toBe(result.farEast.includes(family) ? true : undefined);
          }
          // A missing family never takes the class of the face that paints.
          if (fallback) expect(fallback.farEast, `fallback ${family}`).toBeUndefined();
        });
        // Judged once per realm: three probes in two fonts, for the control
        // and for each of five families.
        expect(result.first.probes).toBeLessThanOrEqual(3 * 2 * (1 + 5));
        expect(result.again).toEqual({ ...result.first, probes: 0 });
        if (!result.first.lines.some(line => line?.farEast)) test.skip();
      } finally {
        await other.close();
      }
    }, 60_000);
  }

  it('lays out an unrecorded installed family alike in main and worker mode', async (test) => {
    const family = await page.evaluate(async () => {
      const api = (window as unknown as { nativeRouteTest: Api }).nativeRouteTest;
      const names = ['Hiragino Mincho ProN', 'MS Mincho', 'Noto Sans CJK JP'];
      const { lines } = await api.measureDocxNativeRouteLines(names.map(name =>
        ({ familyList: `"${name}"`, weight: 400, style: 'normal' as const, unrecordedFamily: name })), false);
      return lines.find(line => line?.farEast)?.primaryFamily;
    });
    if (!family) test.skip();
    const bytes = Array.from(storeZip(documentParts([
      paragraph(run('\u3042\u6f22', family!)), paragraph(run('Hxg', family!)), paragraph(run('Hxg', family!)),
    ].join(''))));
    const recorded = Array.from(storeZip(documentParts([
      paragraph(run('\u3042\u6f22', family!)), paragraph(run('Hxg', family!)), paragraph(run('Hxg', family!)),
    ].join(''), family!)));
    const values = await page.evaluate(async (documents) => {
      const api = (window as unknown as { nativeRouteTest: Api }).nativeRouteTest;
      const results = [];
      for (const { bytes, mode } of documents) {
        const doc = await api.DocxDocument.load(new Uint8Array(bytes).buffer, { mode });
        try { results.push(await doc.collectPageRuns(0)); } finally { doc.destroy(); }
      }
      return results;
    }, [{ bytes, mode: 'main' as const }, { bytes, mode: 'worker' as const }, { bytes: recorded, mode: 'main' as const }]);
    expect(values[1]).toEqual(values[0]);
    // The lines a Far East record of the same face gives.
    expect(values[0]).toEqual(values[2]);
  }, 60_000);
});
