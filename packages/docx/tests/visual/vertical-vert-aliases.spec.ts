// OpenType `vert` through FontFace aliases (core fonts/vert-feature-aliases.ts):
// the route of an engine that ignores the element `font-feature-settings`
// route (Firefox). Chromium keeps the element route and WebKit applies
// neither, so both must register nothing and paint as before.
import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';
import { storeZip } from '../../src/conformance/generate.js';

// Synthetic faces (scripts/generate-fixture-font.py) for 「」（）: `vert`
// alternates of the same advance, of twice the advance, and none.
const fixture = (name: string): number[] => [...readFileSync(
  new URL(`../../../../tests/fixtures/fonts/${name}.ttf`, import.meta.url))];
const VERT = fixture('ooxml-fixture-vert');
const VERT_WIDE = fixture('ooxml-fixture-vert-wide');
const NO_VERT = fixture('ooxml-fixture-novert');
const BRACKETS = '「」（）';
const PAGE = '/tests/visual/vertical-vert-feature.html';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const encoder = new TextEncoder();

/** One section whose text uses one embedded face (§17.8.3.3) in `slot`. The
 * part is stored as plain font data (`.ttf` name, so no §17.8.1
 * de-obfuscation). */
function embeddedDocx(options: {
  readonly font: number[];
  readonly text: string;
  readonly vertical: boolean;
  readonly slot?: 'embedRegular' | 'embedBold';
  readonly family?: string;
}): Uint8Array {
  const xml = (body: string) => encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${body}`);
  const family = options.family ?? 'Vert Embedded';
  const run = `<w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}" w:eastAsia="${family}"/>`
    + `<w:sz w:val="72"/></w:rPr><w:t>${options.text}</w:t></w:r>`;
  return storeZip(new Map([
    ['[Content_Types].xml', xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Default Extension="ttf" ContentType="application/x-font-ttf"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>'
      + '</Types>')],
    ['_rels/.rels', xml(`<Relationships xmlns="${PKG_RELS}">`
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
      + '</Relationships>')],
    ['word/_rels/document.xml.rels', xml(`<Relationships xmlns="${PKG_RELS}">`
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>'
      + '</Relationships>')],
    ['word/fontTable.xml', xml(`<w:fonts xmlns:w="${W}" xmlns:r="${R}"><w:font w:name="${family}">`
      + `<w:${options.slot ?? 'embedRegular'} r:id="rId1" w:fontKey="{00000000-0000-0000-0000-000000000000}"/></w:font></w:fonts>`)],
    ['word/_rels/fontTable.xml.rels', xml(`<Relationships xmlns="${PKG_RELS}">`
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.ttf"/>'
      + '</Relationships>')],
    ['word/fonts/font1.ttf', new Uint8Array(options.font)],
    ['word/document.xml', xml(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>`
      + `<w:p>${run}</w:p>`
      + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
      + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
      + `${options.vertical ? '<w:textDirection w:val="tbRl"/>' : ''}</w:sectPr></w:body></w:document>`)],
  ]));
}

async function serve(page: Page, files: Record<string, Uint8Array>): Promise<void> {
  for (const [name, bytes] of Object.entries(files)) {
    await page.route(`**/generated/${name}`, (route) => route.fulfill({
      status: 200, contentType: 'application/octet-stream', body: Buffer.from(bytes),
    }));
  }
}

/** Page helpers shared by the document cases, installed as `window.vertTest`. */
async function installHelpers(page: Page): Promise<void> {
  await page.evaluate(async (brackets) => {
    const { DocxDocument } = await import('/src/index.ts');
    const canvas = document.querySelector('#subject') as HTMLCanvasElement;
    const privateFaces = () => [...document.fonts].filter((face) => face.family.startsWith('ooxml-vert-'));
    Object.assign(window, {
      vertTest: {
        privateFaces,
        load: (name: string) => DocxDocument.load(`/generated/${name}`, { mode: 'main' }),
        /** Render page 0 and report its pixels and the shorthand of every
         * bracket fill on the page canvas (reference-em paint included; the
         * probe draws on its own canvases). */
        async render(doc: { renderPage(canvas: HTMLCanvasElement, page: number, options: object): Promise<void> }) {
          const fills: string[] = [];
          const fillText = CanvasRenderingContext2D.prototype.fillText;
          CanvasRenderingContext2D.prototype.fillText = function (
            this: CanvasRenderingContext2D, value: string, ...rest: [number, number, number?]
          ) {
            if (this.canvas === canvas && [...brackets].includes(value)) fills.push(this.font);
            return fillText.call(this, value, ...rest);
          };
          try {
            await doc.renderPage(canvas, 0, { width: 595, dpr: 1 });
          } finally {
            CanvasRenderingContext2D.prototype.fillText = fillText;
          }
          const data = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data;
          let hash = 0x811c9dc5;
          let ink = 0;
          for (let i = 0; i < data.length; i += 1) {
            hash = Math.imul(hash ^ data[i]!, 0x01000193);
            if (i % 4 === 0 && data[i]! < 128) ink += 1;
          }
          return { fills, aliased: fills.filter((font) => font.includes('ooxml-vert-')).length, hash: hash >>> 0, ink };
        },
      },
    });
  }, BRACKETS);
}

test('the alias route is taken only where the descriptor applies and the element route does not', async ({ page, browserName }) => {
  await page.goto(PAGE);
  // A host rule cannot make the element route look absent.
  await page.addStyleTag({ content: 'canvas { font-feature-settings: normal !important; }' });
  const result = await page.evaluate(async () => {
    const { vertAliasRouteApplies } = await import('/src/test-support/vert-feature-aliases.test-support.ts');
    const before = document.fonts.size;
    const applies = await vertAliasRouteApplies();
    return { applies, again: await vertAliasRouteApplies(), left: document.fonts.size - before };
  });
  expect(result).toEqual({ applies: browserName === 'firefox', again: browserName === 'firefox', left: 0 });
});

test('a main-mode vertical DOCX paints its embedded face with vert through retained paint', async ({ page, browserName }) => {
  await serve(page, { 'vertical.docx': embeddedDocx({ font: VERT, text: BRACKETS + BRACKETS, vertical: true }) });
  await page.goto(PAGE);
  await installHelpers(page);
  const result = await page.evaluate(async () => {
    const t = (window as never as { vertTest: any }).vertTest;
    const facesBefore = document.fonts.size;
    const doc = await t.load('vertical.docx');
    const twins = t.privateFaces().map((face: FontFace) => [
      face.family.replace(/^ooxml-vert-[0-9a-f]+-/, ''), face.featureSettings, face.status,
    ]);
    const painted = await t.render(doc);
    // Draw a bracket with the shorthand paint selected and with the `off`
    // twin in its place: the descriptor must be what changes the glyph.
    let glyphChanged = false;
    const selected = painted.fills.find((font: string) => font.includes('ooxml-vert-'));
    if (selected) {
      const scratch = document.createElement('canvas');
      scratch.width = 200;
      scratch.height = 200;
      const ctx = scratch.getContext('2d', { willReadFrequently: true })!;
      const raster = (font: string) => {
        ctx.clearRect(0, 0, 200, 200);
        ctx.font = font.replace(/\d+(\.\d+)?px/, '120px');
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText('「', 100, 100);
        return Array.from(ctx.getImageData(0, 0, 200, 200).data.filter((_, i) => i % 4 === 3));
      };
      const on = raster(selected);
      const off = raster(selected.replace(/(ooxml-vert-[0-9a-f]+-\d+)-on/, '$1-off'));
      glyphChanged = on.some((value, index) => value !== off[index]);
    }
    doc.destroy();
    return {
      twins, fills: painted.fills.length, aliased: painted.aliased, ink: painted.ink, glyphChanged,
      twinsAfterDestroy: t.privateFaces().length, facesLeft: document.fonts.size - facesBefore,
    };
  });

  // WebKit has no route: the brackets paint as their UAX #50 fallbacks.
  expect(result.fills).toBe(browserName === 'webkit' ? 0 : 8);
  expect(result.ink).toBeGreaterThan(0);
  expect(result.twinsAfterDestroy).toBe(0);
  expect(result.facesLeft).toBe(0);
  if (browserName === 'firefox') {
    expect(result.twins).toEqual([['1-off', 'normal', 'loaded'], ['1-on', '"vert"', 'loaded']]);
    // Every bracket fill selected the `on` twin, and it selects the vert glyph.
    expect(result.aliased).toBe(8);
    expect(result.glyphChanged).toBe(true);
  } else {
    // Chromium selects vert through the element route; WebKit has no route.
    // Neither registers a face or paints through one.
    expect(result.twins).toEqual([]);
    expect(result.aliased).toBe(0);
  }
});

test('no face is registered for a document whose vertical text cannot use one', async ({ page }) => {
  await serve(page, {
    // A vertical section without a character `vert` may replace.
    'no-candidate.docx': embeddedDocx({ font: VERT, text: 'abc', vertical: true }),
    // An embedded face without a `vert` feature.
    'no-feature.docx': embeddedDocx({ font: NO_VERT, text: BRACKETS, vertical: true }),
    // No vertical layout.
    'horizontal.docx': embeddedDocx({ font: VERT, text: BRACKETS, vertical: false }),
    // A vertical section without text; only the embedded family's name, in
    // the font table and the run properties, holds a bracket.
    'name-only.docx': embeddedDocx({ font: VERT, text: '', vertical: true, family: 'Actual「Metadata' }),
  });
  await page.goto(PAGE);
  await installHelpers(page);
  const result = await page.evaluate(async () => {
    const t = (window as never as { vertTest: any }).vertTest;
    const counts: Record<string, number> = {};
    for (const name of ['no-candidate.docx', 'no-feature.docx', 'horizontal.docx', 'name-only.docx']) {
      const doc = await t.load(name);
      await t.render(doc);
      counts[name] = t.privateFaces().length;
      doc.destroy();
    }
    return counts;
  });
  expect(result).toEqual({ 'no-candidate.docx': 0, 'no-feature.docx': 0, 'horizontal.docx': 0, 'name-only.docx': 0 });
});

test('another document under the same authored family leaves a laid-out vertical document unchanged', async ({ page, browserName }) => {
  await serve(page, {
    'vertical.docx': embeddedDocx({ font: VERT, text: BRACKETS + BRACKETS, vertical: true }),
    // The same family, with another face in the bold slot, laid out horizontally.
    'other-bold.docx': embeddedDocx({ font: VERT_WIDE, text: BRACKETS, vertical: false, slot: 'embedBold' }),
    // A second vertical document with the same embedded face.
    'vertical-again.docx': embeddedDocx({ font: VERT, text: BRACKETS + BRACKETS, vertical: true }),
  });
  await page.goto(PAGE);
  await installHelpers(page);
  const result = await page.evaluate(async () => {
    const t = (window as never as { vertTest: any }).vertTest;
    const first = await t.load('vertical.docx');
    const alone = await t.render(first);
    const other = await t.load('other-bold.docx');
    const withOther = await t.render(first);
    const again = await t.load('vertical-again.docx');
    const twinsWithBoth = t.privateFaces().length;
    const second = await t.render(again);
    const withBoth = await t.render(first);
    other.destroy();
    again.destroy();
    const afterOthers = await t.render(first);
    const twinsAfterOthers = t.privateFaces().length;
    first.destroy();
    return {
      alone, withOther, withBoth, afterOthers, second, twinsWithBoth, twinsAfterOthers,
      twinsAfterAll: t.privateFaces().length,
    };
  });

  const aliased = browserName === 'firefox' ? 8 : 0;
  expect(result.alone.aliased).toBe(aliased);
  expect(result.alone.ink).toBeGreaterThan(0);
  for (const later of [result.withOther, result.withBoth, result.afterOthers]) {
    expect(later.hash).toBe(result.alone.hash);
    expect(later.aliased).toBe(aliased);
  }
  // The second vertical document sees a foreign bold face under its family,
  // which its regular text does not use: it selects its own twins.
  expect(result.second.hash).toBe(result.alone.hash);
  expect(result.second.aliased).toBe(aliased);
  expect(result.twinsWithBoth).toBe(browserName === 'firefox' ? 4 : 0);
  expect(result.twinsAfterOthers).toBe(browserName === 'firefox' ? 2 : 0);
  expect(result.twinsAfterAll).toBe(0);
});

test('a face that only shares a name is never taken for a vert alternate', async ({ page, browserName }) => {
  await page.goto(PAGE);
  const result = await page.evaluate(async ({ vert, noVert, wide }) => {
    const {
      bindVertAliasSession, createVertAliasSession, registerEmbeddedFonts, unregisterEmbeddedFonts,
      verticalVertGlyphReachable,
    } = await import('/src/test-support/vert-feature-aliases.test-support.ts');
    const canvas = document.querySelector('#subject') as HTMLCanvasElement;
    const ctx = canvas.getContext('2d')!;
    const cp = '「'.codePointAt(0)!;
    const loaded = async (family: string, bytes: number[], descriptors: FontFaceDescriptors = {}) => {
      const face = new FontFace(family, new Uint8Array(bytes).buffer, descriptors);
      await face.load();
      return face;
    };
    const reachable = (font: string) => {
      ctx.font = font;
      return verticalVertGlyphReachable(ctx, cp);
    };
    const report: Record<string, boolean> = {};
    // The session reads the set once per synchronous unit of work; a page
    // changes its fonts in a task of its own.
    const nextUnit = () => Promise.resolve();

    // A session forced in every engine, so each one judges the same faces.
    const session = createVertAliasSession(document.fonts);
    const unbind = bindVertAliasSession(canvas, session);
    const held = await registerEmbeddedFonts(
      [{ family: 'Named', bytes: new Uint8Array(vert), odttf: false, weight: 'normal', style: 'normal' }],
      undefined, { vertAliases: session },
    );
    await session.ready(held);
    const on = [...document.fonts].find((face) => /^ooxml-vert-.*-on$/.test(face.family))!;
    report.clean = reachable('100px Named');

    // A loaded page face under the private `on` name reports no event.
    const intruder = await loaded(on.family, wide, { weight: 'bold' });
    document.fonts.add(intruder);
    await nextUnit();
    report.intruderRegular = reachable('100px Named');
    report.intruderBold = reachable('bold 100px Named');
    document.fonts.delete(intruder);
    await nextUnit();
    report.afterIntruder = reachable('100px Named');

    // A loaded page face under the authored name takes bold text: the twins
    // no longer stand for the face that text uses.
    const foreign = await loaded('Named', wide, { weight: 'bold' });
    document.fonts.add(foreign);
    await nextUnit();
    report.foreignRegular = reachable('100px Named');
    report.foreignBold = reachable('bold 100px Named');
    document.fonts.delete(foreign);
    await nextUnit();
    report.afterForeign = reachable('bold 100px Named');

    session.release();
    report.released = reachable('100px Named');
    unbind();
    unregisterEmbeddedFonts(held);

    // A face without the feature has no twin for a page face to stand in for.
    const plain = createVertAliasSession(document.fonts);
    const unbindPlain = bindVertAliasSession(canvas, plain);
    const heldPlain = await registerEmbeddedFonts(
      [{ family: 'Plain', bytes: new Uint8Array(noVert), odttf: false, weight: 'normal', style: 'normal' }],
      undefined, { vertAliases: plain },
    );
    await plain.ready(heldPlain);
    const twins = [...document.fonts].filter((face) => face.family.startsWith('ooxml-vert-')).length;
    report.plain = reachable('100px Plain');
    plain.release();
    unbindPlain();
    unregisterEmbeddedFonts(heldPlain);
    return { report, twins };
  }, { vert: VERT, noVert: NO_VERT, wide: VERT_WIDE });

  // WebKit applies no descriptor: its twins never differ, whatever is added.
  const descriptor = browserName !== 'webkit';
  // Chromium, outside the session, selects vert through the element route.
  const element = browserName === 'chromium';
  expect(result.twins).toBe(0);
  expect(result.report).toEqual({
    clean: descriptor,
    // The polluted private family is not used; Chromium's own route remains.
    intruderRegular: element,
    intruderBold: element,
    afterIntruder: descriptor,
    foreignRegular: descriptor,
    // The twins (synthetic bold of the regular face) do not paint what the
    // authored shorthand paints (the page's bold face).
    foreignBold: false,
    afterForeign: descriptor,
    released: element,
    plain: false,
  });
});

test('a vert alternate of another advance sets the same vertical cell in both routes', async ({ page, browserName }) => {
  await page.goto(PAGE);
  const result = await page.evaluate(async (wide) => {
    const {
      bindVertAliasSession, createVertAliasSession, measureVerticalVertGlyph, registerEmbeddedFonts,
      unregisterEmbeddedFonts, vertAliasRouteApplies, verticalVertGlyphReachable,
    } = await import('/src/test-support/vert-feature-aliases.test-support.ts');
    const canvas = document.querySelector('#subject') as HTMLCanvasElement;
    const ctx = canvas.getContext('2d')!;
    // As a document does: a session only where the realm takes the alias route.
    const session = await vertAliasRouteApplies() ? createVertAliasSession(document.fonts) : null;
    const unbind = session ? bindVertAliasSession(canvas, session) : undefined;
    const held = await registerEmbeddedFonts(
      [{ family: 'Wide', bytes: new Uint8Array(wide), odttf: false, weight: 'normal', style: 'normal' }],
      undefined, session ? { vertAliases: session } : {},
    );
    await session?.ready(held);
    ctx.font = '100px Wide';
    const plain = ctx.measureText('「').width;
    const reachable = verticalVertGlyphReachable(ctx, '「'.codePointAt(0)!);
    const cell = reachable ? measureVerticalVertGlyph(ctx, '「').cellAdvancePx : null;
    const fontAfter = ctx.font;
    session?.release();
    unbind?.();
    unregisterEmbeddedFonts(held);
    return { plain, reachable, cell, fontAfter };
  }, VERT_WIDE);

  expect(result.plain).toBe(100);
  expect(result.fontAfter).toBe('100px Wide');
  if (browserName === 'webkit') {
    expect(result.reachable).toBe(false);
  } else {
    // Chromium (element route) and Firefox (alias) measure the alternate.
    expect(result.reachable).toBe(true);
    expect(result.cell).toBe(200);
  }
});
