/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
import { createSymbolFaceOracleCache } from '@silurus/ooxml-core';
import { parseFamilyList, SENTINELS, SENTINEL_UPM } from '@silurus/ooxml-core/internal/font-sources';
import { deck, para, run, textBox } from './test-support/synthetic-deck.js';
import { initSync, PptxArchive } from './wasm/pptx_parser.js';
import { renderSlideWithEmbeddedFonts } from './renderer.js';
import type { Presentation } from './types';

// Which face paints a text is asked with measurements that end in a route
// sentinel. A presentation's renders ask once while the realm's font faces are
// unchanged; the count, not the time, is checked here.

/** `lacks`: whether an installed family has no glyph for a character.
 *  `sentinels` false: a realm where they never load, such as a Node canvas. */
function realm(faces: { status: string }[], lacks = (_family: string, _character: string) => false, sentinels = true) {
  const count = { sentinel: 0, checks: 0 };
  const canvas = (): unknown => {
    let font = '10px serif';
    const measureText = (text: string) => {
      const size = Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
      const families = (parseFamilyList(font.slice(font.indexOf('px ') + 3)) ?? []).map((entry) => entry.name);
      const last = SENTINELS.find((sentinel) => sentinel.family === families.at(-1));
      if (last && families.length > 1) count.sentinel += 1;
      if (last && families.length === 1 && text === 'A') count.checks += 1;
      // Every family but a sentinel is installed.
      const missing = [...text].filter((character) =>
        families.every((family) => family === last?.family || lacks(family, character))).length;
      const lead = sentinels && missing > 0 ? last : undefined;
      const width = (missing * (lead ? lead.advance / SENTINEL_UPM : 0.5) + ([...text].length - missing) * 0.5) * size;
      return {
        width, actualBoundingBoxLeft: 0, actualBoundingBoxRight: width,
        actualBoundingBoxAscent: (lead ? lead.inkUp / SENTINEL_UPM : 0.7) * size,
        actualBoundingBoxDescent: (lead ? lead.inkDown / SENTINEL_UPM : 0.1) * size,
        fontBoundingBoxAscent: (lead ? lead.ascent / SENTINEL_UPM : 0.8) * size,
        fontBoundingBoxDescent: (lead ? lead.descent / SENTINEL_UPM : 0.2) * size,
      };
    };
    const noop = () => {};
    const element: Record<string, unknown> = {
      width: 1, height: 1, style: {}, ownerDocument: { fonts: faces, createElement: canvas },
    };
    const ctx = new Proxy({
      canvas: element, get font() { return font; }, set font(value: string) { font = value; },
      direction: 'ltr', letterSpacing: '0px', measureText,
      createLinearGradient: () => ({ addColorStop: noop }), createRadialGradient: () => ({ addColorStop: noop }),
      createPattern: () => null, getLineDash: () => [],
      getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0, isIdentity: true }),
      getImageData: (_x: number, _y: number, w: number, h: number) => ({ data: new Uint8ClampedArray(Math.max(0, w * h * 4)) }),
    } as Record<string | symbol, unknown>, {
      get(target, key) { return key in target ? target[key] : noop; },
      set(target, key, value) { target[key] = value; return true; },
    });
    element.getContext = () => ctx;
    return element;
  };
  return { canvas, count };
}

function parse(text: string): Presentation {
  const archive = new PptxArchive(deck(textBox(para(run(text)))));
  try {
    return JSON.parse(new TextDecoder().decode(archive.parse())) as Presentation;
  } finally {
    archive.free();
  }
}

function renderOnce(canvas: () => unknown, pres: Presentation, symbolFaces?: ReturnType<typeof createSymbolFaceOracleCache>) {
  return renderSlideWithEmbeddedFonts(canvas() as HTMLCanvasElement, pres.slides[0]!, pres.slideWidth, pres.slideHeight, {
    width: 320, dpr: 1, majorFont: pres.majorFont, minorFont: pres.minorFont, ...(symbolFaces ? { symbolFaces } : {}),
  } as never);
}

let pres: Presentation;
beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/pptx_parser_bg.wasm', import.meta.url)) });
  pres = parse('Several words of Latin text');
});

describe('line faces across slide renders', () => {
  it('are proven once per presentation, and again once a face finishes loading', async () => {
    const faces = [{ status: 'loading', family: 'Other Face', style: 'normal', weight: '400' }];
    const { canvas, count } = realm(faces);
    const render = async (symbolFaces?: ReturnType<typeof createSymbolFaceOracleCache>) => {
      const before = count.sentinel;
      await renderOnce(canvas, pres, symbolFaces);
      return count.sentinel - before;
    };
    const once = await render();
    expect(once).toBeGreaterThan(0);
    const cache = createSymbolFaceOracleCache();
    expect(await render(cache)).toBe(once);
    expect(await render(cache)).toBe(0);
    faces[0]!.status = 'loaded';
    expect(await render(cache)).toBe(once);
    expect(await render(cache)).toBe(0);
    // Another presentation, or a destroyed one, asks for itself.
    expect(await render(createSymbolFaceOracleCache())).toBe(once);
    cache.dispose();
    expect(await render(cache)).toBe(once);
  });

  it('are proven for the East Asian letters of a run together', async () => {
    const letters = (count: number) => String.fromCodePoint(...Array.from({ length: count }, (_, index) => 0x4e00 + 7 * index));
    const asked = async (text: string, lacks?: (family: string, character: string) => boolean) => {
      const { canvas, count } = realm([], lacks);
      await renderOnce(canvas, parse(text), createSymbolFaceOracleCache());
      return count.sentinel;
    };
    const few = await asked(letters(3));
    expect(few).toBeGreaterThan(0);
    expect(await asked(letters(200))).toBe(few);
    // A face that lacks one of them is asked about parts of the run, not
    // about every letter.
    const rare = letters(200)[137]!;
    let first: string | undefined;
    const lacking = await asked(letters(200), (family, character) => character === rare && family === (first ??= family));
    expect(lacking).toBeGreaterThan(few);
    expect(lacking).toBeLessThan(200);
  });

  it('are not asked again where the sentinels do not load', async () => {
    const { canvas, count } = realm([], undefined, false);
    const cache = createSymbolFaceOracleCache();
    const deckOf = parse('Several words of Latin text \u4e00\u4e8c\u4e09');
    await renderOnce(canvas, deckOf, cache);
    // The symbol verdicts ask for themselves.
    expect(count.checks).toBeLessThanOrEqual(2);
    const before = count.checks;
    await renderOnce(canvas, deckOf, cache);
    expect(count.checks).toBe(before);
    expect(count.sentinel).toBe(0);
  });
});
