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

function realm(faces: { status: string }[]) {
  const count = { sentinel: 0 };
  const canvas = (): unknown => {
    let font = '10px serif';
    const measureText = (text: string) => {
      const size = Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
      const families = (parseFamilyList(font.slice(font.indexOf('px ') + 3)) ?? []).map((entry) => entry.name);
      const last = SENTINELS.find((sentinel) => sentinel.family === families.at(-1));
      if (last && families.length > 1) count.sentinel += 1;
      // Every family but a sentinel is installed and draws everything.
      const lead = families.length === 1 ? last : undefined;
      const width = [...text].length * (lead ? lead.advance / SENTINEL_UPM : 0.5) * size;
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

let pres: Presentation;
beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/pptx_parser_bg.wasm', import.meta.url)) });
  const archive = new PptxArchive(deck(textBox(para(run('Several words of Latin text')))));
  try {
    pres = JSON.parse(new TextDecoder().decode(archive.parse())) as Presentation;
  } finally {
    archive.free();
  }
});

describe('line faces across slide renders', () => {
  it('are proven once per presentation, and again once a face finishes loading', async () => {
    const faces = [{ status: 'loading', family: 'Other Face', style: 'normal', weight: '400' }];
    const { canvas, count } = realm(faces);
    const render = async (symbolFaces?: ReturnType<typeof createSymbolFaceOracleCache>) => {
      const before = count.sentinel;
      await renderSlideWithEmbeddedFonts(canvas() as HTMLCanvasElement, pres.slides[0]!, pres.slideWidth, pres.slideHeight, {
        width: 320, dpr: 1, majorFont: pres.majorFont, minorFont: pres.minorFont, ...(symbolFaces ? { symbolFaces } : {}),
      } as never);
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
});
