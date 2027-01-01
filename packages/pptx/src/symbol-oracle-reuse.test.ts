/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
import { createSymbolFaceOracleCache } from '@silurus/ooxml-core';
import { deck, para, run, textBox } from './test-support/synthetic-deck.js';
import { initSync, PptxArchive } from './wasm/pptx_parser.js';
import { renderSlideWithEmbeddedFonts } from './renderer.js';
import type { Presentation } from './types';

// The symbol oracle of a presentation (main and worker) is kept across its
// slide renders while the realm's faces are unchanged: each authored symbol
// code is judged by the route sentinels once, not once per render.

const SENTINEL_A = '"__ooxml_route_sentinel_a_6d2e91__"';
const SENTINEL_B = '"__ooxml_route_sentinel_b_6d2e91__"';

/** A realm whose route sentinels are loaded: a sentinel draws every
 * character at its own geometry (route-sentinels.ts); no named family of
 * the deck is installed. Records the sentinel-terminated probes of U+F0B7. */
function realm(faces: { status: string }[]) {
  const probes: string[] = [];
  const canvas = (): unknown => {
    let font = '10px serif';
    const metric = (text: string) => {
      const px = Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
      const scale = px / 1024;
      const last = font.slice(font.lastIndexOf(', ') >= 0 ? font.lastIndexOf(', ') + 2 : font.indexOf('px ') + 3);
      const sentinel = last === SENTINEL_A ? [512, 8192, 716, 204] : last === SENTINEL_B ? [768, 9216, 614, 307] : null;
      if (sentinel) {
        if (text === '') probes.push(font);
        return { width: sentinel[0]! * scale, actualBoundingBoxAscent: sentinel[1]! * scale,
          fontBoundingBoxAscent: sentinel[2]! * scale, fontBoundingBoxDescent: sentinel[3]! * scale,
          actualBoundingBoxDescent: 0, actualBoundingBoxLeft: 0, actualBoundingBoxRight: sentinel[0]! * scale };
      }
      return { width: [...text].length * px * 0.5, actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2,
        fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2, actualBoundingBoxLeft: 0,
        actualBoundingBoxRight: [...text].length * px * 0.5 };
    };
    const noop = () => {};
    const element: Record<string, unknown> = { width: 1, height: 1, style: {}, ownerDocument: { fonts: faces, createElement: canvas } };
    const ctx = new Proxy({
      canvas: element,
      get font() { return font; },
      set font(value: string) { font = value; },
      direction: 'ltr',
      letterSpacing: '0px',
      measureText: metric,
      createLinearGradient: () => ({ addColorStop: noop }),
      createRadialGradient: () => ({ addColorStop: noop }),
      createPattern: () => null,
      getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0, isIdentity: true }),
      getLineDash: () => [],
      getImageData: (_x: number, _y: number, w: number, h: number) => ({ data: new Uint8ClampedArray(Math.max(0, w * h * 4)) }),
    } as Record<string | symbol, unknown>, {
      get(target, key) { return key in target ? target[key] : noop; },
      set(target, key, value) { target[key] = value; return true; },
    });
    element.getContext = () => ctx;
    return element;
  };
  return { canvas, probes };
}

let pres: Presentation;
beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/pptx_parser_bg.wasm', import.meta.url)) });
  const archive = new PptxArchive(deck(textBox(para(run('Item'),
    '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="Symbol"/><a:buChar char=""/></a:pPr>'))));
  try {
    pres = JSON.parse(new TextDecoder().decode(archive.parse())) as Presentation;
  } finally {
    archive.free();
  }
});

describe('PPTX symbol oracle across slide renders', () => {
  const renderSlides = async (count: number, symbolFaces?: ReturnType<typeof createSymbolFaceOracleCache>,
    faces: { status: string }[] = []) => {
    const { canvas, probes } = realm(faces);
    for (let index = 0; index < count; index++) {
      await renderSlideWithEmbeddedFonts(canvas() as HTMLCanvasElement, pres.slides[0]!, pres.slideWidth, pres.slideHeight, {
        width: 320, dpr: 1, majorFont: pres.majorFont, minorFont: pres.minorFont,
        ...(symbolFaces ? { symbolFaces } : {}),
      } as never);
    }
    return probes.length;
  };

  it('judges a symbol bullet once for five slides, and again once the faces change', async () => {
    const once = await renderSlides(1);
    expect(once).toBeGreaterThan(0);
    // Without the presentation's cache every render probes again.
    expect(await renderSlides(5)).toBe(5 * once);
    const faces = [{ status: 'loaded' }];
    const cache = createSymbolFaceOracleCache();
    expect(await renderSlides(5, cache, faces)).toBe(once);
    // A face that finished loading, or a face added, is a new font snapshot.
    const { canvas, probes } = realm(faces);
    const again = async () => {
      await renderSlideWithEmbeddedFonts(canvas() as HTMLCanvasElement, pres.slides[0]!, pres.slideWidth, pres.slideHeight,
        { width: 320, dpr: 1, symbolFaces: cache } as never);
      return probes.length;
    };
    expect(await again()).toBe(0);
    faces[0]!.status = 'unloaded';
    expect(await again()).toBe(once);
    faces.push({ status: 'loaded' });
    expect(await again()).toBe(2 * once);
    expect(await again()).toBe(2 * once);
    // A rewritten descriptor too (matching, or shaping).
    (faces[1] as { unicodeRange?: string }).unicodeRange = 'U+0-7F';
    expect(await again()).toBe(3 * once);
    (faces[1] as { featureSettings?: string }).featureSettings = '"ss01"';
    expect(await again()).toBe(4 * once);
  });

  it('judges afresh through a disposed cache (its presentation destroyed)', async () => {
    const once = await renderSlides(1);
    const cache = createSymbolFaceOracleCache();
    const faces = [{ status: 'loaded' }];
    expect(await renderSlides(3, cache, faces)).toBe(once);
    cache.dispose();
    // No kept oracle or face snapshot remains: each render probes again.
    expect(await renderSlides(3, cache, faces)).toBe(3 * once);
  });

  it('never keeps a verdict across an await of the render that took the oracle', async () => {
    const faces: { status: string }[] = [];
    const { canvas, probes } = realm(faces);
    const oracle = createSymbolFaceOracleCache().oracleFor(
      (canvas() as HTMLCanvasElement).getContext('2d') as CanvasRenderingContext2D);
    const font = '400 20px "Symbol"';
    expect(oracle.draws('\uf0b7', font)).toBe(false);
    const judged = probes.length;
    expect(judged).toBeGreaterThan(0);
    // A face loads while the render awaits (an image decode): its next step
    // judges against the new faces, not the verdicts taken before.
    faces.push({ status: 'loaded' });
    await Promise.resolve();
    oracle.draws('\uf0b7', font);
    expect(probes.length).toBe(2 * judged);
  });
});

describe('realm faces of a presentation', () => {
  it('stay one object while the faces are unchanged, across renders', async () => {
    const reads = { ranges: 0 };
    const face = (status: string) => ({ status, family: 'Face', weight: '400', get unicodeRange() { reads.ranges += 1; return 'U+0-10FFFF'; } });
    const faces = [face('unloaded'), face('loaded')];
    const { canvas } = realm(faces);
    const cache = createSymbolFaceOracleCache();
    const render = () => cache.oracleFor((canvas() as HTMLCanvasElement).getContext('2d') as CanvasRenderingContext2D);
    const first = render();
    const state = first.faces();
    expect(state).toBeDefined();
    const recorded = reads.ranges;
    // No later step or render serializes the ranges again.
    await Promise.resolve();
    expect(first.faces()).toBe(state);
    expect(render().faces()).toBe(state);
    expect(reads.ranges).toBe(recorded);
    // A face that finished loading, within the same render.
    faces[0]!.status = 'loaded';
    await Promise.resolve();
    const loaded = first.faces();
    expect(loaded).toBeDefined();
    expect(loaded).not.toBe(state);
    // A rewritten descriptor, by the next render.
    faces[1]!.weight = '700';
    expect(render().faces()).not.toBe(loaded);
    faces.push(face('loaded'));
    const added = render().faces();
    expect(added).toBeDefined();
    cache.dispose();
    expect(render().faces()).toBeUndefined();
  });
});
