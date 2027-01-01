/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import { deck, R } from './test-support/synthetic-deck.js';
import { initSync, PptxArchive } from './wasm/pptx_parser.js';
import { collectSlideFontDemand } from './font-preload-demand.js';
import { pptxSlideFaceFamilies } from './font-requests.js';
import { renderSlide } from './renderer.js';
import type { Presentation } from './types';

// Issue #2619 across the parser/renderer boundary: the text of a p:sp painted
// by a:blipFill travels on the picture as `textShape`, and the real parser
// JSON must reach the TypeScript consumers that read slide shapes (font faces,
// glyph demand). Text with a picture bullet is declined by the parser, so no
// bullet image is fetched for it.

const PNG = Uint8Array.from(Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==',
  'base64',
));

const card = (pPr: string) => '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Card"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
  + '<p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="3200400" cy="1371600"/></a:xfrm>'
  + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip xmlns:r="${R}" r:embed="rIdM0"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>`
  + '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>'
  + `<a:p>${pPr}`
  + '<a:r><a:rPr lang="en-US" sz="2400"><a:latin typeface="Review Face"/></a:rPr><a:t>Caption</a:t></a:r></a:p>'
  + '</p:txBody></p:sp>';

const pictureBullet = `<a:pPr marL="342900" indent="-342900"><a:buBlip><a:blip xmlns:r="${R}" r:embed="rIdM1"/></a:buBlip></a:pPr>`;

function parse(pPr = ''): Presentation {
  const archive = new PptxArchive(deck(card(pPr), new Map([['image1.png', PNG], ['image2.png', PNG]])));
  try {
    return JSON.parse(new TextDecoder().decode(archive.parse())) as Presentation;
  } finally {
    archive.free();
  }
}

function canvas(): HTMLCanvasElement {
  const noop = () => {};
  const context = new Proxy({
    font: '10px serif', fillStyle: '', strokeStyle: '', globalAlpha: 1, lineWidth: 1, letterSpacing: '0px',
    measureText: (text: string) => ({ width: text.length * 5, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxLeft: 0, actualBoundingBoxRight: text.length * 5 }),
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0, isIdentity: true }),
    getLineDash: () => [],
    createLinearGradient: () => ({ addColorStop: noop }),
    createRadialGradient: () => ({ addColorStop: noop }),
    createPattern: () => null,
  } as Record<string | symbol, unknown>, {
    get: (target, key) => key in target ? target[key] : noop,
    set: (target, key, value) => { target[key] = value; return true; },
  });
  return { width: 0, height: 0, style: {}, offsetWidth: 960, getContext: () => context } as unknown as HTMLCanvasElement;
}

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/pptx_parser_bg.wasm', import.meta.url)) });
});

describe('picture-filled p:sp text from the real parser (#2619)', () => {
  it('is a tagged shape on the picture', () => {
    const element = parse().slides[0]!.elements[0]!;
    expect(element.type).toBe('picture');
    if (element.type !== 'picture') return;
    expect(element.textShape?.type).toBe('shape');
  });

  it('reaches the font collector and the finite glyph demand', () => {
    const slide = parse().slides[0]!;
    expect(pptxSlideFaceFamilies(slide, null, null)).toContain('Review Face');
    const demand = collectSlideFontDemand(slide, new Set(), Number.MAX_SAFE_INTEGER);
    expect(demand).not.toBe('all');
    if (demand === 'all') return;
    for (const ch of 'Caption') expect(new Set(demand).has(ch.codePointAt(0)!), ch).toBe(true);
  });

  it('declines text with a picture bullet: the picture alone, and no bullet fetch', async () => {
    const pres = parse(pictureBullet);
    const element = pres.slides[0]!.elements[0]!;
    expect(element.type).toBe('picture');
    if (element.type !== 'picture') return;
    expect(element.textShape).toBeUndefined();
    const fetchImage = vi.fn(async (_path: string, _mime: string) => new Blob([PNG], { type: 'image/png' }));
    await renderSlide(canvas(), pres.slides[0]!, pres.slideWidth, pres.slideHeight, { width: 960, dpr: 1, fetchImage });
    expect(fetchImage.mock.calls.map(([path]) => path)).not.toContain('ppt/media/image2.png');
  });
});
