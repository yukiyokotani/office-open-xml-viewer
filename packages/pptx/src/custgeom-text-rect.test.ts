/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
import { deck } from './test-support/synthetic-deck.js';
import { initSync, PptxArchive } from './wasm/pptx_parser.js';
import { renderSlide, type PptxTextRunInfo } from './renderer.js';
import type { Presentation, ShapeElement } from './types';

// Issue #2634: ECMA-376 §20.1.9.22 `a:custGeom/a:rect` is the text rectangle of
// a custom-geometry shape, with its l/t/r/b guide references resolved against
// the shape's guides. Text is laid out in it (then inset by lIns/tIns/…), the
// same way a preset's text rectangle (§20.1.9.21) already works.

const SLIDE_W = 9144000;
const OFF_X = 914400;
const OFF_Y = 914400;
const CX = 3657600;
const CY = 2743200;

const shape = (rect: string, xfrm = '') => '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Custom"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
  + `<p:spPr><a:xfrm${xfrm}><a:off x="${OFF_X}" y="${OFF_Y}"/><a:ext cx="${CX}" cy="${CY}"/></a:xfrm>`
  + '<a:custGeom><a:avLst/><a:gdLst><a:gd name="x1" fmla="*/ w 3 4"/></a:gdLst><a:ahLst/><a:cxnLst/>'
  + `${rect}<a:pathLst><a:path w="${CX}" h="${CY}"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>`
  + `<a:lnTo><a:pt x="${CX}" y="0"/></a:lnTo><a:lnTo><a:pt x="${CX}" y="${CY}"/></a:lnTo>`
  + `<a:lnTo><a:pt x="0" y="${CY}"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom><a:noFill/></p:spPr>`
  + '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"/><a:lstStyle/>'
  + '<a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="1800"/><a:t>Label</a:t></a:r></a:p>'
  + '</p:txBody></p:sp>';

function parse(xml: string): Presentation {
  const archive = new PptxArchive(deck(xml));
  try {
    return JSON.parse(new TextDecoder().decode(archive.parse())) as Presentation;
  } finally {
    archive.free();
  }
}

type Affine = [number, number, number, number, number, number];
const IDENTITY: Affine = [1, 0, 0, 1, 0, 0];
const multiply = ([a, b, c, d, e, f]: Affine, [a2, b2, c2, d2, e2, f2]: Affine): Affine => [
  a * a2 + c * b2, b * a2 + d * b2, a * c2 + c * d2, b * c2 + d * d2, a * e2 + c * f2 + e, b * e2 + d * f2 + f,
];

/** Canvas stub recording each fillText's device-space origin. */
function canvas(texts: Array<{ text: string; x: number; y: number }>): HTMLCanvasElement {
  const noop = () => {};
  let matrix: Affine = IDENTITY;
  const stack: Affine[] = [];
  const target: Record<string | symbol, unknown> = {
    font: '10px serif', fillStyle: '', strokeStyle: '', globalAlpha: 1, lineWidth: 1, letterSpacing: '0px',
    measureText: (text: string) => ({ width: text.length * 5, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2, actualBoundingBoxLeft: 0, actualBoundingBoxRight: text.length * 5 }),
    getTransform: () => {
      const [a, b, c, d, e, f] = matrix;
      return { a, b, c, d, e, f, isIdentity: a === 1 && b === 0 && c === 0 && d === 1 && e === 0 && f === 0 };
    },
    setTransform: (a: number, b: number, c: number, d: number, e: number, f: number) => { matrix = [a, b, c, d, e, f]; },
    resetTransform: () => { matrix = IDENTITY; },
    save: () => { stack.push(matrix); },
    restore: () => { matrix = stack.pop() ?? IDENTITY; },
    translate: (x: number, y: number) => { matrix = multiply(matrix, [1, 0, 0, 1, x, y]); },
    scale: (x: number, y: number) => { matrix = multiply(matrix, [x, 0, 0, y, 0, 0]); },
    rotate: (angle: number) => {
      matrix = multiply(matrix, [Math.cos(angle), Math.sin(angle), -Math.sin(angle), Math.cos(angle), 0, 0]);
    },
    fillText: (text: string, x: number, y: number) => {
      const [a, b, c, d, e, f] = matrix;
      texts.push({ text, x: a * x + c * y + e, y: b * x + d * y + f });
    },
    getLineDash: () => [],
    createLinearGradient: () => ({ addColorStop: noop }),
    createRadialGradient: () => ({ addColorStop: noop }),
    createPattern: () => null,
  };
  const context = new Proxy(target, {
    get: (object, key) => key in object ? object[key] : noop,
    set: (object, key, value) => { object[key] = value; return true; },
  });
  return { width: 0, height: 0, style: {}, offsetWidth: 960, getContext: () => context } as unknown as HTMLCanvasElement;
}

async function labelOrigin(xml: string, runs: PptxTextRunInfo[] = []): Promise<{ x: number; y: number }> {
  const pres = parse(xml);
  const texts: Array<{ text: string; x: number; y: number }> = [];
  await renderSlide(canvas(texts), pres.slides[0]!, pres.slideWidth, pres.slideHeight, { width: 960, dpr: 1 },
    (run) => { runs.push(run); });
  const label = texts.find((entry) => entry.text.includes('Label'));
  expect(label, 'the label is painted').toBeDefined();
  return label!;
}

const px = (emu: number) => (emu * 960) / SLIDE_W;

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/pptx_parser_bg.wasm', import.meta.url)) });
});

describe('custGeom a:rect text rectangle (#2634)', () => {
  it('lays text out in the lower-right quarter for l="hc" t="vc" r="r" b="b"', async () => {
    const { x, y } = await labelOrigin(shape('<a:rect l="hc" t="vc" r="r" b="b"/>'));
    expect(x).toBeCloseTo(px(OFF_X + CX / 2), 0);
    expect(y).toBeGreaterThan(px(OFF_Y + CY / 2));
    expect(y).toBeLessThan(px(OFF_Y + CY));
  });

  it('resolves the rect against the shape guides (gdLst)', async () => {
    const { x } = await labelOrigin(shape('<a:rect l="x1" t="t" r="r" b="b"/>'));
    expect(x).toBeCloseTo(px(OFF_X + (CX * 3) / 4), 0);
  });

  it('keeps the whole frame for the full-frame rect PowerPoint writes', async () => {
    const { x, y } = await labelOrigin(shape('<a:rect l="l" t="t" r="r" b="b"/>'));
    expect(x).toBeCloseTo(px(OFF_X), 0);
    expect(y).toBeLessThan(px(OFF_Y + CY / 2));
  });

  // §20.1.7.6: the flips move the text rectangle with the outline; the text
  // itself stays unmirrored (the preset text rectangles share this path).
  it('mirrors the text rectangle with flipH', async () => {
    const { x } = await labelOrigin(shape('<a:rect l="hc" t="t" r="r" b="b"/>', ' flipH="1"'));
    expect(x).toBeCloseTo(px(OFF_X), 0);
  });

  it('mirrors the text rectangle with flipV', async () => {
    const { y } = await labelOrigin(shape('<a:rect l="l" t="vc" r="r" b="b"/>', ' flipV="1"'));
    expect(y).toBeLessThan(px(OFF_Y + CY / 2));
  });

  it('mirrors the text rectangle of a flipped rightArrow', async () => {
    const arrow = shape('', ' flipH="1"').replace(/<a:custGeom>.*<\/a:custGeom>/,
      '<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val 50000"/></a:avLst></a:prstGeom>');
    const { x } = await labelOrigin(arrow);
    // x2 reaches halfway into the arrowhead (ss * 50 % = CY / 2), where the
    // 50 % shaft height still fits.
    expect(x).toBeCloseTo(px(OFF_X + CY / 4), 0);
  });

  // §20.1.9.22 rect of the presets, the default adjustments included.
  it.each([
    ['round2SameRect', '<a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val 0"/>',
      (CY / 2) * 0.29289, (CY / 2) * 0.29289],
    // il = w * (1 + 5 * a / max) / 12 with a = 25000 and max = 100000 * w / ss.
    ['parallelogram', '', (CX * (1 + (1.25 * CY) / CX)) / 12, (CY * (1 + (1.25 * CY) / CX)) / 12],
    ['diamond', '', CX / 4, CY / 4],
    ['rect', '', 0, 0],
  ])('lays text out in the text rectangle of %s', async (prst, adjust, left, top) => {
    const origin = async (geometry: string) => labelOrigin(
      shape('').replace(/<a:custGeom>.*<\/a:custGeom>/, geometry));
    const box = await origin('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>');
    const own = await origin(`<a:prstGeom prst="${prst}"><a:avLst>${adjust}</a:avLst></a:prstGeom>`);
    expect(own.x - box.x).toBeCloseTo(px(left), 0);
    expect(own.y - box.y).toBeCloseTo(px(top), 0);
  });

  it('places the text by a named preset while the paths draw the outline', async () => {
    const pres = parse(shape(''));
    const element = pres.slides[0]!.elements[0]! as ShapeElement;
    expect(element.custGeom).toHaveLength(1);
    const origin = async () => {
      const texts: Array<{ text: string; x: number; y: number }> = [];
      await renderSlide(canvas(texts), pres.slides[0]!, pres.slideWidth, pres.slideHeight, { width: 960, dpr: 1 });
      return texts.find((entry) => entry.text.includes('Label'))!;
    };
    const box = await origin();
    Object.assign(element, { geometry: 'round2SameRect', adj: 50000, adj2: 0 });
    const own = await origin();
    expect(own.x - box.x).toBeCloseTo(px((CY / 2) * 0.29289), 0);
    expect(own.y - box.y).toBeCloseTo(px((CY / 2) * 0.29289), 0);
  });

  it('places the overlay run frame where the rotated text is painted', async () => {
    const runs: PptxTextRunInfo[] = [];
    await labelOrigin(shape('<a:rect l="hc" t="vc" r="r" b="b"/>', ' rot="5400000"'), runs);
    const run = runs.find((entry) => entry.text.includes('Label'))!;
    expect(run.rotation).toBe(90);
    // The quarter's centre is (+CX/4, +CY/4) from the shape centre; the canvas
    // turns it 90° clockwise about the shape centre to (-CY/4, +CX/4).
    expect(run.shapeX + run.shapeW / 2).toBeCloseTo(px(OFF_X + CX / 2 - CY / 4), 3);
    expect(run.shapeY + run.shapeH / 2).toBeCloseTo(px(OFF_Y + CY / 2 + CX / 4), 3);
  });
});
