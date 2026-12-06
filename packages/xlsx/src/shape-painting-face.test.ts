import { describe, expect, it } from 'vitest';
import { parseFamilyList, SENTINELS, SENTINEL_UPM } from '@silurus/ooxml-core/internal/font-sources';
import { canvasPaintingFaceBox, canvasShapeFontBoxProbe, shapeRunLineRatios } from './shape-office-line.js';
import { drawShapeText } from './renderer.js';
import type { ShapeText, ShapeTextRun } from './types.js';

// The shape line box is read from the faces that paint the run in its paint
// stack, proven with the route sentinels; the Far East class is the authored
// face's charset, whichever face paints.

type TextRun = Extract<ShapeTextRun, { type: 'text' }>;
const SENTINEL_NAMES: readonly string[] = SENTINELS.map((s) => s.family);
const BOXES: Record<string, [number, number]> = {
  'Latin Face': [0.8, 0.2], 'Wide Face': [1.0, 0.3], '__served': [0.9, 0.3], 'sans-serif': [0.7, 0.3],
};
const GENERIC = new Set(['serif', 'sans-serif', 'monospace']);
const COVERS: Record<string, (ch: string) => boolean> = {
  'Latin Face': (ch) => ch.codePointAt(0)! < 0x80,
  'Wide Face': () => true,
  '__served': () => true,
  'sans-serif': () => true,
};

interface FakeFace { family: string; style: string; weight: string; unicodeRange: string }

/** `faces`: the FontFaceSet of the canvas's document (split registrations). */
function realm(libraryFaces = false, faces?: FakeFace[]) {
  const ctx = {
    font: '',
    textBaseline: 'alphabetic',
    textAlign: 'start',
    ...(faces ? { canvas: { ownerDocument: { fonts: { forEach: (fn: (face: FakeFace) => void) => faces.forEach(fn) } } } } : {}),
    measureText(text: string) {
      const split = /^(.*?)(\d*\.?\d+)px\s+(.+)$/su.exec(ctx.font)!;
      const size = Number(split[2]);
      const families = (parseFamilyList(split[3]!) ?? []).map((e) => e.name);
      const draws = (f: string, ch: string) => SENTINEL_NAMES.includes(f)
        || (COVERS[f] ? COVERS[f]!(ch) : libraryFaces && !GENERIC.has(f) && !f.startsWith('Absent'));
      const lead = families.find((f) => SENTINEL_NAMES.includes(f) || f in COVERS
        || (libraryFaces && !GENERIC.has(f) && !f.startsWith('Absent')));
      const sentinelLead = SENTINELS.find((s) => s.family === lead);
      let width = 0;
      let up = 0;
      let down = 0;
      for (const ch of text) {
        const family = families.find((f) => draws(f, ch));
        const sentinel = SENTINELS.find((s) => s.family === family);
        if (sentinel) {
          width += sentinel.advance * size / SENTINEL_UPM;
          up = Math.max(up, sentinel.inkUp * size / SENTINEL_UPM);
          down = Math.max(down, sentinel.inkDown * size / SENTINEL_UPM);
        } else {
          width += (0.5 + (family ? families.indexOf(family) : 9) / 100) * size;
          up = Math.max(up, 0.6 * size);
        }
      }
      const [ascent, descent] = sentinelLead
        ? [sentinelLead.ascent / SENTINEL_UPM, sentinelLead.descent / SENTINEL_UPM]
        : lead ? BOXES[lead] ?? [1.0, 0.3] : [0.5, 0.5];
      // Canvas reports the font box from the current textBaseline.
      const shift = ctx.textBaseline === 'top' ? -ascent * size
        : ctx.textBaseline === 'middle' ? -(ascent - descent) * size / 2 : 0;
      return {
        width, actualBoundingBoxAscent: up, actualBoundingBoxDescent: down,
        actualBoundingBoxLeft: 0, actualBoundingBoxRight: width,
        fontBoundingBoxAscent: ascent * size + shift, fontBoundingBoxDescent: descent * size - shift,
      } as TextMetrics;
    },
  };
  const draws: { text: string; y: number }[] = [];
  return Object.assign(new Proxy(ctx, {
    get: (target, key) => {
      if (key === 'fillText') return (text: string, _x: number, y: number) => draws.push({ text, y });
      return key in target ? target[key as keyof typeof target] : () => undefined;
    },
    set: (target, key, value) => { (target as Record<string | symbol, unknown>)[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, { draws });
}

function body(runs: TextRun[], wrap = false): ShapeText {
  return {
    anchor: 't', wrap: wrap ? 'square' : 'none', autoFit: 'none',
    lIns: 0, rIns: 0, tIns: 0, bIns: 0, paragraphs: [{ align: 'l', runs }],
  } as ShapeText;
}

/** The painted texts and their y, in paint order. */
function painted(text: ShapeText, width = 400, libraryFaces = true, faces?: FakeFace[]): { text: string; y: number }[] {
  const ctx = realm(libraryFaces, faces);
  drawShapeText(ctx, text, width, 900, 1);
  return (ctx as unknown as { draws: { text: string; y: number }[] }).draws;
}

/** Baselines of the painted lines, top first. */
function baselines(text: ShapeText, width = 400, libraryFaces = true, faces?: FakeFace[]): number[] {
  return [...new Set(painted(text, width, libraryFaces, faces).map((draw) => draw.y))];
}

const PX = 11 * 96 / 72;

const run = (text: string, fontFace: string, fontCharset?: number): TextRun =>
  ({ type: 'text', text, fontFace, bold: false, italic: false, size: 11, ...(fontCharset !== undefined ? { fontCharset } : {}) });

const noProbe = () => undefined;

describe('shape line box of the painting faces', () => {
  it('holds both faces when an installed Latin face falls back for CJK', () => {
    const ctx = realm();
    const font = '12px "Latin Face", "Wide Face", sans-serif';
    expect(canvasPaintingFaceBox(ctx, font, 'Ab')).toEqual({ ascent: 0.8, descent: 0.2 });
    expect(canvasPaintingFaceBox(ctx, font, 'A一')).toEqual({ ascent: 1, descent: 0.3 });
    const ratios = shapeRunLineRatios(run('A一', 'Latin Face'), undefined, noProbe, canvasPaintingFaceBox(ctx, font, 'A一'));
    expect(ratios).toEqual({ ascentRatio: 1, descentRatio: 0.3 });
  });

  it('measures the served substitute of an absent face and applies the authored Far East class', () => {
    const ctx = realm();
    const font = '12px "Absent Face", "__served", sans-serif';
    const box = canvasPaintingFaceBox(ctx, font, 'Ab');
    expect(box).toEqual({ ascent: 0.9, descent: 0.3 });
    const farEast = shapeRunLineRatios(run('Ab', 'Absent Face', -128), undefined, noProbe, box);
    expect(farEast!.ascentRatio).toBeCloseTo(0.9 + 0.18, 6);
    expect(farEast!.descentRatio).toBeCloseTo(0.3 + 0.18, 6);
    expect(shapeRunLineRatios(run('Ab', 'Absent Face', 0), undefined, noProbe, box))
      .toEqual({ ascentRatio: 0.9, descentRatio: 0.3 });
  });

  it('keeps the ordinary line box when a generic face paints', () => {
    const ctx = realm();
    expect(canvasPaintingFaceBox(ctx, '12px "Absent Face", sans-serif', 'Ab')).toBeNull();
    expect(shapeRunLineRatios(run('Ab', 'Absent Face'), undefined, noProbe, null)).toBeUndefined();
  });
});

describe('shape line boxes from the text each line paints', () => {
  it('sizes a Latin first line by its own face when a CJK fallback paints the continuation', () => {
    const latinOnly = baselines(body([run('Ab', 'Latin Face')]));
    // Narrow enough that the ideographs wrap to a second line.
    const wrapped = baselines(body([run('Ab 一一一一一一一一', 'Latin Face')], true), 18);
    expect(wrapped.length).toBeGreaterThan(1);
    expect(wrapped[0]).toBeCloseTo(latinOnly[0]!, 6);
  });

  it('keeps a Far East run\'s class after a Latin-class run of the same font', () => {
    const latinClass = baselines(body([run('AbCd', 'Latin Face', 0)]));
    const farEastClass = baselines(body([run('AbCd', 'Latin Face', -128)]));
    expect(farEastClass[0]).not.toBeCloseTo(latinClass[0]!, 3);
    const mixed = baselines(body([run('Ab', 'Latin Face', 0), run('Cd', 'Latin Face', -128)]));
    expect(mixed[0]).toBeCloseTo(farEastClass[0]!, 6);
  });
});

describe('shape line boxes per broken line', () => {
  it('keeps the ordinary box only on the line a generic fallback face paints', () => {
    // No library face: the emoji falls to the generic family, which no face
    // of the stack can be measured as. The Latin first line keeps its metric
    // box (baseline at 0.8 em); the emoji line is centred in a 1.2 em box.
    const lines = baselines(body([run('Ab \u{1F600}', 'Latin Face')], true), 18, false);
    expect(lines).toHaveLength(2);
    expect(lines[0]).toBeCloseTo(0.8 * PX, 6);
    expect(lines[1]).toBeCloseTo((0.8 + 0.2) * PX + 0.6 * PX, 6);
  });

  it('shapes adjacent same-font runs differing only in charset as one segment', () => {
    const draws = painted(body([run('Ab', 'Latin Face', 0), run('Cd', 'Latin Face', -128)]));
    expect(draws.map((draw) => draw.text)).toEqual(['AbCd']);
    const farEastClass = baselines(body([run('AbCd', 'Latin Face', -128)]));
    expect(draws[0]!.y).toBeCloseTo(farEastClass[0]!, 6);
  });

  it('treats the box of a family registered as several faces as ambiguous', () => {
    const split: FakeFace[] = [
      { family: 'Latin Face', style: 'normal', weight: '400', unicodeRange: 'U+0-7F' },
      { family: 'Latin Face', style: 'normal', weight: '400', unicodeRange: 'U+80-FFFF' },
    ];
    const ctx = realm(false, split);
    expect(canvasPaintingFaceBox(ctx, '12px "Latin Face", "Wide Face", sans-serif', 'Ab')).toBeNull();
    // The line keeps the ordinary box: centred in 1.2 em.
    expect(baselines(body([run('Ab', 'Latin Face')]), 400, false, split)[0]).toBeCloseTo(0.6 * PX, 6);
    // One face for the tuple (the other is bold) is not ambiguous.
    const styled: FakeFace[] = [split[0]!, { ...split[1]!, weight: '700' }];
    expect(canvasPaintingFaceBox(realm(false, styled), '12px "Latin Face", sans-serif', 'Ab'))
      .toEqual({ ascent: 0.8, descent: 0.2 });
  });

  it('measures boxes under the alphabetic baseline and restores the caller state', () => {
    for (const baseline of ['top', 'middle'] as const) {
      const ctx = realm();
      ctx.textBaseline = baseline;
      ctx.font = '9px serif';
      expect(canvasPaintingFaceBox(ctx, '12px "Latin Face", sans-serif', 'Ab')).toEqual({ ascent: 0.8, descent: 0.2 });
      const probe = canvasShapeFontBoxProbe(ctx);
      expect(probe(run('Ab', 'Wide Face'))).toEqual({ ascent: 1, descent: 0.3 });
      expect(ctx.textBaseline).toBe(baseline);
      expect(ctx.font).toBe('9px serif');
    }
  });
});
