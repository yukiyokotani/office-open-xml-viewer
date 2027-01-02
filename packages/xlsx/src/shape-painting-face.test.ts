import { describe, expect, it } from 'vitest';
import { parseFamilyList, SENTINELS, SENTINEL_UPM } from '@silurus/ooxml-core/internal/font-sources';
import { canvasPaintingFaceBox, canvasShapeFontBoxProbe, shapeRunLineRatios } from './shape-office-line.js';
import { drawShapeText } from './render/shape-text.js';
import { renderViewport } from './renderer.js';
import { fontSourcesByContext } from './render/cell-fonts.js';
import type { ShapeText, ShapeTextRun, Styles, Worksheet } from './types.js';

// The shape line box is read from the faces that paint the run in its paint
// stack, proven with the route sentinels; the authored face's charset gives the
// Far East class of that face, and 1.3 em where another paints instead.

type TextRun = Extract<ShapeTextRun, { type: 'text' }>;
const SENTINEL_NAMES: readonly string[] = SENTINELS.map((s) => s.family);
const BOXES: Record<string, [number, number]> = {
  'Noto Sans JP': [1.16, 0.288], 'Latin Face': [0.8, 0.2], 'Wide Face': [1.0, 0.3], '__served': [0.9, 0.3], 'sans-serif': [0.7, 0.3],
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

  it('gives an absent Far East face 1.3 em, centred on the box of the face that paints', () => {
    const ctx = realm();
    const font = '12px "Absent Face", "__served", sans-serif';
    const box = canvasPaintingFaceBox(ctx, font, 'Ab');
    expect(box).toEqual({ ascent: 0.9, descent: 0.3 });
    const farEast = shapeRunLineRatios(run('Ab', 'Absent Face', -128), undefined, noProbe, box);
    expect(farEast!.ascentRatio).toBeCloseTo(0.9 + 0.05, 6);
    expect(farEast!.descentRatio).toBeCloseTo(0.3 + 0.05, 6);
    expect(shapeRunLineRatios(run('Ab', 'Absent Face', 0), undefined, noProbe, box))
      .toEqual({ ascentRatio: 0.9, descentRatio: 0.3 });
  });

  it('gives the class to the authored face alone when a fallback paints a part', () => {
    const ctx = realm();
    const font = '12px "Latin Face", "Wide Face", sans-serif';
    const box = canvasPaintingFaceBox(ctx, font, 'A一', undefined, ['Latin Face']);
    expect(box).toEqual({ ascent: 1, descent: 0.3, authored: { ascent: 0.8, descent: 0.2 } });
    // 1.3 x (0.8 + 0.2), and the ascent of the fallback above it.
    const ratios = shapeRunLineRatios(run('A一', 'Latin Face', -128), undefined, noProbe, box)!;
    expect(ratios.ascentRatio).toBeCloseTo(1, 6);
    expect(ratios.descentRatio).toBeCloseTo(0.35, 6);
  });

  it('paints an absent Far East face with 1.3 em lines whatever the box of the fallback', () => {
    // Noto Sans JP (1.448 em) paints both the ideographs and the digits.
    const [first, second] = baselines(body([run('一二', 'Absent Face', -128), { type: 'break' } as never, run('12', 'Absent Face', -128)]));
    expect(first).toBeCloseTo((1.16 - 0.074) * PX, 6);
    expect(second! - first!).toBeCloseTo(1.3 * PX, 6);
  });

  it('gives 1.3 x its own box to a Far East face that paints, also under its served name', () => {
    const pitch = (fontFace: string, served?: string) => {
      const ctx = realm();
      if (served) {
        fontSourcesByContext.set(ctx, { families: new Map([[fontFace.toLowerCase(), served]]),
          substitutions: new Map(), regularAliases: new Map() } as never);
      }
      drawShapeText(ctx, body([run('一', fontFace, -128), { type: 'break' } as never, run('二', fontFace, -128)]), 400, 900, 1);
      const [first, second] = (ctx as unknown as { draws: { y: number }[] }).draws;
      return (second!.y - first!.y) / PX;
    };
    expect(pitch('Wide Face')).toBeCloseTo(1.3 * 1.3, 6);
    expect(pitch('Absent Face', '__served')).toBeCloseTo(1.3 * 1.2, 6);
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

  it('shapes adjacent same-font runs whose charsets name no fallback region as one segment', () => {
    expect(painted(body([run('Ab', 'Latin Face', 0), run('Cd', 'Latin Face')])).map((draw) => draw.text)).toEqual(['AbCd']);
    // An East Asian charset leads the run's own fallbacks with its region.
    const draws = painted(body([run('Ab', 'Latin Face', 0), run('Cd', 'Latin Face', -128)]));
    expect(draws.map((draw) => draw.text)).toEqual(['Ab', 'Cd']);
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

describe('painting faces of the shapes of a sheet', () => {
  /** Measurements with a sentinel in the stack while `count` shapes of the same text paint. */
  const probes = (count: number): { probes: number; texts: string[] } => {
    const ctx = realm(true);
    let asked = 0;
    const counting = new Proxy(ctx, {
      get: (target, key) => key === 'measureText'
        ? (text: string) => {
          if (SENTINEL_NAMES.some((name) => target.font.includes(name))) asked++;
          return target.measureText(text);
        }
        : target[key as keyof typeof target],
      set: (target, key, value) => { (target as unknown as Record<string | symbol, unknown>)[key] = value; return true; },
    });
    const px = 9525;
    const styles = { fonts: [{ size: 11, name: 'Latin Face', bold: false, italic: false }], fills: [], borders: [],
      cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 }], numFmts: [], dxfs: [] } as unknown as Styles;
    const shape = { x: 0, y: 0, w: 1, h: 1, rot: 0, flipH: false, flipV: false, fillColor: null, strokeColor: null, strokeWidth: 0,
      geom: { type: 'custom', paths: [] }, text: body([run('Shape', 'Latin Face')]) };
    const sheet = { name: 'S', rows: [], colWidths: {}, rowHeights: {}, showGridlines: false, defaultColWidth: 8.43, defaultRowHeight: 15,
      mergeCells: [], freezeRows: 0, freezeCols: 0, conditionalFormats: [], images: [], charts: [], defaultFontFamily: 'Latin Face', defaultFontSize: 11,
      shapeGroups: Array.from({ length: count }, (_, i) => ({ fromCol: 1, fromColOff: 0, fromRow: 1 + i, fromRowOff: 0, toCol: 1, toColOff: 200 * px,
        toRow: 1 + i, toRowOff: 40 * px, nativeExtCx: 200 * px, nativeExtCy: 40 * px, editAs: 'oneCell', shapes: [shape] })) } as unknown as Worksheet;
    (ctx as unknown as { canvas: unknown }).canvas = { width: 800, height: 600 };
    renderViewport(counting, sheet, styles, { row: 1, col: 1, rows: 30, cols: 10 });
    return { probes: asked, texts: (ctx as unknown as { draws: { text: string }[] }).draws.map((draw) => draw.text).filter((text) => text === 'Shape') };
  };

  it('asks once for all the shapes of a paint which faces draw their characters', () => {
    const one = probes(1);
    const ten = probes(10);
    expect(one.texts).toHaveLength(1);
    expect(ten.texts).toHaveLength(10);
    expect(one.probes).toBeGreaterThan(0);
    expect(ten.probes).toBe(one.probes);
  });
});
