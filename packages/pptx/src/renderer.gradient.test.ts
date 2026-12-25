/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import type { Presentation, Stroke, TableElement } from './types.js';
import { applyStroke, renderSlide, renderTable, resolveShapeFill } from './renderer.js';
import { deck, para, textBox } from './test-support/synthetic-deck.js';
import { initSync, PptxArchive } from './wasm/pptx_parser.js';

function recordingContext() {
  const linear: number[][] = [];
  const gradient = { addColorStop() {} } as unknown as CanvasGradient;
  const ctx = {
    canvas: {},
    strokeStyle: '',
    lineWidth: 0,
    lineCap: 'butt',
    lineJoin: 'miter',
    miterLimit: 10,
    setLineDash() {},
    createLinearGradient(...args: number[]) {
      linear.push(args);
      return gradient;
    },
    createRadialGradient() {
      return gradient;
    },
  } as unknown as CanvasRenderingContext2D;
  return { ctx, gradient, linear };
}

describe('PPTX DrawingML gradient projection', () => {
  it('counter-rotates rotWithShape=false fills using the authored shape rotation', () => {
    const { ctx, linear } = recordingContext();
    resolveShapeFill({
      fillType: 'gradient',
      stops: [{ position: 0, color: '000000' }, { position: 1, color: 'FFFFFF' }],
      angle: 90,
      gradType: 'linear',
      rotWithShape: false,
    }, ctx, 0, 0, 100, 100, 90);

    [0, 50, 100, 50].forEach((value, index) => {
      expect(linear[0][index]).toBeCloseTo(value);
    });
  });

  it("blends two opaque end stops with Office's weight and gamma, other lists linearly", () => {
    const painted = (stops: [number, string][], gradType = 'linear') => {
      const recorded: [number, string][] = [];
      const { ctx, gradient } = recordingContext();
      gradient.addColorStop = (position, color) => { recorded.push([position, color]); };
      resolveShapeFill({ fillType: 'gradient', angle: 0, gradType,
        stops: stops.map(([position, color]) => ({ position, color })) }, ctx, 0, 0, 100, 100);
      return recorded;
    };
    const ramp = painted([[0, '000000'], [1, 'FFFFFF']]);
    const at = (place: number) => ramp.find(([position]) => Math.abs(position - place) < 1e-9)?.[1];
    // Weight 0.1424 at 25 % and 0.5 at 50 %, both to the power 1 / 2.2.
    expect([at(0), at(0.25), at(0.5), at(1)]).toEqual([0, 105, 186, 255].map((v) => `rgba(${v},${v},${v},1)`));
    expect(ramp.map(([position]) => position)).toEqual(ramp.map(([position]) => position).sort((a, b) => a - b));

    for (const stops of [
      [[0, '000000'], [0.5, '808080'], [1, 'FFFFFF']],
      [[0.2, '000000'], [0.8, 'FFFFFF']],
      [[0.5, '000000'], [0.5, 'FFFFFF']],
      [[0, '000000'], [1, 'FFFFFF00']],
    ] as [number, string][][]) {
      expect(painted(stops).map(([position]) => position)).toEqual(stops.map(([position]) => position));
    }
    expect(painted([[0, '000000'], [1, 'FFFFFF']], 'radial')).toEqual(ramp);
  });

  it('uses the complete gradient line paint instead of its flat fallback color', () => {
    const { ctx, gradient, linear } = recordingContext();
    const stroke: Stroke = {
      color: 'FF0000',
      width: 12_700,
      fill: {
        fillType: 'gradient',
        stops: [{ position: 0, color: '000000' }, { position: 1, color: 'FFFFFF' }],
        angle: 0,
        gradType: 'linear',
      },
    };

    applyStroke(ctx, stroke, 1 / 12_700, { x: 10, y: 20, w: 100, h: 50 });

    expect(linear).toHaveLength(1);
    expect(ctx.strokeStyle).toBe(gradient);
  });

  it.each([
    // PowerPoint's PDFs of 20 pt lines: half the line width past the geometry,
    // and nothing past the flat ends of a horizontal or vertical line.
    ['a box', { x: 10, y: 20, w: 100, h: 50 }, 0, [0, 45, 120, 45]],
    ['a horizontal line', { x: 10, y: 20, w: 100, h: 0 }, 0, [10, 20, 110, 20]],
    ['a horizontal connector of 1 EMU', { x: 10, y: 20, w: 100, h: 1 / 12_700 }, 0, [10, 20, 110, 20]],
    ['a horizontal line across', { x: 10, y: 20, w: 100, h: 0 }, 90, [60, 10, 60, 30]],
    ['a vertical line', { x: 10, y: 20, w: 0, h: 50 }, 90, [10, 20, 10, 70]],
  ] as const)('runs a linear gradient line over the stroked outline of %s', (_, box, angle, expected) => {
    const { ctx, linear } = recordingContext();
    applyStroke(ctx, {
      color: 'FF0000', width: 20 * 12_700,
      fill: {
        fillType: 'gradient', stops: [{ position: 0, color: '000000' }, { position: 1, color: 'FFFFFF' }],
        angle, gradType: 'linear',
      },
    }, 1 / 12_700, box);
    linear[0].forEach((value, i) => expect(value).toBeCloseTo(expected[i], 3));
  });

  it('uses the complete gradient paint for table cells', () => {
    const { ctx, gradient, linear } = recordingContext();
    let painted: string | CanvasGradient | CanvasPattern = '';
    Object.assign(ctx, {
      save() {},
      restore() {},
      translate() {},
      rotate() {},
      scale() {},
      fillRect() { painted = ctx.fillStyle; },
    });
    const table: TableElement = {
      type: 'table',
      x: 0,
      y: 0,
      width: 100,
      height: 50,
      rotation: 0,
      flipH: false,
      flipV: false,
      cols: [100],
      rows: [{
        height: 50,
        cells: [{
          textBody: null,
          fill: {
            fillType: 'gradient',
            stops: [{ position: 0, color: '000000' }, { position: 1, color: 'FFFFFF' }],
            angle: 0,
            gradType: 'linear',
          },
          borderL: null,
          borderR: null,
          borderT: null,
          borderB: null,
          gridSpan: 1,
          rowSpan: 1,
          hMerge: false,
          vMerge: false,
        }],
      }],
    };

    renderTable(ctx, table, 1);

    expect(linear).toHaveLength(1);
    expect(painted).toBe(gradient);
  });
});

const PT = 12_700;
const red = '<a:srgbClr val="FF0000"/>';
const green = '<a:srgbClr val="00FF00"/>';
const blue = '<a:srgbClr val="0000FF"/>';
const stops = `<a:gsLst><a:gs pos="0">${red}</a:gs><a:gs pos="50000">${green}</a:gs><a:gs pos="100000">${blue}</a:gs></a:gsLst>`;
const ramp = (geometry = '<a:lin ang="0" scaled="0"/>', rotate = 1) =>
  `<a:gradFill rotWithShape="${rotate}">${stops}${geometry}</a:gradFill>`;
const glyphs = (text: string, fill = ramp(), attr = 'sz="4000"') =>
  `<a:r><a:rPr ${attr}>${fill}</a:rPr><a:t xml:space="preserve">${text}</a:t></a:r>`;

describe('PPTX glyph gradient frames', () => {
  beforeAll(() => {
    initSync({ module: readFileSync(new URL('./wasm/pptx_parser_bg.wasm', import.meta.url)) });
  });

  async function paint(runs: string, options: {
    width?: number; rotation?: number; paragraph?: string; body?: string; warp?: string;
  } = {}) {
    const box = textBox(para(runs, options.paragraph),
      `<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" ${options.body ?? ''}>${options.warp ?? ''}</a:bodyPr>`)
      .replace('cx="3200400"', `cx="${(options.width ?? 252) * PT}"`)
      .replace('<a:xfrm>', `<a:xfrm rot="${(options.rotation ?? 0) * 60000}">`);
    const archive = new PptxArchive(deck(box));
    let presentation: Presentation;
    try {
      presentation = JSON.parse(new TextDecoder().decode(archive.parse())) as Presentation;
    } finally {
      archive.free();
    }
    const noop = () => {};
    const linear: number[][] = [];
    const radial: number[][] = [];
    const gradients: { addColorStop: ReturnType<typeof vi.fn> }[] = [];
    const makeGradient = () => {
      const gradient = { addColorStop: vi.fn() };
      gradients.push(gradient);
      return gradient;
    };
    const fillText = vi.fn((text: string, x: number, y: number) => ({ text, x, y, fill: state.fillStyle }));
    const stroke = vi.fn(() => state.strokeStyle);
    const rotate = vi.fn();
    const pattern = { setTransform: noop };
    const patternContext = { fillRect: noop };
    const canvas = { getContext: () => ctx };
    const state: Record<string, unknown> = {
      canvas, fillText, stroke, rotate, direction: 'ltr', letterSpacing: '0px',
      getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
      createPattern: () => pattern,
      measureText: (text: string) => {
        const size = Number(/([\d.]+)px/.exec(String(state.font))?.[1] ?? 40);
        const width = text.length * size / 2;
        return { width, actualBoundingBoxAscent: size * 0.75, actualBoundingBoxDescent: size * 0.2,
          actualBoundingBoxLeft: 0, actualBoundingBoxRight: width };
      },
      createLinearGradient: (...args: number[]) => { linear.push(args); return makeGradient(); },
      createRadialGradient: (...args: number[]) => { radial.push(args); return makeGradient(); },
    };
    const ctx = new Proxy(state, { get: (object, key) => key in object ? Reflect.get(object, key) : noop });
    if (runs.includes("<a:pattFill")) vi.stubGlobal("OffscreenCanvas", class { getContext() { return patternContext; } });
    try {
      await renderSlide(canvas as unknown as OffscreenCanvas, presentation.slides[0],
        presentation.slideWidth, presentation.slideHeight, { width: presentation.slideWidth / PT, dpr: 1 });
    } finally {
      vi.unstubAllGlobals();
    }
    return {
      linear, radial, gradients, rotate, pattern,
      draws: fillText.mock.results.map(result => result.value),
      strokePaints: stroke.mock.results.map(result => result.value),
    };
  }

  function vector(actual: number[], expected: number[]) {
    expect(actual).toHaveLength(expected.length);
    expected.forEach((value, i) => expect(actual[i]).toBeCloseTo(value));
  }

  it('paints all stops across the line extent in a wide box', async () => {
    const { linear, gradients, draws } = await paint(glyphs('AB'));
    expect(linear).toHaveLength(1);
    vector(linear[0], [36, 60, 76, 60]);
    expect(draws[0].fill).toBe(gradients[0]);
    expect(gradients[0].addColorStop.mock.calls).toEqual([
      [0, 'rgba(255,0,0,1)'], [0.5, 'rgba(0,255,0,1)'], [1, 'rgba(0,0,255,1)'],
    ]);
  });

  it('starts a fresh gradient for every wrapped line', async () => {
    const { linear } = await paint(glyphs('AB CD E'), { width: 65 });
    expect(linear).toHaveLength(3);
    vector(linear[0], [36, 60, 76, 60]);
    vector(linear[1], [36, 108, 76, 108]);
    vector(linear[2], [36, 156, 56, 156]);
  });

  it('shares the frame across gradients separated by a solid run', async () => {
    const { linear, gradients, draws } = await paint(glyphs('AB') + glyphs('CD', `<a:solidFill>${green}</a:solidFill>`) + glyphs('E'));
    expect(draws.map(draw => draw.text)).toEqual(['AB', 'CD', 'E']);
    expect(gradients).toContain(draws[0].fill);
    expect(gradients).toContain(draws[2].fill);
    linear.forEach(coords => vector(coords, [36, 60, 136, 60]));
  });

  it('excludes trailing spaces even in a separate run', async () => {
    const { linear } = await paint(glyphs('AB ') + glyphs('  ', `<a:solidFill>${green}</a:solidFill>`));
    vector(linear[0], [36, 60, 76, 60]);
  });

  it('uses the right-aligned line position', async () => {
    const { linear } = await paint(glyphs('AB'), { paragraph: '<a:pPr algn="r"><a:buNone/></a:pPr>' });
    vector(linear[0], [248, 60, 288, 60]);
  });

  it('rotates both rotWithShape values with the shape', async () => {
    const one = await paint(glyphs('AB'), { rotation: 30 });
    const zero = await paint(glyphs('AB', ramp(undefined, 0)), { rotation: 30 });
    expect(zero.rotate).toHaveBeenCalledWith(Math.PI / 6);
    expect(one.linear).toHaveLength(1);
    expect(zero.linear).toEqual(one.linear);
  });

  it('keeps solid and pattern glyph paints', async () => {
    const { linear, draws, pattern } = await paint(glyphs('S', `<a:solidFill>${green}</a:solidFill>`)
      + glyphs('P', `<a:pattFill prst="pct50"><a:fgClr>${red}</a:fgClr><a:bgClr>${blue}</a:bgClr></a:pattFill>`));
    expect(linear).toEqual([]);
    expect(draws.map(draw => draw.fill)).toEqual(['rgba(0,255,0,1)', pattern]);
  });

  it('uses the glyph gradient for the default underline', async () => {
    const { gradients, draws, strokePaints } = await paint(glyphs('AB', ramp(), 'sz="4000" u="sng"'));
    expect(draws[0].fill).toBe(gradients[0]);
    expect(strokePaints).toEqual([gradients[0]]);
  });

  it('uses the text axes for vert270', async () => {
    const { linear, rotate } = await paint(glyphs('AB'), { body: 'vert="vert270"' });
    expect(rotate).toHaveBeenCalledWith(-Math.PI / 2);
    vector(linear[0], [-108, -102, -68, -102]);
  });

  it('uses the whole warp box for a paired-edge warp', async () => {
    const { linear } = await paint(glyphs('AB'), {
      warp: '<a:prstTxWarp prst="textInflate"><a:avLst/></a:prstTxWarp>',
    });
    expect(linear).toHaveLength(1);
    vector(linear[0], [36, 144, 288, 144]);
  });

  it('seats a natural-height radial frame at the spaced baseline', async () => {
    const fill = ramp('<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>');
    const { radial, draws } = await paint(glyphs('AB', fill) + glyphs('c', `<a:solidFill>${green}</a:solidFill>`, 'sz="2000"'), {
      paragraph: '<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:buNone/></a:pPr>',
    });
    const y = draws[0].y - 48 * 0.8 + 24;
    vector(radial[0], [61, y, 0, 61, y, Math.hypot(25, 24)]);
  });

  it('includes the marker and uses the same frame for text-following bullet colour', async () => {
    const { linear, gradients, draws } = await paint(glyphs('AB'), {
      paragraph: `<a:pPr marL="${30 * PT}" indent="-${20 * PT}"><a:buClrTx/><a:buChar char="•"/></a:pPr>`,
    });
    expect(draws.map(draw => draw.text)).toEqual(['•', 'AB']);
    expect(draws.map(draw => draw.fill)).toEqual([gradients[0], gradients.at(-1)]);
    linear.forEach(coords => vector(coords, [46, 60, 106, 60]));
  });
});
