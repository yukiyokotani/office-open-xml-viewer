import { describe, expect, it, vi } from 'vitest';
import { PT_TO_PX, type MathNode } from '@silurus/ooxml-core';
import { bindXlsxCanvasFonts } from './renderer.js';
import { drawShapeText } from './render/shape-text.js';
import { prepareWorksheetMath } from './render/shape-math.js';
import type { ShapeText, Worksheet } from './types.js';

// Equations rasterize to a stub image: only their placement is recorded.
vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: async () => ({}),
  tintMathRaster: () => ({}),
}));

/** A canvas that maps each fillText origin through the current transform. */
function record(faceBox?: { ascent: number; descent: number }) {
  const calls: { text: string; x: number; y: number; angle: number; along: number; cross: number; baseline: string }[] = [];
  let m = [1, 0, 0, 1, 0, 0];
  const frames: number[][] = [];
  const mul = (n: number[]) => {
    const [a, b, c, d, e, f] = m;
    m = [a * n[0] + c * n[1], b * n[0] + d * n[1], a * n[2] + c * n[3], b * n[2] + d * n[3],
      a * n[4] + c * n[5] + e, b * n[4] + d * n[5] + f];
  };
  const state = {
    font: '24px Arial',
    textBaseline: 'alphabetic',
    // 10 px per code point, kerned -3 px for every "AV" pair; the 'middle'
    // baseline sits 6 px below the alphabetic ascent of 14 px.
    measureText(this: { textBaseline: string }, text: string) {
      const kerns = (text.match(/AV/gu) ?? []).length;
      return {
        width: [...text].length * 10 - 3 * kerns,
        ...(faceBox
          ? (() => {
            // A face box proportional to the font size (em), so Excel's
            // metric line box applies to a face proven present.
            const px = Number(/(\d*\.?\d+)px/u.exec(state.font)?.[1] ?? 10);
            return { fontBoundingBoxAscent: faceBox.ascent * px, fontBoundingBoxDescent: faceBox.descent * px };
          })()
          : { fontBoundingBoxAscent: 18, fontBoundingBoxDescent: 4 }),
        actualBoundingBoxAscent: this.textBaseline === 'middle' ? 8 : 14,
      };
    },
    fillText(this: { textBaseline: string }, text: string, x: number, y: number) {
      calls.push({
        text, x: m[0] * x + m[2] * y + m[4], y: m[1] * x + m[3] * y + m[5], angle: Math.atan2(m[1], m[0]),
        along: x, cross: y, baseline: this.textBaseline,
      });
    },
    drawImage(_image: unknown, x: number, y: number) {
      calls.push({
        text: '<image>', x: m[0] * x + m[2] * y + m[4], y: m[1] * x + m[3] * y + m[5], angle: Math.atan2(m[1], m[0]),
        along: x, cross: y, baseline: '',
      });
    },
    save() { frames.push([...m]); },
    restore() { m = frames.pop()!; },
    translate(x: number, y: number) { mul([1, 0, 0, 1, x, y]); },
    rotate(r: number) { mul([Math.cos(r), Math.sin(r), -Math.sin(r), Math.cos(r), 0, 0]); },
    scale(x: number, y: number) { mul([x, 0, 0, y, 0, 0]); },
    beginPath() {}, clip() {}, rect() {},
    canvas: { width: 800, height: 400 },
    textAlign: 'left', fillStyle: '#000',
  };
  const ctx = new Proxy(state, {
    get: (target, key) => {
      const value = target[key as keyof typeof target];
      return typeof value === 'function' ? value.bind(target) : value ?? (() => {});
    },
    set: (target, key, value) => { (target as Record<string | symbol, unknown>)[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, calls };
}

const body = (vert: string, text = 'AB'): ShapeText => ({
  vert, anchor: 't', wrap: 'none', lIns: 0, rIns: 0, tIns: 0, bIns: 0,
  paragraphs: [{ align: 'l', runs: [{ type: 'text', text, size: 18, bold: false, italic: false, fontFace: 'Arial' }] }],
});

describe('DrawingML vertical shape text (vert, vert270, eaVert, mongolianVert)', () => {
  it('vert turns the body 90 degrees clockwise: the first line runs down the right edge', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('vert'), 100, 300, 1);
    expect(calls).toHaveLength(1);
    expect(calls[0].angle).toBeCloseTo(Math.PI / 2, 9);
    expect(calls[0].x).toBeGreaterThan(50);
    expect(calls[0].x).toBeLessThanOrEqual(100);
    expect(calls[0].y).toBeCloseTo(0, 9);
  });

  it('vert270 turns the body 90 degrees counter-clockwise: the first line runs up the left edge', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('vert270'), 100, 300, 1);
    expect(calls).toHaveLength(1);
    expect(calls[0].angle).toBeCloseTo(-Math.PI / 2, 9);
    expect(calls[0].x).toBeGreaterThanOrEqual(0);
    expect(calls[0].x).toBeLessThan(50);
    expect(calls[0].y).toBeCloseTo(300, 9);
  });

  it('eaVert turns the body clockwise and stands CJK upright, Latin sideways', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('eaVert', '縦A'), 100, 300, 1);
    expect(calls.map((c) => c.text)).toEqual(['縦', 'A']);
    expect(calls[0].angle).toBeCloseTo(0, 9);
    expect(calls[1].angle).toBeCloseTo(Math.PI / 2, 9);
    // The column runs down the right edge, the Latin letter below the ideograph.
    expect(calls[0].x).toBeGreaterThan(50);
    expect(calls[1].y).toBeGreaterThan(calls[0].y);
  });

  it('vert keeps every glyph of a CJK run turned with the body', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('vert', '縦A'), 100, 300, 1);
    expect(calls.map((c) => c.text)).toEqual(['縦A']);
    expect(calls[0].angle).toBeCloseTo(Math.PI / 2, 9);
  });

  it.each(['vert', 'vert270', 'eaVert'])('%s keeps each inset on its physical side (Excel)', (vert) => {
    const plain = record();
    drawShapeText(plain.ctx, body(vert, 'A'), 100, 300, 1);
    // EMU insets: 9525 EMU = 1 px at cs 1.
    const inset = record();
    drawShapeText(inset.ctx, { ...body(vert, 'A'), lIns: 0, tIns: 9525 * 20, rIns: 9525 * 30, bIns: 0 }, 100, 300, 1);
    const dx = inset.calls[0].x - plain.calls[0].x;
    const dy = inset.calls[0].y - plain.calls[0].y;
    if (vert === 'vert270') {
      // Anchored at the physical left and starting at the bottom; tIns and rIns
      // lie on the other sides.
      expect(dx).toBeCloseTo(0, 6);
      expect(dy).toBeCloseTo(0, 6);
      const other = record();
      drawShapeText(other.ctx, { ...body(vert, 'A'), lIns: 9525 * 20, tIns: 0, rIns: 0, bIns: 9525 * 30 }, 100, 300, 1);
      expect(other.calls[0].x - plain.calls[0].x).toBeCloseTo(20, 6);
      expect(other.calls[0].y - plain.calls[0].y).toBeCloseTo(-30, 6);
    } else {
      // Anchored at the physical right (rIns) and starting at the top (tIns).
      expect(dx).toBeCloseTo(-30, 6);
      expect(dy).toBeCloseTo(20, 6);
    }
  });

  it('eaVert paints a sideways Latin run whole and lays the next run out at its shaped advance', () => {
    const { ctx, calls } = record();
    const text = body('eaVert');
    text.paragraphs[0].runs = [
      { type: 'text', text: 'AVAV', size: 18, bold: false, italic: false, fontFace: 'Arial' },
      { type: 'text', text: '縦X', size: 18, bold: false, italic: false, fontFace: 'Arial', color: '#FF0000' },
    ];
    drawShapeText(ctx, text, 100, 300, 1);
    expect(calls.map((c) => c.text)).toEqual(['AVAV', '縦', 'X']);
    // The column runs down the page (physical y). AVAV kerns twice:
    // 40 - 6 = 34 px; 縦 is centred in the next 10 px cell, X follows it.
    const start = calls[0].y;
    expect(calls[1].y - start).toBeCloseTo(39, 6);
    expect(calls[2].y - start).toBeCloseTo(44, 6);
  });

  it('eaVert converts the middle-centred line box to an alphabetic baseline', () => {
    const horz = record();
    drawShapeText(horz.ctx, body('horz', 'AB'), 300, 100, 1);
    const ea = record();
    drawShapeText(ea.ctx, body('eaVert', 'AB'), 100, 300, 1);
    expect(horz.calls[0].baseline).toBe('middle');
    expect(ea.calls[0].baseline).toBe('alphabetic');
    // alphabetic − middle ascent = 14 − 8 = 6 px below the middle line.
    expect(ea.calls[0].cross - horz.calls[0].cross).toBeCloseTo(6, 6);
  });

  const twoLines = (vert: string): ShapeText => {
    const text = body(vert, '縦A');
    text.paragraphs.push({ align: 'l', runs: [{ type: 'text', text: '二B', size: 18, bold: false, italic: false, fontFace: 'Arial' }] });
    return text;
  };
  const column = (calls: { text: string; x: number }[], first: string) => calls.find((c) => c.text === first)!.x;

  it('mongolianVert places eaVert lines left to right: each line takes the mirrored line slot', () => {
    const ea = record();
    drawShapeText(ea.ctx, twoLines('eaVert'), 100, 300, 1);
    const mongolian = record();
    drawShapeText(mongolian.ctx, twoLines('mongolianVert'), 100, 300, 1);
    // Glyphs keep eaVert's orientation and order down the column.
    expect(mongolian.calls.map((c) => [c.text, c.angle])).toEqual(ea.calls.map((c) => [c.text, c.angle]));
    // eaVert: first line at the right; mongolianVert: first line at the left.
    expect(column(ea.calls, '縦')).toBeGreaterThan(column(ea.calls, '二'));
    expect(column(mongolian.calls, '縦')).toBeLessThan(column(mongolian.calls, '二'));
    // Each line box is eaVert's reflected across the box while the glyph keeps
    // its place inside the line box, so the two origins of a line sum to the
    // same value for every line (equal line heights).
    const sum = (first: string) => column(mongolian.calls, first) + column(ea.calls, first);
    expect(sum('縦')).toBeCloseTo(sum('二'), 6);
    for (const [i, call] of mongolian.calls.entries()) expect(call.y).toBeCloseTo(ea.calls[i].y, 6);
  });

  it('mongolianVert reflects each line box, keeping the glyph offset inside it (unequal lines, spcBef, ctr, unequal insets)', () => {
    const lines = (vert: string): ShapeText => ({
      ...body(vert, '縦A'), anchor: 'ctr', lIns: 9525 * 7, tIns: 9525 * 5, rIns: 9525 * 23, bIns: 9525 * 2,
      paragraphs: [
        { align: 'l', runs: [{ type: 'text', text: 'AB', size: 18, bold: false, italic: false, fontFace: 'Arial' }] },
        { align: 'l', spaceBefore: { type: 'pts', val: 9 }, runs: [{ type: 'text', text: 'CD', size: 40, bold: false, italic: false, fontFace: 'Arial' }] },
        { align: 'l', spaceBefore: { type: 'pts', val: 3 }, runs: [{ type: 'text', text: 'EF', size: 11, bold: false, italic: false, fontFace: 'Arial' }] },
      ],
    });
    const ea = record();
    drawShapeText(ea.ctx, lines('eaVert'), 100, 300, 1);
    const mongolian = record();
    drawShapeText(mongolian.ctx, lines('mongolianVert'), 100, 300, 1);
    expect(mongolian.calls.map((c) => c.text)).toEqual(ea.calls.map((c) => c.text));
    // Sideways (Latin) runs are painted in the turned frame itself. There the
    // inset rectangle spans [rIns, sw - lIns] across the lines. A line box [t, t + h] reflects to [R - t - h, R - t] with
    // R = rIns + (sw - lIns); each glyph sits at h / 2 + 6 px (middle line
    // plus the mock's middle-to-alphabetic offset) inside its box either way,
    // so the two frame offsets of one glyph sum to R + 12 whatever the line
    // height or the space before it.
    const R = 23 + (100 - 7);
    for (const [i, call] of mongolian.calls.entries()) {
      expect(call.cross + ea.calls[i].cross, call.text).toBeCloseTo(R + 12, 6);
      expect(call.along).toBeCloseTo(ea.calls[i].along, 6);
    }
  });

  it('mongolianVert reflects the metric line box of a face proven present', () => {
    // Arial proven present with a 1.0 + 0.5 em box: Excel's metric line box
    // (1.5 em, baseline at the ascent) instead of the ordinary 1.2 em one.
    const lines = (vert: string): ShapeText => ({
      ...body(vert), lIns: 9525 * 7, tIns: 0, rIns: 9525 * 23, bIns: 0,
      paragraphs: [20, 20, 20].map((size, i) => ({
        align: 'l' as const, runs: [{ type: 'text' as const, text: `L${i}`, size, bold: false, italic: false, fontFace: 'Arial' }],
      })),
    });
    const paint = (vert: string) => {
      const recorded = record({ ascent: 1.0, descent: 0.5 });
      bindXlsxCanvasFonts(recorded.ctx, {} as Worksheet, new Set(['arial']));
      drawShapeText(recorded.ctx, lines(vert), 100, 300, 1);
      return recorded.calls;
    };
    const ea = paint('eaVert');
    const mongolian = paint('mongolianVert');
    const em = 20 * PT_TO_PX;
    // The metric pitch (1.5 em), not the ordinary one (1.2 em).
    expect(Math.abs(ea[1].cross - ea[0].cross)).toBeCloseTo(1.5 * em, 6);
    // A line box [t, t + h] reflects to [R - t - h, R - t] and keeps its
    // baseline at the ascent a inside it, so one line's two frame offsets
    // sum to R + 2a - h = R + 0.5 em.
    const R = 23 + (100 - 7);
    expect(mongolian.map((c) => c.text)).toEqual(ea.map((c) => c.text));
    for (const [i, call] of mongolian.entries()) {
      expect(call.cross + ea[i].cross, call.text).toBeCloseTo(R + 0.5 * em, 6);
    }
  });

  it('mongolianVert reflects an equation line: one line anchored t paints where eaVert anchored b does', async () => {
    // A line holding an inline equation takes the equation paint branch. One
    // line has nothing to reorder, so reflecting it across the text rectangle
    // is the eaVert placement at the opposite anchor, glyphs and raster alike.
    const equation: ShapeText = {
      ...body('eaVert'), lIns: 9525 * 7, tIns: 9525 * 5, rIns: 9525 * 23, bIns: 9525 * 2,
      paragraphs: [{ align: 'l', runs: [
        { type: 'text', text: 'AB', size: 18, bold: false, italic: false, fontFace: 'Arial' },
        { type: 'math', nodes: [{ kind: 'run', text: 'x', style: {} } as MathNode], display: false, fontSize: 30 },
      ] }],
    };
    await prepareWorksheetMath({ shapeGroups: [{ shapes: [{ text: equation }] }] } as unknown as Worksheet, {
      loadMathJax: async () => {},
      mathMLToSvg: async () => ({ svg: '<svg/>', widthEm: 1, ascentEm: 0.8, descentEm: 0.2 }),
    } as unknown as Parameters<typeof prepareWorksheetMath>[1]);
    const paint = (vert: string, anchor: 't' | 'b') => {
      const recorded = record();
      drawShapeText(recorded.ctx, { ...equation, vert, anchor }, 100, 300, 1);
      return recorded.calls.map((c) => [c.text, c.x, c.y]);
    };
    const mongolianTop = paint('mongolianVert', 't');
    expect(mongolianTop.map(([text]) => text)).toEqual(['AB', '<image>']);
    expect(mongolianTop).toEqual(paint('eaVert', 'b'));
    expect(paint('mongolianVert', 'b')).toEqual(paint('eaVert', 't'));
    // The two anchors really are apart.
    expect(mongolianTop).not.toEqual(paint('eaVert', 't'));
  });

  it('mongolianVert anchors t at the left inset and b at the right inset', () => {
    const top = record();
    drawShapeText(top.ctx, body('mongolianVert', '縦'), 100, 300, 1);
    const ea = record();
    drawShapeText(ea.ctx, body('eaVert', '縦'), 100, 300, 1);
    const bottom = record();
    drawShapeText(bottom.ctx, { ...body('mongolianVert', '縦'), anchor: 'b' }, 100, 300, 1);
    expect(top.calls[0].x).toBeLessThan(50);
    // The b-anchored line takes the slot eaVert's t-anchored line takes.
    expect(bottom.calls[0].x).toBeCloseTo(ea.calls[0].x, 6);
  });

  it('mongolianVert keeps each inset on its physical side (Excel)', () => {
    const plain = record();
    drawShapeText(plain.ctx, body('mongolianVert', 'A'), 100, 300, 1);
    const inset = record();
    drawShapeText(inset.ctx, { ...body('mongolianVert', 'A'), lIns: 9525 * 20, tIns: 9525 * 10, rIns: 9525 * 30, bIns: 0 }, 100, 300, 1);
    // Anchored at the physical left (lIns) and starting at the top (tIns);
    // rIns lies on the far side.
    expect(inset.calls[0].x - plain.calls[0].x).toBeCloseTo(20, 6);
    expect(inset.calls[0].y - plain.calls[0].y).toBeCloseTo(10, 6);
  });

  it('horz is unchanged', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('horz'), 100, 300, 1);
    expect(calls[0].angle).toBe(0);
    expect(calls[0].x).toBeCloseTo(0, 9);
  });
});
