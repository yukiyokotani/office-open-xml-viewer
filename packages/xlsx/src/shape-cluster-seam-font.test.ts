import { describe, expect, it, vi } from 'vitest';
import { drawShapeText } from './renderer.js';
import type { ShapeTextRun } from './types.js';

// A shape run's fallback stack follows the scripts of its text (fontStackFor).
// UAX #29 makes an extender that opens a run part of the previous run's last
// cluster, so a run of only such marks takes its base run's stack and joins
// it in one painted segment; it must not get a stack without the CJK fallback.

type TextRun = Extract<ShapeTextRun, { type: 'text' }>;

function paint(runs: TextRun[], width = 400): { text: string; font: string }[] {
  let font = '10px sans-serif';
  const calls: { text: string; font: string }[] = [];
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => ({ width: [...s].length * 10 }) as TextMetrics,
    fillText(text: string) { calls.push({ text, font }); },
    drawImage() {}, save() {}, restore() {}, beginPath() {}, rect() {}, clip() {},
    fillStyle: '#000' as string | CanvasGradient | CanvasPattern,
    textBaseline: 'alphabetic' as CanvasTextBaseline,
  } as unknown as CanvasRenderingContext2D;
  drawShapeText(ctx, {
    anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
    paragraphs: [{ align: 'l', runs }],
  }, width, 400, 1, 'jp');
  return calls;
}

const run = (text: string): TextRun => ({ type: 'text', text, bold: false, italic: false, size: 7.5, fontFace: 'Latin Face' });

describe('Excel shape text: extenders that open a run', () => {
  it('paints a mark-only run with its base, in the base run\'s stack', () => {
    const split = paint([run('かと'), run('\u3099')]);
    expect(split).toEqual(paint([run('かと\u3099')]));
    expect(split.map((call) => call.text)).toEqual(['かと\u3099']);
  });

  it('resolves a leading mark with its base and the rest of the run on its own text', () => {
    // Greek in the suffix must not move the mark off its base's stack.
    const calls = paint([run('か'), run('\u3099\u03a9')]);
    const [kana] = paint([run('か')]);
    const [greek] = paint([run('\u03a9')]);
    expect(calls).toEqual([{ text: 'か\u3099', font: kana.font }, { text: '\u03a9', font: greek.font }]);
  });

  it('segments clusters once per stretch of runs, however many runs extend one cluster', () => {
    const units = (count: number): number => {
      let total = 0;
      const segment = Intl.Segmenter.prototype.segment;
      const spy = vi.spyOn(Intl.Segmenter.prototype, 'segment').mockImplementation(function (this: Intl.Segmenter, input: string) {
        total += input.length;
        return segment.call(this, input);
      });
      try {
        const calls = paint([run('か'), ...Array.from({ length: count }, () => run('\u3099'))], 1e9);
        expect(calls.map((call) => call.text)).toEqual([`か${'\u3099'.repeat(count)}`]);
      } finally {
        spy.mockRestore();
      }
      return total;
    };
    // Linear: doubling the runs at most doubles the segmented text (plus a
    // constant), where re-segmenting the growing cluster would quadruple it.
    const small = units(4_000);
    const large = units(8_000);
    expect(large).toBeLessThanOrEqual(2 * small + 64);
    expect(large).toBeLessThanOrEqual(8 * 8_001);
  });

  it('keeps an ordinary run on its own text', () => {
    const [, latin] = paint([run('と'), run('A')]);
    const [plain] = paint([run('A')]);
    expect(latin.font).toBe(plain.font);
  });
});
