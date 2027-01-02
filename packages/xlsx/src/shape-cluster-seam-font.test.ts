import { describe, expect, it, vi } from 'vitest';
import { drawShapeText } from './render/shape-text.js';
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

  it('segments clusters and resolves the base context once, however many runs extend one cluster', () => {
    // A long base run, then one run per mark. Segmentation (Intl.Segmenter)
    // and script detection (the UAX #24 Script property patterns that pick
    // the fallback stack) must both stay linear in the paragraph.
    // Each mark run in its own face, or all in the base run's face.
    const work = (count: number, faces: boolean): { segmented: number; scanned: number } => {
      let segmented = 0;
      let scanned = 0;
      const segment = Intl.Segmenter.prototype.segment;
      const test = RegExp.prototype.test;
      const segmentSpy = vi.spyOn(Intl.Segmenter.prototype, 'segment').mockImplementation(function (this: Intl.Segmenter, input: string) {
        segmented += input.length;
        return segment.call(this, input);
      });
      const testSpy = vi.spyOn(RegExp.prototype, 'test').mockImplementation(function (this: RegExp, input: string) {
        if (this.source.includes('Script=')) scanned += String(input).length;
        return test.call(this, input);
      });
      try {
        const base = `${'A'.repeat(count)}か`;
        const marks = Array.from({ length: count }, (_, i) => ({ ...run('\u3099'), ...(faces ? { fontFace: `Face ${i}` } : {}) }));
        const calls = paint([run(base), ...marks], 1e9);
        expect(calls.map((call) => call.text).join('')).toBe(`${base}${'\u3099'.repeat(count)}`);
      } finally {
        segmentSpy.mockRestore();
        testSpy.mockRestore();
      }
      return { segmented, scanned };
    };
    // Doubling the paragraph at most doubles the work (plus a constant),
    // where re-reading the base for every mark run would quadruple it.
    for (const faces of [false, true]) {
      const small = work(4_000, faces);
      const large = work(8_000, faces);
      expect(large.segmented).toBeLessThanOrEqual(2 * small.segmented + 64);
      expect(large.scanned).toBeLessThanOrEqual(2 * small.scanned + 64);
      expect(large.scanned).toBeLessThanOrEqual(64 * 16_001);
    }
  });

  it('keeps an ordinary run on its own text', () => {
    const [, latin] = paint([run('と'), run('A')]);
    const [plain] = paint([run('A')]);
    expect(latin.font).toBe(plain.font);
  });
});
