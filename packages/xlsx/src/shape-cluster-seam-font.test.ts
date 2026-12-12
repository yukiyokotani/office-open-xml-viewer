import { describe, expect, it } from 'vitest';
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
    const split = paint([run('かと'), run('゙')]);
    expect(split).toEqual(paint([run('かど')]));
    expect(split.map((call) => call.text)).toEqual(['かど']);
  });

  it('judges a run that opens with a mark by its base cluster', () => {
    // Alone, "\u3099A" has no CJK text and would lose the Han fallback; with
    // its base cluster in front it keeps the stack of the kana run.
    const [cjk] = paint([run('と')]);
    expect(paint([run('と'), run('\u3099A')])).toEqual([{ text: 'と\u3099A', font: cjk.font }]);
    expect(paint([run('\u3099A')])[0].font).not.toBe(cjk.font);
  });

  it('keeps an ordinary run on its own text', () => {
    const [, latin] = paint([run('と'), run('A')]);
    const [plain] = paint([run('A')]);
    expect(latin.font).toBe(plain.font);
  });
});
