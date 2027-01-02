import { describe, expect, it } from 'vitest';
import { drawShapeText } from './render/shape-text.js';
import type { ShapeParagraph, ShapeText } from './types.js';

// The shared DrawingML breaker leaves a line-leading tab alone on its line
// when it reaches a left stop but no glyph after it fits; that is PowerPoint
// evidence only (pptx-021 slide 5, control9), opted into by the PowerPoint
// host. Excel shapes keep the earlier partition, the tab carrying its next
// word, until an Excel control measures the case.

const EMU_PER_PX = 9525;

function recordLines(paragraph: ShapeParagraph, width: number): string[][] {
  let font = '10px sans-serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const calls: { text: string; y: number }[] = [];
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => ({ width: [...s].length * px() }) as TextMetrics,
    fillText(text: string, _x: number, y: number) { calls.push({ text, y }); },
    drawImage() {}, save() {}, restore() {}, beginPath() {}, rect() {}, clip() {},
    fillStyle: '#000' as string | CanvasGradient | CanvasPattern,
    textBaseline: 'alphabetic' as CanvasTextBaseline,
  } as unknown as CanvasRenderingContext2D;
  const txt: ShapeText = { anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0, paragraphs: [paragraph] };
  drawShapeText(ctx, txt, width, 400, 1);
  const byY = new Map<number, string[]>();
  for (const call of calls) {
    const key = Math.round(call.y * 100);
    (byY.get(key) ?? byY.set(key, []).get(key)!).push(call.text);
  }
  return [...byY.entries()].sort((a, b) => a[0] - b[0]).map(([, texts]) => texts);
}

describe('Excel shape text: a tab that reaches its stop with no room after it', () => {
  // 7.5pt runs are 10px glyphs; the box is 75px wide and the stop is at 72px.
  const run = (text: string) => ({ type: 'text' as const, text, bold: false, italic: false, size: 7.5 });

  it('keeps the tab with its next word on the default grid', () => {
    // A lone tab paints nothing, so "bbb cc" wrapping after the tab tells
    // the partitions apart: aa / tab bbb / cc here, not aa / tab / bbb cc.
    const lines = recordLines({ align: 'l', defTabSz: 72 * EMU_PER_PX, runs: [run('aa\tbbb cc')] }, 75);
    expect(lines.map((texts) => texts.join('').trim())).toEqual(['aa', 'bbb', 'cc']);
  });

  it('keeps the tab with its next word at an explicit left stop', () => {
    const lines = recordLines({
      align: 'l', defTabSz: 36 * EMU_PER_PX, tabStops: [{ pos: 72 * EMU_PER_PX, algn: 'l' }],
      runs: [run('aa\tbbb cc')],
    }, 75);
    expect(lines.map((texts) => texts.join('').trim())).toEqual(['aa', 'bbb', 'cc']);
  });
});
