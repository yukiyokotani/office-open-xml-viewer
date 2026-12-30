import { describe, expect, it } from 'vitest';
import { paintDataBar } from './conditional-format-visuals';

function calls(bar: Parameters<typeof paintDataBar>[1]) {
  const log: unknown[][] = [];
  const record = (name: string) => (...args: unknown[]) => { log.push([name, ...args]); };
  const ctx = {
    save() {}, restore() {}, beginPath() {}, stroke() {}, setLineDash() {},
    moveTo: record('move'), lineTo: record('line'), fillRect: record('fill'), strokeRect: record('border'),
    createLinearGradient: (...args: unknown[]) => { log.push(['gradient', ...args]); return { addColorStop() {} }; },
  };
  paintDataBar(ctx as unknown as CanvasRenderingContext2D, bar, 10, 20, 104, 24);
  return log;
}
const bar = { color: '#638EC6', gradient: true, start: 0, ratio: 0.5 };

describe('paintDataBar', () => {
  it('fills from the left inside the cell', () => {
    expect(calls(bar)).toEqual([['gradient', 12, 22, 62, 22], ['fill', 12, 22, 50, 20]]);
  });

  it('starts a leftward gradient at the axis and draws the axis over the height of the cell', () => {
    expect(calls({ ...bar, leftward: true, axis: 0.5, axisColor: '#000000' })).toEqual([
      ['move', 62.5, 20], ['line', 62.5, 44], ['gradient', 62, 22, 12, 22], ['fill', 12, 22, 50, 20],
    ]);
    // The bar of the other side leaves the pixel of the axis free.
    expect(calls({ ...bar, start: 0.5, axis: 0.5, axisColor: '#000000' }).at(-1)).toEqual(['fill', 63, 22, 49, 20]);
  });

  it('draws the axis alone for a bar without length, and a border inside the bar', () => {
    expect(calls({ ...bar, ratio: 0, axis: 0.5, axisColor: '#000000' }).map(([name]) => name)).toEqual(['move', 'line']);
    expect(calls({ ...bar, gradient: false, border: '#000000' })[1]).toEqual(['border', 12.5, 22.5, 49, 19]);
  });
});
