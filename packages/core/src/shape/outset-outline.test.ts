import { describe, expect, it } from 'vitest';
import { traceOutsetOutline } from './outset-outline';

function trace(polygons: [number, number][][], distance: number): number[][][] {
  const lines: number[][][] = [];
  const ctx = {
    moveTo: (x: number, y: number) => { lines.push([[x, y]]); },
    lineTo: (x: number, y: number) => { lines[lines.length - 1].push([x, y]); },
    closePath: () => {},
  } as unknown as CanvasRenderingContext2D;
  traceOutsetOutline(ctx, (target) => {
    for (const [start, ...rest] of polygons) {
      target.moveTo(...start);
      for (const p of rest) target.lineTo(...p);
      target.closePath();
    }
  }, { x: 0, y: 0, w: 100, h: 100 }, distance);
  return lines.map((line) => line.map((p) => p.map((v) => +v.toFixed(3) + 0)));
}
const square: [number, number][] = [[0, 0], [100, 0], [100, 100], [0, 100]];

describe('traceOutsetOutline', () => {
  it('runs outside whatever way the outline winds', () => {
    expect(trace([square], 5)).toEqual([[[-5, -5], [105, -5], [105, 105], [-5, 105]]]);
    expect(trace([[...square].reverse()], 5)).toEqual([[[-5, 105], [105, 105], [105, -5], [-5, -5]]]);
  });

  it('runs inside a hole whatever way that winds', () => {
    const hole: [number, number][] = [[40, 40], [60, 40], [60, 60], [40, 60]];
    expect(trace([square, hole], 5)[1]).toEqual([[45, 45], [55, 45], [55, 55], [45, 55]]);
    expect(trace([square, [...hole].reverse()], 5)[1]).toEqual([[45, 55], [55, 55], [55, 45], [45, 45]]);
  });

  it('cuts a needle beyond the mitre limit and a notch narrower than its mitre', () => {
    const [needle] = trace([[[0, 0], [100, 2], [0, 4]]], 5);
    expect(Math.max(...needle.map((p) => p[0]))).toBeLessThan(101);
    const [notch] = trace([[[0, 0], [49, 0], [50, 1], [51, 0], [100, 0], [100, 100], [0, 100]]], 10);
    for (const [, y] of notch) expect(y).toBeGreaterThan(-11);
    // The same notch, wide enough, keeps its corner.
    expect(trace([[[0, 0], [0, 100], [100, 100], [100, 0], [80, 0], [50, 30], [20, 0]]], 5)[0])
      .toContainEqual([50, +(30 - 5 * Math.SQRT2).toFixed(3)]);
  });
});
