import { describe, expect, it } from 'vitest';
import { outsetOutline } from './outset-outline';

function trace(polygons: [number, number][][], distance: number, join: CanvasLineJoin = 'miter'): number[][][] {
  const lines: number[][][] = [];
  const ctx = {
    moveTo: (x: number, y: number) => { lines.push([[x, y]]); },
    lineTo: (x: number, y: number) => { lines[lines.length - 1].push([x, y]); },
    closePath: () => {},
  } as unknown as CanvasRenderingContext2D;
  outsetOutline(ctx, (target) => {
    for (const [start, ...rest] of polygons) {
      target.moveTo(...start);
      for (const p of rest) target.lineTo(...p);
      target.closePath();
    }
  }, { x: 0, y: 0, w: 100, h: 100 }, distance)?.(ctx, distance, join);
  return lines.map((line) => line.map((p) => p.map((v) => +v.toFixed(3) + 0)));
}
const square: [number, number][] = [[0, 0], [100, 0], [100, 100], [0, 100]];

describe('outsetOutline', () => {
  it('runs outside whatever way the outline winds', () => {
    expect(trace([square], 5)).toEqual([[[-5, -5], [105, -5], [105, 105], [-5, 105]]]);
    expect(trace([[...square].reverse()], 5)).toEqual([[[-5, 105], [105, 105], [105, -5], [-5, -5]]]);
  });

  it('runs inside a hole whatever way that winds', () => {
    const hole: [number, number][] = [[40, 40], [60, 40], [60, 60], [40, 60]];
    expect(trace([[...square].reverse(), hole], 5)[1]).toEqual([[45, 45], [55, 45], [55, 55], [45, 55]]);
    expect(trace([square, [...hole].reverse()], 5)[1]).toEqual([[45, 55], [55, 55], [55, 45], [45, 45]]);
  });

  it('leaves an outline of several faces alone', () => {
    const face: [number, number][] = [[20, 20], [60, 20], [60, 60], [20, 60]];
    expect(trace([square, face], 5)).toEqual([]);
    expect(trace([square, [[90, 50], [90, 120], [120, 120], [120, 50]]], 5)).toEqual([]);
  });

  it('rounds or cuts outer corners only, so that nothing opens at an inner one', () => {
    const arrow: [number, number][] = [[0, 0], [100, 0], [100, 100], [50, 50], [0, 100]];
    const inner = [50, +(50 + 5 * Math.SQRT2).toFixed(3)];
    const mitred = trace([arrow], 5)[0];
    expect(mitred).toHaveLength(5);
    expect(mitred).toContainEqual(inner);
    const cut = trace([arrow], 5, 'bevel')[0];
    expect(cut).toHaveLength(9);
    expect(cut).toContainEqual(inner);
    expect(cut).not.toContainEqual([-5, -5]);
    const round = trace([arrow], 5, 'round')[0];
    expect(round).toContainEqual(inner);
    for (const [x, y] of round.filter((p) => p[0] < 0 && p[1] < 0)) expect(Math.hypot(x, y)).toBeCloseTo(5, 2);
  });

  it('leaves an outline alone whose hole is too narrow for the line', () => {
    const slit: [number, number][] = [[20, 46], [20, 54], [80, 54], [80, 46]];
    expect(trace([square, slit], 3)).toHaveLength(2);
    expect(trace([square, slit], 5)).toEqual([]);
  });

  it('cuts a needle beyond the mitre limit and closes a notch too narrow for the line', () => {
    const [needle] = trace([[[0, 0], [100, 2], [0, 4]]], 5);
    expect(Math.max(...needle.map((p) => p[0]))).toBeLessThan(101);
    const [notch] = trace([[[0, 0], [49, 0], [50, 1], [51, 0], [100, 0], [100, 100], [0, 100]]], 10);
    const top = notch.map(([, y]) => y).filter((y) => y < 50);
    expect(Math.min(...top)).toBeGreaterThan(-10.1);
    expect(Math.max(...top)).toBeLessThan(-9.9);
    // The same notch, wide enough, keeps its corner.
    expect(trace([[[0, 0], [0, 100], [100, 100], [100, 0], [80, 0], [50, 30], [20, 0]]], 5)[0])
      .toContainEqual([50, +(30 - 5 * Math.SQRT2).toFixed(3)]);
  });

  it('is the outline itself at no distance, inner corners included', () => {
    const arrow: [number, number][] = [[0, 0], [100, 0], [100, 100], [50, 50], [0, 100]];
    for (const distance of [0, 1e-9]) expect(trace([arrow], distance)).toEqual([arrow]);
  });
});
