import { expect, it } from 'vitest';
import { getPresetTextRect, resolvePresetGeometryPaths } from '../../../core/src/shape/preset-geometry/geometry.js';
import { appendGeometryPath, type GeometryPathSink } from '../../../core/src/shape/path-data.js';
import PRESETS from '../../../core/src/shape/preset-geometry/presets.json';
import { presetReach } from './shape.js';

it('covers the paths and the text rectangle of every preset', () => {
  let seed = 7;
  const random = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
  const beyond: string[] = [];
  const names = Object.keys(PRESETS);
  expect(names.length).toBe(186);
  for (const name of names) {
    for (const [w, h] of [[100, 100], [400, 20], [20, 400], [1000, 3]]) {
      for (let i = 0; i < 40; i++) {
        // No adjust values, then values up to 1, 2 and 10 times a side.
        const most = [1, 2, 10][i % 3] * 100_000;
        const adj = i === 0 ? [] : Array.from({ length: 8 }, () => Math.round((random() * 2 - 1) * most));
        const reach = presetReach(w, h, adj) + 1e-6;
        let over = 0;
        let last = [0, 0];
        const include = (...points: number[]) => {
          last = points.slice(-2);
          for (let p = 0; p < points.length; p += 2) {
            over = Math.max(over, -points[p], points[p] - w, -points[p + 1], points[p + 1] - h);
          }
        };
        const sink = {
          moveTo: include, lineTo: include, quadraticCurveTo: include, closePath() {},
          bezierCurveTo(...to: number[]) {
            const points = [...last, ...to];
            const at = (t: number, axis: number) => [1, 3, 3, 1].reduce((sum, factor, k) =>
              sum + factor * (1 - t) ** (3 - k) * t ** k * points[2 * k + axis], 0);
            for (let step = 1; step <= 16; step++) include(at(step / 16, 0), at(step / 16, 1));
          },
          ellipse(cx: number, cy: number, rx: number, ry: number, _turn: number, from: number, to: number) {
            for (let step = 0; step <= 16; step++) {
              const angle = from + (to - from) * step / 16;
              include(cx + rx * Math.cos(angle), cy + ry * Math.sin(angle));
            }
          },
        } as Partial<GeometryPathSink> as GeometryPathSink;
        for (const { path } of resolvePresetGeometryPaths(name, w, h, adj)!) appendGeometryPath(sink, path);
        include(...(getPresetTextRect(name, w, h, adj) ?? [0, 0]));
        if (over > reach) beyond.push(`${name} ${w}x${h} ${adj}`);
      }
    }
  }
  expect(beyond).toEqual([]);
});
