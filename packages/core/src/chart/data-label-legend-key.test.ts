import { describe, expect, it } from 'vitest';
import type { LegendEntry } from './shared/legend.js';
import { drawBoundedDataLabelText } from './shared/data-labels.js';

describe('labels with a legend key', () => {
  it('keep their text beside the key where nothing cuts them', () => {
    const area = { x: 0, y: 0, w: 400, h: 300 };
    const entry = { label: '', color: '000000', marker: null, swatchStyle: 'fill' } as LegendEntry;
    for (let step = 0; step < 400; step++) {
      const width = 11.1 + step * 0.137;
      const drawn: string[] = [];
      const calls: Record<string, unknown> = {
        measureText: () => ({ width }), fillText: (text: string) => { drawn.push(text); }, getLineDash: () => [],
      };
      const ctx = new Proxy({ font: '10px sans-serif' } as Record<string, unknown>, {
        get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
        set: (target, key: string, value) => { target[key] = value; return true; },
      }) as unknown as CanvasRenderingContext2D;
      drawBoundedDataLabelText(
        ctx, '123', { kind: 'point', x: 200.3, y: 150, position: 'r' }, area, 10.3, '#000',
        { x: step * 0.0003, y: 0, xMode: 'factor', yMode: 'factor' }, area, undefined, { entry, ptToPx: 1.37, shapeRotationDeg: 0 },
      );
      expect(drawn).toEqual(['123']);
    }
  });
});
