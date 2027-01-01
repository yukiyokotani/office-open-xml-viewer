import { expect, it } from 'vitest';
import { measureDrawingMlAdvance } from './measure.js';

it('leaves no spacing behind where the caller\'s spacing reads as empty', () => {
  // Chromium reads '' after save() while no spacing was set, and ignores the
  // assignment of ''.
  let spacing = '';
  const ctx = {
    get letterSpacing() { return spacing; }, set letterSpacing(value: string) { if (value) spacing = value; },
    measureText: (text: string) => ({ width: text.length * (10 + (parseFloat(spacing) || 0)) }),
  } as unknown as CanvasRenderingContext2D;
  expect(measureDrawingMlAdvance(ctx, 'abc', 3)).toBe(36);
  expect(spacing).toBe('0px');
  expect(ctx.measureText('abc').width).toBe(30);
});
