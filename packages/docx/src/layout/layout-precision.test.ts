import { describe, expect, it } from 'vitest';
import { LAYOUT_LENGTH_RESOLUTION_PT, atMostWithinLayoutPrecision } from './layout-precision.js';

describe('atMostWithinLayoutPrecision', () => {
  it('accepts drift accumulated over many advances', () => {
    let cursorPt = 56.6;
    for (let line = 0; line < 60; line++) cursorPt += 12;
    const endPt = cursorPt + 60 - 1.1368683772161603e-13;
    expect(atMostWithinLayoutPrecision(60, endPt - cursorPt)).toBe(true);
  });

  it('keeps lengths one EMU apart distinct', () => {
    expect(atMostWithinLayoutPrecision(100 + 1 / 12700, 100)).toBe(false);
    expect(atMostWithinLayoutPrecision(100 + LAYOUT_LENGTH_RESOLUTION_PT / 2, 100)).toBe(true);
  });

  it('rejects NaN', () => {
    expect(atMostWithinLayoutPrecision(Number.NaN, 1)).toBe(false);
    expect(atMostWithinLayoutPrecision(1, Number.NaN)).toBe(false);
  });

  it('scales with coordinate magnitude beyond the layout resolution', () => {
    const large = 2 ** 40;
    expect(atMostWithinLayoutPrecision(large + 2 ** -12, large)).toBe(true);
  });
});
