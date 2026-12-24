import { describe, expect, it } from 'vitest';
import { chartFaceList, chartFallbackFontStack, chartFontSubstitute, textLineBox, withTextLineBoxes } from './fonts.js';

describe('chart font substitutions', () => {
  it('inserts a loaded substitute after the authored face and the Calibri head', () => {
    const chart = { fontSubstitutions: { calibri: 'Carlito', 'brand face': 'Brand Served' } };
    expect(chartFaceList('Brand Face', chart)).toBe('"Brand Face", "Brand Served"');
    expect(chartFallbackFontStack(chart)).toBe('Calibri, "Carlito", Arial, sans-serif');
    expect(chartFallbackFontStack()).toBe('Calibri, Arial, sans-serif');
  });

  it('never resolves a document face through the object prototype', () => {
    const chart = { fontSubstitutions: { calibri: 'Carlito' } };
    for (const face of ['constructor', 'toString', 'hasOwnProperty', '__proto__', 'valueOf']) {
      expect(chartFontSubstitute(chart, face)).toBeUndefined();
      expect(chartFaceList(face, chart)).toBe(`"${face}"`);
    }
  });

  it('ignores non-string values', () => {
    const chart = { fontSubstitutions: { odd: 42 } as unknown as Record<string, string> };
    expect(chartFontSubstitute(chart, 'Odd')).toBeUndefined();
  });
});

describe('textLineBox', () => {
  /** A canvas whose faces have the ascent `ascent()` per em. */
  const canvas = (ascent: () => number) => {
    const measured: string[] = [];
    const ctx = {
      font: '10px serif',
      measureText() {
        measured.push(ctx.font);
        const size = Number(/([\d.]+)px/.exec(ctx.font)![1]);
        return { width: size, fontBoundingBoxAscent: ascent() * size, fontBoundingBoxDescent: 0.25 * size };
      },
    };
    return { ctx: ctx as unknown as CanvasRenderingContext2D, measured };
  };

  it('is measured once for a font at all its sizes in one paint', () => {
    const { ctx, measured } = canvas(() => 1);
    withTextLineBoxes(() => {
      for (const size of [9, 12, 9]) expect(textLineBox(ctx, `${size}px Arial`)).toEqual({ ascent: 1, height: 1.25 });
      // A paint inside this one, such as that of a combined family, shares them.
      withTextLineBoxes(() => textLineBox(ctx, '9px Arial'));
      textLineBox(ctx, '9px Arial');
      expect(measured).toHaveLength(1);
      textLineBox(ctx, 'bold 9px Arial');
      textLineBox(ctx, '9px Calibri');
      expect(measured).toHaveLength(3);
    });
    expect(ctx.font).toBe('10px serif');
  });

  it('is measured again by another context and in the next paint', () => {
    let ascent = 1;
    const { ctx, measured } = canvas(() => ascent);
    const other = canvas(() => 0.5);
    const paint = (target: CanvasRenderingContext2D) => withTextLineBoxes(() => textLineBox(target, '9px Arial').ascent);
    expect(paint(ctx)).toBe(1);
    withTextLineBoxes(() => {
      textLineBox(ctx, '9px Arial');
      expect(textLineBox(other.ctx, '9px Arial').ascent).toBe(0.5);
    });
    // A face that loaded in between.
    ascent = 0.75;
    expect(paint(ctx)).toBe(0.75);
    expect(() => withTextLineBoxes(() => { throw new Error('paint'); })).toThrow('paint');
    textLineBox(ctx, '9px Arial');
    textLineBox(ctx, '9px Arial');
    expect(measured).toHaveLength(5);
  });
});
