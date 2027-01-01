import { describe, expect, it } from 'vitest';
import { excelMeasuredLineRatios } from './office-auto-line.js';
import { farEastClassFromCharset, farEastClassFromCodePages, farEastFaceClass } from './far-east-class.js';

describe('excelMeasuredLineRatios (#1604 Excel rule over the measured face box)', () => {
  it('centres 1.3 × the box for the Far East class and keeps the box otherwise', () => {
    const box = { ascent: 0.985, descent: 0.302 };
    const far = excelMeasuredLineRatios(box, true)!;
    expect(far.ascentRatio).toBeCloseTo(0.985 + 0.15 * 1.287, 12);
    expect(far.descentRatio).toBeCloseTo(0.302 + 0.15 * 1.287, 12);
    expect(excelMeasuredLineRatios(box, false)).toEqual({ ascentRatio: 0.985, descentRatio: 0.302 });
  });

  it('declines an empty or non-finite box', () => {
    expect(excelMeasuredLineRatios({ ascent: 0, descent: 0 }, false)).toBeNull();
    expect(excelMeasuredLineRatios({ ascent: Number.NaN, descent: 0.2 }, true)).toBeNull();
  });
});

describe('farEastFaceClass (document record of the authored face)', () => {
  it('reads OS/2 code-page bits 17–20 from w:sig@csb0 before the charset', () => {
    expect(farEastClassFromCodePages('00020000')).toBe(true); // JIS/Japan
    expect(farEastClassFromCodePages('00100000')).toBe(true); // Chinese Traditional
    expect(farEastClassFromCodePages('200001FF')).toBe(false);
    expect(farEastClassFromCodePages('00200000')).toBe(false); // Johab, bit 21
    expect(farEastClassFromCodePages('zz')).toBeUndefined();
    expect(farEastClassFromCodePages('00000000')).toBeUndefined();
    expect(farEastFaceClass({ codePages: '000001FF', charset: 128 })).toBe(false);
  });

  it('falls back to the charset (signed in DrawingML) and to false', () => {
    expect(farEastClassFromCharset(-128)).toBe(true);
    expect(farEastClassFromCharset(134)).toBe(true);
    expect(farEastClassFromCharset(130)).toBe(false);
    expect(farEastClassFromCharset(0)).toBe(false);
    // DEFAULT_CHARSET names no code page.
    expect(farEastClassFromCharset(1)).toBeUndefined();
    expect(farEastFaceClass({ charset: 0x88 })).toBe(true);
    expect(farEastFaceClass({})).toBe(false);
  });
});
