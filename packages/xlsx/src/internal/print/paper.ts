/** Printed lengths are whole dots of 1/600 inch. */
export const DOTS_PER_INCH = 600;

const LETTER = 1;
const A4 = 9;

const inches = (width: number, height: number): readonly [number, number] => [width, height];
const mm = (width: number, height: number): readonly [number, number] => [width / 25.4, height / 25.4];

/** Width and height in inches of `pageSetup@paperSize`: a selection without the
 *  Japanese and Chinese envelopes and the oversized forms. The numbers are those of
 *  the Windows DMPAPER constants, which ECMA-376 §18.3.1.63 lists by name; where
 *  the two give a different size (12 and 13 are JIS sizes), Windows counts. */
const PAPER: Readonly<Record<number, readonly [number, number]>> = {
  1: inches(8.5, 11), 2: inches(8.5, 11), 3: inches(11, 17), 4: inches(17, 11),
  5: inches(8.5, 14), 6: inches(5.5, 8.5), 7: inches(7.25, 10.5), 8: mm(297, 420),
  9: mm(210, 297), 10: mm(210, 297), 11: mm(148, 210), 12: mm(257, 364), 13: mm(182, 257),
  14: inches(8.5, 13), 15: mm(215, 275), 16: inches(10, 14), 17: inches(11, 17),
  18: inches(8.5, 11), 19: inches(3.875, 8.875), 20: inches(4.125, 9.5),
  21: inches(4.5, 10.375), 22: inches(4.75, 11), 23: inches(5, 11.5), 24: inches(17, 22),
  25: inches(22, 34), 26: inches(34, 44), 27: mm(110, 220), 28: mm(162, 229),
  29: mm(324, 458), 30: mm(229, 324), 31: mm(114, 162), 32: mm(114, 229), 33: mm(250, 353),
  34: mm(176, 250), 35: mm(176, 125), 36: mm(110, 230), 37: inches(3.875, 7.5),
  38: inches(3.625, 6.5), 39: inches(14.875, 11), 40: inches(8.5, 12), 41: inches(8.5, 13),
  42: mm(250, 353), 43: mm(100, 148), 44: inches(9, 11), 45: inches(10, 11),
  46: inches(15, 11), 47: mm(220, 220), 54: inches(8.5, 11),
  55: mm(210, 297), 61: mm(148, 210), 62: mm(182, 257), 66: mm(420, 594), 67: mm(297, 420), 69: mm(200, 148), 70: mm(105, 148),
  75: inches(11, 8.5), 76: mm(420, 297), 77: mm(297, 210), 78: mm(210, 148), 79: mm(364, 257),
  80: mm(257, 182), 81: mm(148, 100), 82: mm(148, 200), 83: mm(148, 105), 88: mm(128, 182),
  89: mm(182, 128), 90: inches(12, 11),
};

export interface PaperDots {
  readonly width: number;
  readonly height: number;
}

/** The paper of a sheet. A4 without a `pageSetup`, Letter if that names no size
 *  or one that is not in the table. `paperWidth` and `paperHeight` do not count. */
export function paperOf(
  setup: { readonly paperSize?: number; readonly orientation?: string } | undefined,
): PaperDots {
  const size = setup ? PAPER[setup.paperSize ?? LETTER] ?? PAPER[LETTER] : PAPER[A4];
  const [width, height] = size.map((length) => Math.round(length * DOTS_PER_INCH));
  return setup?.orientation === 'landscape' ? { width: height, height: width } : { width, height };
}
