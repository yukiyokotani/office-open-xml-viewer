import type { CanvasFontBoxProbeContext } from './canvas-font-box.js';

/**
 * Average character width of the face that paints a Canvas font, as a
 * fraction of the em: the OpenType OS/2 xAvgCharWidth definition of table
 * versions 0–2, the advances of the lowercase Latin letters and the space
 * weighted by their English letter frequencies (per mille). Office layout
 * reads xAvgCharWidth (GDI tmAveCharWidth, Word's adjustable Latin spaces);
 * the table itself is not observable from Canvas, so the same weighted
 * average is measured on the face that paints, for every face alike.
 */
const AVERAGE_WIDTH_WEIGHTS: ReadonlyArray<readonly [string, number]> = [
  ['a', 64], ['b', 14], ['c', 27], ['d', 35], ['e', 100], ['f', 20], ['g', 14],
  ['h', 42], ['i', 63], ['j', 3], ['k', 6], ['l', 35], ['m', 20], ['n', 56],
  ['o', 56], ['p', 17], ['q', 4], ['r', 49], ['s', 56], ['t', 71], ['u', 31],
  ['v', 10], ['w', 18], ['x', 3], ['y', 18], ['z', 2], [' ', 166],
];

/** {@link AVERAGE_WIDTH_WEIGHTS} over `advance(character)` (any unit),
 * divided by `em` in that unit; undefined when an advance is not finite. */
export function weightedAverageCharWidth(
  advance: (character: string) => number,
  em: number,
): number | undefined {
  if (!(em > 0)) return undefined;
  let total = 0;
  for (const [character, weight] of AVERAGE_WIDTH_WEIGHTS) {
    const width = advance(character);
    if (!Number.isFinite(width)) return undefined;
    total += width * weight;
  }
  const ratio = total / 1000 / em;
  return ratio > 0 ? ratio : undefined;
}

/** {@link weightedAverageCharWidth} of the Canvas font `font` measured at
 * `emPx` (`font` must be sized at `emPx`). The context's font is restored. */
export function measureWeightedAverageCharWidth(
  context: CanvasFontBoxProbeContext,
  font: string,
  emPx: number,
): number | undefined {
  const previous = context.font;
  try {
    context.font = font;
    return weightedAverageCharWidth((character) => context.measureText(character).width, emPx);
  } finally {
    context.font = previous;
  }
}
