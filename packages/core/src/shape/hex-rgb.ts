/**
 * The first three byte pairs of a hex colour (no `#`) as `[r, g, b]`, without
 * validation: a malformed pair is `NaN`, so a CSS colour built from it is one
 * the canvas ignores. `hex6ToRgb` refuses a malformed colour instead. Callers
 * strip a leading `#` and read the alpha byte themselves, because they differ
 * in what they accept there.
 */
export function hexRgb(hex: string): [number, number, number] {
  return [
    parseInt(hex.slice(0, 2), 16),
    parseInt(hex.slice(2, 4), 16),
    parseInt(hex.slice(4, 6), 16),
  ];
}
