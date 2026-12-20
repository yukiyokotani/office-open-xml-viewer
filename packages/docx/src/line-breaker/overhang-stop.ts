import { fitsLineWidth } from './fit-search.js';

/** WORD_KINSOKU_TABLES library policy: the overhang at which the line pass
 * laying out a paragraph with the established rules, to compare its farthest
 * hanging line with the tables' ({@link withOverhangStop}), may stop. */
let overhangStopPx: number | undefined;

/** Thrown out of a bounded line pass by a line whose ink overhang reaches
 * the stop {@link withOverhangStop} set. */
const OVERHANG_STOP: unique symbol = Symbol('overhang-stop');

/** Runs `layout` (a paragraph layout with one bounded line pass and no wrap
 * search) and returns `'reached'` as soon as a line of that pass runs its ink
 * past the band by `bound` px or more ({@link fitsLineWidth}); the layout
 * itself where none does. */
export function withOverhangStop<T>(bound: number, layout: () => T): T | 'reached' {
  const outer = overhangStopPx;
  overhangStopPx = bound;
  try {
    return layout();
  } catch (error) {
    if (error === OVERHANG_STOP) return 'reached';
    throw error;
  } finally {
    overhangStopPx = outer;
  }
}

/** Called by a bounded line pass as a line closes with its ink `overhangPx`
 * past the band: ends the pass where a stop is set and reached. */
export function stopAtOverhang(overhangPx: number): void {
  if (overhangStopPx !== undefined && fitsLineWidth(overhangStopPx, overhangPx)) throw OVERHANG_STOP;
}
