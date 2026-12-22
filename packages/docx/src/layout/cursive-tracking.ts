import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { bidiPlacedOffsets, resolvedBidiLevels } from '../character-spacing.js';
import { cursiveJoinAt } from './text.js';
import type { JoinedTextPiece, TextDirection } from './types.js';

/** Unscaled advance and vertical ink of one shaped text. */
export interface CursiveMeasurement {
  readonly advancePt: number;
  readonly ascentPt?: number;
  readonly descentPt?: number;
}

const ZWJ = '\u200D';
const ZWNJ = '\u200C';
/** Soft hyphens leave the paint text; explicit bidi controls order it. */
const UNSPLITTABLE = /[\u00AD\u202A-\u202E\u2066-\u2069]/u;
/** The obligatory lam-alef ligature (Unicode Standard, Arabic): lam, its
 * marks, alef. Two characters, so it takes their two pitches. */
const LAM_ALEF = /\u0644\p{M}*[\u0622\u0623\u0625\u0627]\p{M}*$/u;

/**
 * The joined forms of one tracked cursive operation and where each is drawn.
 *
 * Word tracks cursive text letter by letter (w:spacing, §17.3.2.35, each
 * advance floored at zero) and keeps the joined forms. Canvas cannot be asked
 * for that: Chromium ignores letterSpacing in Arabic, Syriac and N'Ko, while
 * Firefox and WebKit apply it but run backwards past the floor, and Firefox
 * also spaces marks away from their base. No engine exposes a glyph run. Each
 * unit is therefore drawn by itself with the join controls that select its
 * form in isolation, their purpose in the Unicode Standard (ZWJ where it
 * joins).
 *
 * The final edge of a right-to-left unit takes ZWNJ where it does not join.
 * It changes no form, but Playwright's WebKit loses the vertical offset of
 * the first glyph in visual order, a final mark or a decomposed dot, and
 * would shift that unit off the baseline; a blank glyph takes that place.
 * (Not at a leading edge, where the Universal Shaping Engine of N'Ko and
 * Adlam puts a dotted circle after it.)
 *
 * Units are measured in the direction they are drawn in. In a left-to-right
 * paragraph an outer join control takes the paragraph's level (UAX#9 X9), and
 * Chromium and Firefox then shape the letter apart from it, unjoined.
 *
 * A cut is made only where the face shapes both sides as it shapes the whole:
 * their advances add up and their ink keeps its height. A ligature stays one
 * unit. A face that shapes across letters (Nastaliq, some Naskh) fails that
 * test, and so does one reached by font fallback where the engine (WebKit,
 * sometimes Firefox) draws the join control from another face and the letter
 * unjoined. Then the operation keeps the engine's own paint (undefined),
 * except past the floor, where whatever can be cut stacks and the pen never
 * runs backwards.
 */
export function trackedCursivePieces(input: Readonly<{
  text: string;
  direction: TextDirection;
  scaleX: number;
  fontSizePt: number;
  /** The operation's retained advance: right-to-left pens start at its end. */
  boxAdvancePt: number;
  spacingPt: (text: string) => number;
  measure: (text: string, direction: TextDirection) => CursiveMeasurement | undefined;
}>): readonly JoinedTextPiece[] | undefined {
  const { text, direction, scaleX } = input;
  if (UNSPLITTABLE.test(text)) return undefined;
  const natural = input.measure(text, direction);
  if (!natural) return undefined;
  // Above the rounding of an engine's advances (Firefox: 1/60 px), below a
  // visible shift.
  const tolerancePt = input.fontSizePt / 200;
  const same = (left = 0, right = 0): boolean => Math.abs(left - right) <= tolerancePt;
  const levels = resolvedBidiLevels(text, direction);
  const cuts = [...graphemeClusterOffsets(text), text.length];
  const part = (start: number, end: number) => {
    const own: TextDirection = levels[start]! % 2 === 1 ? 'rtl' : 'ltr';
    const drawn = (cursiveJoinAt(text, start) ? ZWJ : '') + text.slice(start, end)
      + (cursiveJoinAt(text, end) ? ZWJ : own === 'rtl' ? ZWNJ : '');
    return { text: drawn, start, end, direction: own, ...(input.measure(drawn, own) ?? { advancePt: Number.NaN }) };
  };
  const units: ReturnType<typeof part>[] = [];
  let contextual = false;
  for (let from = 0, next = 0; from < text.length;) {
    let to = next;
    while (to < cuts.length - 1 && levels[cuts[to]!] === levels[from]) to += 1;
    const end = cuts[to]!;
    const whole = part(from, end);
    let start = from;
    for (; next <= to; next += 1) {
      const cut = cuts[next]!;
      if (cut < end) {
        const following = cuts[next + 1]!;
        if (LAM_ALEF.test(text.slice(start, following))) continue;
        const left = part(from, cut);
        const right = part(cut, end);
        if (!same(left.advancePt + right.advancePt, whole.advancePt)
          || !same(Math.max(left.ascentPt ?? 0, right.ascentPt ?? 0), whole.ascentPt)
          || !same(Math.max(left.descentPt ?? 0, right.descentPt ?? 0), whole.descentPt)) {
          contextual = true;
          continue;
        }
      }
      units.push(part(start, cut));
      start = cut;
    }
    from = end;
  }
  const advances = units.map((unit) =>
    unit.advancePt * scaleX + input.spacingPt(text.slice(unit.start, unit.end)));
  const exact = same(units.reduce((sum, unit) => sum + unit.advancePt, 0), natural.advancePt);
  if ((contextual || !exact) && !advances.some((advancePt) => advancePt < 0)) return undefined;
  if (!exact) {
    const offsetPt = direction === 'rtl' ? input.boxAdvancePt - natural.advancePt * scaleX : 0;
    return [{ text, offsetPt, direction }];
  }
  let penPt = 0;
  const items = units.map((unit, index) => {
    const xPt = penPt;
    const advancePt = Math.max(0, advances[index]!);
    penPt += advancePt;
    return { xPt, advancePt, drawnAdvancePt: unit.advancePt * scaleX, level: levels[unit.start]! };
  });
  const shiftPt = direction === 'rtl' ? input.boxAdvancePt - penPt : 0;
  return bidiPlacedOffsets(items).map((xPt, index) => ({
    text: units[index]!.text,
    offsetPt: xPt + shiftPt,
    direction: units[index]!.direction,
  }));
}
