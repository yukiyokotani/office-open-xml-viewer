import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { countSpacingCharacters, hasCursiveJoining, resolvedBidiLevels } from '../character-spacing.js';
import { WORD_CURSIVE_LETTER_TRACKING } from './line-compatibility.js';
import { cursiveJoinAt, type GlyphInkBounds } from './text.js';
import type { JoinedTextPiece, TextDirection } from './types.js';

/** Unscaled advance and ink of a text shaped right to left. */
export type CursiveBox = GlyphInkBounds & Readonly<{ advancePt: number }>;

const ZWJ = '\u200D';
/** Soft hyphens leave the paint text; explicit bidi controls order it. */
const UNSPLITTABLE = /[\u00AD\u202A-\u202E\u2066-\u2069]/u;

/**
 * The joined forms of one tracked cursive operation and where each is drawn
 * (WORD_CURSIVE_LETTER_TRACKING), or undefined for the engine's own paint.
 *
 * Firefox and WebKit apply letterSpacing between joined letters, one pitch for
 * a letter or a ligature. That is the rule, and their paint is kept while the
 * pen moves forward. Chromium ignores letterSpacing in cursive scripts (CSS
 * Text 3, 8.2.1), and no engine exposes a glyph run. There each letter is
 * drawn by itself between the ZERO WIDTH JOINERs that select its joined form,
 * their purpose in the Unicode Standard. Which of the two an engine does is
 * measured on a letter of the text.
 *
 * The letters replace the text only where together they advance and ink as it
 * does and the face obeys the joiners. A ligature, or a face that shapes
 * across letters (Nastaliq), is drawn whole instead, without the letterSpacing
 * that would only undo its ligatures.
 *
 * Metrics do not show everything. Beside a joiner WebKit shifts marks and
 * their letters vertically in Apple's faces, and WebKit and Firefox leave a
 * bracket drawn alone unmirrored. An engine that spaces joins therefore draws
 * separate letters only past the floor, where its own pen runs backwards, and
 * only in text of letters alone.
 */
export function trackedCursivePieces(input: Readonly<{
  text: string;
  direction: TextDirection;
  scaleX: number;
  fontSizePt: number;
  /** The operation's visible advance in layout; reading starts at its right. */
  boxAdvancePt: number;
  spacingPt: (text: string) => number;
  /** Kashida justification lengthened the text; its kashidas stay connected. */
  elongated: boolean;
  /** Undefined where another face than the text's own draws it. */
  measure: (text: string, letterSpacingPt?: number) => CursiveBox | undefined;
}>): readonly JoinedTextPiece[] | undefined {
  void WORD_CURSIVE_LETTER_TRACKING;
  const { text, scaleX, spacingPt, measure } = input;
  if (UNSPLITTABLE.test(text)
    || resolvedBidiLevels(text, input.direction).some((level) => level % 2 === 0)) return undefined;
  const letter = [...text].find(hasCursiveJoining)!;
  const unspaced = measure(letter);
  const spaced = measure(letter, 1);
  if (!unspaced || !spaced) return undefined;
  const spacesJoins = spaced.advancePt > unspaced.advancePt + 0.5;
  if (spacesJoins && !(spacingPt(text) < 0 && /^[\p{L}\u0640]+$/u.test(text))) return undefined;
  const whole = measure(text);
  if (!whole) return undefined;
  // Above the rounding of an engine's advances (Firefox: 1/60 px), below a
  // visible shift.
  const same = (left: CursiveBox, right: CursiveBox | undefined): boolean => right !== undefined
    && (Object.keys(left) as (keyof CursiveBox)[])
      .every((key) => Math.abs(left[key] - right[key]) <= input.fontSizePt / 200);
  const letters: { text: string; plain: string; box: CursiveBox; pitchedPt: number }[] = [];
  const union = { advancePt: 0, xMinPt: Infinity, xMaxPt: -Infinity, ascentPt: -Infinity, descentPt: -Infinity };
  const ends = [...graphemeClusterOffsets(text), text.length];
  let start = 0;
  for (let index = 0; index < ends.length; index += 1) {
    const end = ends[index]!;
    // An alef without a pitch of its own is part of the lam before it.
    if (index + 1 < ends.length && countSpacingCharacters(text, end, ends[index + 1]).pitchBearing === 0) continue;
    const plain = text.slice(start, end);
    const joined = (cursiveJoinAt(text, start) ? ZWJ : '') + plain + (cursiveJoinAt(text, end) ? ZWJ : '');
    const box = measure(joined);
    if (!box) return undefined;
    union.advancePt += box.advancePt;
    const xPt = whole.advancePt - union.advancePt;
    union.xMinPt = Math.min(union.xMinPt, xPt + box.xMinPt);
    union.xMaxPt = Math.max(union.xMaxPt, xPt + box.xMaxPt);
    union.ascentPt = Math.max(union.ascentPt, box.ascentPt);
    union.descentPt = Math.max(union.descentPt, box.descentPt);
    letters.push({ text: joined, plain, box, pitchedPt: box.advancePt * scaleX + spacingPt(plain) });
    start = end;
  }
  const joins = letters.filter((letter) => letter.text !== letter.plain);
  const separable = same(union, whole)
    && (joins.length === 0 || joins.some((letter) => !same(letter.box, measure(letter.plain))));
  if (spacesJoins && !(separable && letters.some((letter) => letter.pitchedPt < 0))) return undefined;
  let penPt = input.boxAdvancePt;
  if (!separable) return [{ text, offsetPt: penPt - whole.advancePt * scaleX }];
  return letters.flatMap(({ text: joined, plain, box, pitchedPt }) => {
    const widthPt = box.advancePt * scaleX;
    const pieces = [{ text: joined, offsetPt: penPt - widthPt }];
    penPt -= Math.max(0, pitchedPt);
    if (input.elongated && plain === '\u0640') {
      for (let gapPt = pitchedPt - widthPt; gapPt > 0 && widthPt > 0; gapPt -= widthPt) {
        pieces.push({ text: joined, offsetPt: penPt + pitchedPt - widthPt - gapPt });
      }
    }
    return pieces;
  });
}
