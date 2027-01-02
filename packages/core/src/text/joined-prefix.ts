/** U+0640, which joins on both sides. */
const TATWEEL = '\u0640';

/** An Arabic letter that joins to the letter before it, with the marks between.
 * Hamza (U+0621) and high hamza (U+0674) do not join (Joining_Type U). */
const JOINING = /\p{M}*(?:[\u0640\u200d]|(?![\u0621\u0674])(?=\p{L})\p{Script=Arabic})/uy;

/**
 * The advance of `text` from `start` to `end` with its last letter in the form that it has
 * in `text`, or undefined where that is the form of the part by itself.
 *
 * Arabic letters are drawn joined. Cut off inside a word, the last letter of a
 * prefix takes the form of a word's end, which can be wider than the rest of the
 * word. Before a tatweel it keeps a joined form, and the advance of the
 * tatweel is known. (A ZERO WIDTH JOINER would say the same, but Chromium's
 * Canvas measures the unjoined form before it.) A letter that joins to nothing
 * after it is the same before a tatweel. Where the face has no tatweel, the one
 * of a fallback face does the same.
 *
 * It is the form before a tatweel, not before the letter that follows: a face
 * with forms for certain pairs of letters, or that kerns them, sets the two
 * elsewhere, by up to about half a letter (Amiri, Nastaliq faces).
 */
export function joinedPrefixAdvance(
  text: string, end: number, measure: (text: string) => number, tatweel = () => measure(TATWEEL), start = 0,
): number | undefined {
  if (end <= start || end >= text.length) return undefined;
  JOINING.lastIndex = end;
  return JOINING.test(text) ? measure(text.slice(start, end) + TATWEEL) - tatweel() : undefined;
}
