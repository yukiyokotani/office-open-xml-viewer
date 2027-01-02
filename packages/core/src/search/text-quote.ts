import { sliceRange, type MatchRunSlice, type SearchRun } from './text-index';

/**
 * Text inside one container: a paragraph, a text body or a table cell.
 *
 * It is compared, case included, with the text of the container's runs joined
 * without a separator. Paragraph ends, line breaks and tabs are not part of that
 * text, and U+0009, U+000A, U+000B and U+000D are left out of the quote too, so
 * a quote may have them where the document has a tab or a break. A quote without
 * any other character is not found.
 */
export interface TextQuote {
  /** The quoted text. */
  text: string;
  /** Which occurrence of `text` in the container, from 0. Every occurrence
   *  counts, also one that overlaps another or does not fit `before` and
   *  `after`. When omitted, exactly one occurrence must fit. */
  occurrence?: number;
  /** The text directly before the quoted one. Its last 32 UTF-16 units count. */
  before?: string;
  /** The text directly after the quoted one. Its first 32 UTF-16 units count. */
  after?: string;
}

const MAX_GUARD_UNITS = 32;

const flatten = (text: string): string => text.replace(/[\t\n\v\r]/g, '');

/** The text of a container with these `runs`, which share it out. */
export function containerText(runs: readonly SearchRun[]) {
  const runStart: number[] = [];
  let text = '';
  for (const run of runs) {
    runStart.push(text.length);
    text += run.text;
  }
  const flat = flatten(text);
  const index = { text, runStart, runCount: runs.length };
  return {
    runStart, flat, guardUnits: MAX_GUARD_UNITS,
    /** The slices of the runs from one offset of the joined text to another. */
    slices: (from: number, to: number = text.length): MatchRunSlice[] => from < to ? sliceRange(index, from, to) : [],
    // Where each character of `flat` is in `text`, when some were left out.
    offsets: flat.length === text.length ? undefined
      : Array.from(text.matchAll(/[^\t\n\v\r]/g), (match) => match.index),
  };
}

/**
 * Writes quotes of a container with these `runs`, which `textQuoteResolver`
 * finds again: the quote of the text from the start of the first of `slices` to
 * the end of the last, in the order of `runs`. Nothing when that has no text.
 */
export function textQuoteWriter(
  runs: readonly SearchRun[],
): (slices: readonly MatchRunSlice[]) => TextQuote | undefined {
  const { runStart, flat, offsets } = containerText(runs);
  /** The number of characters of `flat` before the offset `at` of the text. */
  const flatOffset = (at: number): number => {
    if (!offsets) return at;
    let low = 0;
    let high = offsets.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (offsets[middle] < at) low = middle + 1;
      else high = middle;
    }
    return low;
  };
  /** For each quoted text, where it occurs: from the start to the number. */
  const known = new Map<string, Map<number, number>>();
  return (slices) => {
    let from = Infinity;
    let to = 0;
    for (const { runIndex, start, end } of slices) {
      from = Math.min(from, runStart[runIndex] + start);
      to = Math.max(to, runStart[runIndex] + end);
    }
    if (from >= to) return undefined;
    const start = flatOffset(from);
    const end = flatOffset(to);
    const text = flat.slice(start, end);
    if (text === '') return undefined;
    let occurrences = known.get(text);
    if (!occurrences) {
      known.set(text, occurrences = new Map());
      for (let at = flat.indexOf(text); at !== -1; at = flat.indexOf(text, at + 1)) {
        occurrences.set(at, occurrences.size);
      }
    }
    // Half of a surrogate pair would not survive being sent as UTF-8.
    const before = flat.slice(Math.max(0, start - MAX_GUARD_UNITS), start).replace(/^[\udc00-\udfff]/, '');
    const after = flat.slice(end, end + MAX_GUARD_UNITS).replace(/[\ud800-\udbff]$/, '');
    return { text, occurrence: occurrences.get(start), before, after };
  };
}
