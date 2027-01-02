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
 * finds again: one for `slices`, or one for each part of them where other text
 * of the container lies between. Without `fromStart` the container has text
 * before `runs`, so that occurrences cannot be counted.
 */
export function textQuoteWriter(
  runs: readonly SearchRun[], fromStart = true,
): (slices: readonly MatchRunSlice[]) => TextQuote[] {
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
  const quote = (start: number, end: number): TextQuote => {
    const text = flat.slice(start, end);
    let occurrences = known.get(text);
    if (!occurrences && fromStart) {
      known.set(text, occurrences = new Map());
      for (let at = flat.indexOf(text); at !== -1; at = flat.indexOf(text, at + 1)) {
        occurrences.set(at, occurrences.size);
      }
    }
    // Half of a surrogate pair would not survive being sent as UTF-8.
    const before = flat.slice(Math.max(0, start - MAX_GUARD_UNITS), start).replace(/^[\udc00-\udfff]/, '');
    const after = flat.slice(end, end + MAX_GUARD_UNITS).replace(/[\ud800-\udbff]$/, '');
    return { text, ...(occurrences ? { occurrence: occurrences.get(start) } : {}), before, after };
  };
  return (slices) => {
    const parts: [start: number, end: number][] = [];
    for (const [start, end] of slices
      .map(({ runIndex, start, end }) => [flatOffset(runStart[runIndex] + start), flatOffset(runStart[runIndex] + end)] as const)
      .sort(([left], [right]) => left - right)) {
      const last = parts.at(-1);
      if (last && start <= last[1]) last[1] = Math.max(last[1], end);
      else if (start < end) parts.push([start, end]);
    }
    return parts.map(([start, end]) => quote(start, end));
  };
}
