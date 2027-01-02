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

/** The start of the quoted text in `text`, which is flat already. An occurrence
 *  that is named but does not fit is not replaced by another one. */
function quoteStart(text: string, quote: TextQuote, needle: string): number | 'not-found' | 'ambiguous' {
  if (needle === '') return 'not-found';
  const before = flatten(quote.before ?? '').slice(-MAX_GUARD_UNITS);
  const after = flatten(quote.after ?? '').slice(0, MAX_GUARD_UNITS);
  let found: number | 'not-found' = 'not-found';
  let occurrence = 0;
  for (let at = text.indexOf(needle); at !== -1; at = text.indexOf(needle, at + 1)) {
    const fits = text.endsWith(before, at) && text.startsWith(after, at + needle.length);
    if (quote.occurrence != null) {
      if (occurrence++ === quote.occurrence) return fits ? at : 'not-found';
    } else if (fits) {
      if (found !== 'not-found') return 'ambiguous';
      found = at;
    }
  }
  return found;
}

/**
 * Looks up quotes in a container with these `runs`. The result names the slices
 * of the quoted text, or of all of the text without a quote. Offsets are those
 * of the runs as given, control characters included.
 */
export function textQuoteResolver(
  runs: readonly SearchRun[],
): (quote?: TextQuote) => MatchRunSlice[] | 'not-found' | 'ambiguous' {
  const runStart: number[] = [];
  let text = '';
  for (const run of runs) {
    runStart.push(text.length);
    text += run.text;
  }
  const index = { text, runStart, runCount: runs.length };
  const flat = flatten(text);
  // Where each character of `flat` is in `text`, when some were left out.
  let offsets: number[] | undefined;
  return (quote) => {
    if (!quote) return flat === '' ? [] : sliceRange(index, 0, text.length);
    const needle = flatten(quote.text);
    const start = quoteStart(flat, quote, needle);
    if (typeof start === 'string') return start;
    const last = start + needle.length - 1;
    if (flat.length === text.length) return sliceRange(index, start, last + 1);
    offsets ??= Array.from(text.matchAll(/[^\t\n\v\r]/g), (match) => match.index);
    return sliceRange(index, offsets[start], offsets[last] + 1);
  };
}
