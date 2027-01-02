import { containerText, flatten, MAX_GUARD_UNITS, type TextQuote } from './text-quote';
import { sliceRange, type MatchRunSlice, type SearchRun } from './text-index';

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
  const { index, flat, offsets } = containerText(runs);
  return (quote) => {
    if (!quote) return flat === '' ? [] : sliceRange(index, 0, index.text.length);
    const needle = flatten(quote.text);
    const start = quoteStart(flat, quote, needle);
    if (typeof start === 'string') return start;
    const last = start + needle.length - 1;
    return sliceRange(index, offsets ? offsets[start] : start, (offsets ? offsets[last] : last) + 1);
  };
}
