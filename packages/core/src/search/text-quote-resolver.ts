import type { containerText, TextQuote } from './text-quote';
import type { MatchRunSlice, SearchRun } from './text-index';

/** The start of the quoted text in `text`, which is flat already. An occurrence
 *  that is named but does not fit is not replaced by another one. */
function quoteStart(
  text: string, { occurrence: wanted }: TextQuote, needle: string, before: string, after: string,
): number | 'not-found' | 'ambiguous' {
  if (needle === '') return 'not-found';
  let found: number | 'not-found' = 'not-found';
  let occurrence = 0;
  for (let at = text.indexOf(needle); at !== -1; at = text.indexOf(needle, at + 1)) {
    const fits = text.endsWith(before, at) && text.startsWith(after, at + needle.length);
    if (wanted != null) {
      if (occurrence++ === wanted) return fits ? at : 'not-found';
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
 * of the runs as given, control characters included. `read` is `containerText`,
 * handed in by the caller: modules that are loaded with the first marks use this
 * one, and the bundler would take what it imports out of the entry's chunk.
 */
export function textQuoteResolver(
  runs: readonly SearchRun[], read: typeof containerText,
): (quote?: TextQuote) => MatchRunSlice[] | 'not-found' | 'ambiguous' {
  const { flat, offsets, slices, guardUnits } = read(runs);
  const flatten = (text: string | undefined): string => text ? read([{ text }]).flat : '';
  return (quote) => {
    if (quote == null) return flat === '' ? [] : slices(0);
    const needle = flatten(quote.text);
    const start = quoteStart(flat, quote, needle,
      flatten(quote.before).slice(-guardUnits), flatten(quote.after).slice(0, guardUnits));
    if (typeof start === 'string') return start;
    const last = start + needle.length - 1;
    return slices(offsets ? offsets[start] : start, (offsets ? offsets[last] : last) + 1);
  };
}
