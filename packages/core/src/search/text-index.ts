/**
 * Format-agnostic in-document text search (IX2 — findText).
 *
 * All three formats (docx / pptx / xlsx) already emit their rendered text as an
 * ordered list of runs through `onTextRun` (the same stream IX1 turned into the
 * hyperlink-aware selection overlay). A run is the atomic drawn text segment: a
 * docx line-piece, a pptx shape run, an xlsx cell. Search is therefore the same
 * problem in every format — concatenate the run texts, match a query against the
 * joined string, and map each match back to the run(s) it fell on so the viewer
 * can draw a highlight box over the right glyphs. That reverse mapping is the
 * only subtle part (a query can straddle two runs — "Hello" split as "Hel"+"lo"),
 * and it is pure string/index math with no DOM or geometry, so it lives here in
 * `core` and is shared, not re-implemented per package.
 *
 * What stays out of core: turning a matched run-slice into a pixel rectangle
 * needs the run's font + `measureText`, which is renderer/DOM territory and
 * differs per format (docx flat spans, pptx shape-relative + rotation, xlsx cell
 * rects). Each package owns that final step; core owns the index + the match →
 * run-slice resolution.
 *
 * Normalization (IX2 default, integrator may veto): case-insensitive by default
 * (`caseSensitive: false`), matching a browser's Ctrl+F. Full-/half-width (zenkaku
 * ↔ hankaku) folding and diacritic-insensitive matching are intentionally NOT
 * done in this minimal pass — they are locale-sensitive and easy to get subtly
 * wrong; a later opt-in can add them without changing this contract. Case
 * folding is length-preserving (see {@link foldPreservingLength}): the few code
 * points whose lowercase changes UTF-16 length (e.g. U+0130 İ) match by
 * identity only, so match offsets always index the original text.
 */

/**
 * The minimal shape the index needs from a rendered run: just its text. Each
 * package passes its own richer run info (which also carries geometry) — this is
 * structurally satisfied by `DocxTextRunInfo`, `PptxTextRunInfo`,
 * `XlsxTextRunInfo`, etc., so a caller hands its `runs[]` straight in.
 */
export interface SearchRun {
  text: string;
}

/**
 * A precomputed search index over an ordered run list. `text` is the runs joined
 * in order (no separator — runs are adjacent drawn segments); `runStart[i]` is
 * the character offset in `text` where run `i` begins, so a match position in
 * `text` can be resolved back to a (run, offset-within-run) pair by binary
 * search. `folded` is the case-folded form used for matching when the search is
 * case-insensitive. INVARIANT: `folded.length === text.length` — guaranteed by
 * {@link foldPreservingLength} — so a match offset found in `folded` indexes
 * `text` directly. (A whole-string `toLowerCase()` does NOT hold this: e.g.
 * U+0130 İ lowercases to "i" + U+0307 combining dot, 1 → 2 UTF-16 code units,
 * which would shift every later match right by the delta and could even push a
 * match range past `text.length`, hanging the slice walk.)
 */
export interface TextIndex {
  /** The concatenated run texts, in run order. */
  readonly text: string;
  /** Lower-cased twin of {@link text}, for case-insensitive matching. */
  readonly folded: string;
  /** `runStart[i]` = offset in `text` where run `i` starts. Length = run count. */
  readonly runStart: readonly number[];
  /** The run count (so callers need not keep the original array alongside). */
  readonly runCount: number;
}

/**
 * The slice of one run a match covers: the run's index in the original `runs[]`
 * and the `[start, end)` character range within that run's own `text`. A match
 * that straddles N runs yields N of these (the first sliced from its start
 * offset to the run end, the last from 0 to its end offset, any middle run
 * whole). The viewer measures each slice against that run's font to get a pixel
 * rectangle.
 */
export interface MatchRunSlice {
  /** Index into the original `runs[]` handed to {@link buildTextIndex}. */
  runIndex: number;
  /** Start offset within `runs[runIndex].text` (inclusive). */
  start: number;
  /** End offset within `runs[runIndex].text` (exclusive). */
  end: number;
}

/**
 * One query match: its ordinal position among all matches (`matchIndex`, 0-based,
 * in document order) and the run-slices it covers (`slices`, one per run the
 * match touches, in run order). `slices` is never empty for a non-empty query.
 */
export interface TextMatch {
  matchIndex: number;
  /** Index of the term that produced this match in the caller's query array
   *  (0 for a string query). */
  term: number;
  slices: MatchRunSlice[];
  /** The {@link FindTerm.color} of the term that produced this match, when it
   *  set one. */
  color?: string;
}

/**
 * One search term with its own highlight colour or its own matching options.
 * Its matches are drawn in `color` instead of the viewer's
 * `findHighlightColors.match`, so one query can show several kinds of hit apart
 * (say, search terms and flagged phrases). The active match always uses
 * `findHighlightColors.active`.
 */
export interface FindTerm {
  /** The text to find. */
  text: string;
  /** CSS background for this term's matches. Omit to use the match colour. */
  color?: string;
  /** Match case exactly for this term. Omit to use the query's option. */
  caseSensitive?: boolean;
  /** Match only whole words for this term. Omit to use the query's option. */
  wholeWord?: boolean;
}

/**
 * What to search for: one term, or several searched together and highlighted
 * at once. A term may be a {@link FindTerm} to give it its own colour or
 * options.
 */
export type FindQuery = string | readonly (string | FindTerm)[];

/** A {@link FindTerm} as the matcher reads it: options resolved, and `term`
 *  its index in the caller's query. */
export interface SearchTerm {
  text: string;
  term: number;
  caseSensitive: boolean;
  wholeWord: boolean;
  color?: string;
}

/** How a query matches. Each option is the default for the terms that do not
 *  set their own. */
export interface FindMatchesOptions {
  /**
   * Match case exactly. Default `false` (case-insensitive, like a browser's
   * find-in-page). IX2 default — an integrator can pass `true`.
   */
  caseSensitive?: boolean;
  /**
   * Only match whole words. Default `false`. A match is rejected when a word
   * character sits on either side of it AND the match's own edge character on
   * that side is also a word character — the same boundary a regex `\b`
   * draws, so `"cat"` does not match inside `"concatenate"` while `"C++"` still
   * matches in `"C++,"`. Word characters are Unicode letters, combining marks,
   * numbers and `_`. Scripts written without spaces between words (CJK, Thai)
   * have no such boundary inside a run of text, so this option finds nothing
   * mid-sentence there; it is meant for space-delimited scripts.
   */
  wholeWord?: boolean;
}

/**
 * Reduce a {@link FindQuery} to the distinct non-empty terms to search for.
 * Only a truly empty term is dropped (no trimming — the same contract as the
 * single-string query), so a query with no terms left is the "clear the find"
 * case. When the same text is given twice with the same options, the first one
 * (and its colour) wins. Viewers use this to decide emptiness, because `['']`
 * has a non-zero `length` but searches for nothing.
 */
export function normalizeFindQuery(query: FindQuery, opts: FindMatchesOptions = {}): SearchTerm[] {
  const terms: SearchTerm[] = [];
  const seen = new Set<string>();
  (typeof query === 'string' ? [query] : query).forEach((entry, term) => {
    const given: FindTerm = typeof entry === 'string' ? { text: entry } : entry;
    const { text, color } = given;
    const caseSensitive = given.caseSensitive ?? opts.caseSensitive ?? false;
    const wholeWord = given.wholeWord ?? opts.wholeWord ?? false;
    const key = `${caseSensitive} ${wholeWord} ${text}`;
    if (text.length === 0 || seen.has(key)) return;
    seen.add(key);
    terms.push(withFindColor({ text, term, caseSensitive, wholeWord }, color));
  });
  return terms;
}

/** The query as it is now, for a search that waits before it reads the query:
 *  the caller may change its array or terms meanwhile. */
export function copyFindQuery(query: FindQuery): FindQuery {
  return typeof query === 'string' ? query
    : query.map((entry) => typeof entry === 'string' ? entry : { ...entry });
}

/**
 * `value` with `color` set when there is one, and no `color` key at all when
 * there is not — so a match found by a plain term looks exactly as it did
 * before terms could carry colours.
 */
export function withFindColor<T extends object>(value: T, color: string | undefined): T & { color?: string } {
  return color ? { ...value, color } : value;
}

// A variation selector (\uFE00-\uFE0F) is a mark too, but picks the look of a
// symbol as often as that of a letter.
const WORD_CHARACTER = /(?![\uFE00-\uFE0F])[\p{L}\p{M}\p{N}_]/u;

function isWordCodePoint(codePoint: number | undefined): boolean {
  return codePoint !== undefined && WORD_CHARACTER.test(String.fromCodePoint(codePoint));
}

/** The code point ending just before UTF-16 offset `at`, stepping back over a
 *  surrogate pair as one character. */
function codePointBefore(s: string, at: number): number | undefined {
  if (at <= 0) return undefined;
  const low = s.charCodeAt(at - 1);
  if (low >= 0xdc00 && low <= 0xdfff && at >= 2) {
    const high = s.charCodeAt(at - 2);
    if (high >= 0xd800 && high <= 0xdbff) return s.codePointAt(at - 2);
  }
  return low;
}

/** Whether the text of two consecutive non-empty runs is continuous. The index
 *  joins runs without a separator, so only the format knows that one ends a
 *  paragraph, a line or a cell. */
export type RunAdjacency = (leftRun: number, rightRun: number) => boolean;

/** Whether there is a word character on both sides of offset `at`. */
function betweenWordCharacters({ text }: TextIndex, at: number): boolean {
  return isWordCodePoint(codePointBefore(text, at)) && isWordCodePoint(text.codePointAt(at));
}

/** Whether offset `at` is a seam between runs whose text is not continuous. */
function isBrokenSeam(index: TextIndex, at: number, adjoins: RunAdjacency): boolean {
  const run = runAtOffset(index, at);
  return index.runStart[run] === at && !adjoins(runAtOffset(index, at - 1), run);
}

/** Whether `[start, end)` of the indexed text stands as a whole word (see
 *  {@link FindMatchesOptions.wholeWord}): no word runs across either end, and
 *  no two words that the index joined without a separator are read as one. */
function isWholeWord(index: TextIndex, start: number, end: number, adjoins: RunAdjacency | undefined): boolean {
  for (const at of [start, end]) {
    if (betweenWordCharacters(index, at) && !(adjoins && isBrokenSeam(index, at, adjoins))) return false;
  }
  if (!adjoins) return true;
  const { runStart, runCount } = index;
  for (let run = runAtOffset(index, start) + 1; run < runCount && runStart[run] < end; run++) {
    if (betweenWordCharacters(index, runStart[run]) && isBrokenSeam(index, runStart[run], adjoins)) return false;
  }
  return true;
}

/**
 * Case-fold `s` for case-insensitive matching WITHOUT changing its UTF-16
 * length, so every offset in the folded string indexes the original directly.
 *
 * `String.prototype.toLowerCase` is not length-preserving: a handful of code
 * points expand (U+0130 İ → "i" + U+0307, 1 → 2 code units; ligature-style
 * upper-case mappings likewise). A whole-string lowercase therefore de-syncs
 * folded offsets from text offsets and corrupts every match after the first
 * such character. Instead we fold per code point and KEEP a code point
 * unfolded whenever its lowercase form has a different code-unit length.
 *
 * Trade-off (documented contract): those rare code points only match by
 * identity, not case-insensitively (a query "i̇" will not find "İ"). That is
 * the correct side of the trade — a slightly narrower match set for a few
 * exotic characters versus wrong-glyph highlights (or a hang) for every match
 * that follows one.
 *
 * Fast path: when the whole-string lowercase already has the same length
 * (true for effectively all real documents), use it as-is; the per-code-point
 * walk only runs for strings containing a length-changing fold.
 */
function foldPreservingLength(s: string): string {
  const whole = s.toLowerCase();
  if (whole.length === s.length) return whole;
  let out = '';
  for (const ch of s) {
    // `ch` is one code point (1 or 2 code units via the string iterator).
    const lower = ch.toLowerCase();
    out += lower.length === ch.length ? lower : ch;
  }
  return out;
}

/**
 * Build a reusable {@link TextIndex} from an ordered run list. O(total chars).
 * The index is independent of the query, so a viewer builds it once per rendered
 * page/slide/sheet and reuses it across `findText` / `findNext` calls until the
 * rendered content changes.
 */
export function buildTextIndex(runs: readonly SearchRun[]): TextIndex {
  const runStart: number[] = new Array(runs.length);
  let acc = 0;
  let joined = '';
  for (let i = 0; i < runs.length; i++) {
    runStart[i] = acc;
    joined += runs[i].text;
    acc += runs[i].text.length;
  }
  return {
    text: joined,
    // Length-preserving fold: folded offsets must index `text` directly (see
    // the TextIndex invariant).
    folded: foldPreservingLength(joined),
    runStart,
    runCount: runs.length,
  };
}

/**
 * Resolve a character offset in {@link TextIndex.text} to the index of the run
 * that contains it, by binary search over `runStart`. Returns the run whose
 * `[runStart[i], runStart[i+1])` half-open range contains `pos`. `pos` is assumed
 * in `[0, text.length)`.
 */
function runAtOffset(index: Pick<TextIndex, 'runStart'>, pos: number): number {
  const { runStart } = index;
  let lo = 0;
  let hi = runStart.length - 1;
  // Invariant: runStart[lo] <= pos. Find the greatest i with runStart[i] <= pos.
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (runStart[mid] <= pos) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

/**
 * Split a `[matchStart, matchEnd)` character range in the joined text into the
 * per-run slices it covers. Empty runs (zero-length text) inside the range are
 * skipped — they contribute no glyphs to highlight. The range is assumed
 * non-empty and within `[0, text.length]`. Not part of the package entrypoint.
 */
export function sliceRange(
  index: Omit<TextIndex, 'folded'>, matchStart: number, matchEnd: number,
): MatchRunSlice[] {
  const { runStart, runCount, text } = index;
  const slices: MatchRunSlice[] = [];
  let run = runAtOffset(index, matchStart);
  let cursor = matchStart;
  // `run < runCount` is a termination guard, not a semantic bound: under the
  // TextIndex invariant (folded.length === text.length) every match range lies
  // within [0, text.length] and the walk always ends by cursor reaching
  // matchEnd inside the last run. Without the guard, a range past text.length
  // (as a length-CHANGING fold used to produce) would loop forever — cursor
  // pins at text.length while run increments unboundedly.
  while (cursor < matchEnd && run < runCount) {
    // End of the current run in joined-text coordinates.
    const runEndOffset = run + 1 < runCount ? runStart[run + 1] : text.length;
    const sliceEnd = Math.min(matchEnd, runEndOffset);
    const localStart = cursor - runStart[run];
    const localEnd = sliceEnd - runStart[run];
    if (localEnd > localStart) {
      slices.push({ runIndex: run, start: localStart, end: localEnd });
    }
    cursor = sliceEnd;
    run++;
  }
  return slices;
}

/** Offer `term`'s occurrences to `take` from left to right. One that is taken
 *  keeps its characters; one that is not must not hide an occurrence that
 *  starts inside it, so the scan then resumes one character after its start. */
function scanTerm(
  index: TextIndex,
  term: SearchTerm,
  adjoins: RunAdjacency | undefined,
  take: (start: number, end: number) => boolean,
): void {
  const haystack = term.caseSensitive ? index.text : index.folded;
  // The needle must be folded with the SAME length-preserving fold as the
  // haystack: a plain toLowerCase() would expand e.g. "İ" to "i" + U+0307 and
  // never match the haystack, where "İ" was deliberately kept unfolded.
  const needle = term.caseSensitive ? term.text : foldPreservingLength(term.text);
  for (let at = haystack.indexOf(needle); at !== -1;) {
    const end = at + needle.length;
    const matched = (!term.wholeWord || isWholeWord(index, at, end, adjoins)) && take(at, end);
    at = haystack.indexOf(needle, matched ? end : at + 1);
  }
}

/**
 * Find every occurrence of `query` in the indexed text and return each as a
 * {@link TextMatch} carrying the run-slices it covers. Matches are
 * non-overlapping and returned in document order; scanning resumes just past each
 * match (so `"aa"` in `"aaaa"` yields two matches at 0 and 2, matching a
 * browser's find-in-page). An empty (or whitespace-trimmed-to-empty is NOT
 * applied — only truly empty) query returns `[]`.
 *
 * `query` may be several terms. Their occurrences are merged into one
 * document-ordered list in which every character belongs to at most one match:
 * where occurrences overlap, the longer one is kept (a phrase over one of its
 * own words), then the one that starts earlier, then the earlier term.
 *
 * Pure: no DOM, no geometry. The viewer turns `slices` into pixel rectangles
 * using each run's font.
 */
export function findMatches(
  index: TextIndex,
  query: FindQuery,
  opts: FindMatchesOptions = {},
): TextMatch[] {
  return findAcceptedMatches(index, normalizeFindQuery(query, opts), () => true);
}

/** {@link findMatches} among the occurrences that `accept` takes (for
 * example those a reader can see). An occurrence that is not accepted takes
 * no place: an accepted occurrence that overlaps it, of the same term or of
 * another one, is still found. Not part of the package entrypoint. */
export function findAcceptedMatches(
  index: TextIndex,
  terms: readonly SearchTerm[],
  accept: (slices: MatchRunSlice[]) => boolean,
  adjoins?: RunAdjacency,
): TextMatch[] {
  const found: { start: number; match: TextMatch }[] = [];
  const keep = (start: number, end: number, { term, color }: SearchTerm): boolean => {
    const slices = sliceRange(index, start, end);
    if (!accept(slices)) return false;
    found.push({ start, match: withFindColor({ matchIndex: found.length, term, slices }, color) });
    return true;
  };
  if (terms.length === 1) {
    scanTerm(index, terms[0], adjoins, (start, end) => keep(start, end, terms[0]));
  } else if (terms.length > 1) {
    // Every occurrence of every term competes, also those that overlap one of
    // the same term: that one may lose its place to a longer match.
    const candidates: { start: number; end: number; term: SearchTerm }[] = [];
    for (const term of terms) {
      scanTerm(index, term, adjoins, (start, end) => {
        candidates.push({ start, end, term });
        return false;
      });
    }
    candidates.sort((a, b) => (b.end - b.start) - (a.end - a.start)
      || a.start - b.start || a.term.term - b.term.term);
    const covered = new Uint8Array(candidates.length > 0 ? index.text.length : 0);
    for (const { start, end, term } of candidates) {
      // What is kept already is at least as long as this candidate, so it
      // cannot lie strictly inside it: an overlap covers one of its ends.
      if (covered[start] || covered[end - 1]) continue;
      if (keep(start, end, term)) covered.fill(1, start, end);
    }
    found.sort((a, b) => a.start - b.start);
    found.forEach(({ match }, matchIndex) => { match.matchIndex = matchIndex; });
  }
  return found.map(({ match }) => match);
}
