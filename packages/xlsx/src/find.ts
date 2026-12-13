/**
 * IX2 xlsx find-in-workbook controller.
 *
 * The spreadsheet twin of the docx / pptx find controllers, differing in the
 * unit searched: a *cell* is the atomic run (one display string), not a
 * glyph-run, so a match always lands wholly inside one cell and the highlight is
 * the cell rectangle rather than a sub-cell glyph range. Search runs over each
 * cell's *rendered* display text (via the viewer-supplied `cellText`, i.e. the
 * same number-format / date / rich-text flattening the grid draws) so a query
 * matches what the user sees.
 *
 * The core string math is still shared: each cell's text is a one-run
 * {@link buildTextIndex}, and {@link findMatches} counts every occurrence within
 * the cell (so "the the" registers two matches, like a browser find bar). The
 * active-match cursor is core `nextActive`/`prevActive`. A match's location is
 * `{ sheet, sheetName, ref, row, col }`.
 */
import {
  buildTextIndex,
  findMatches,
  nextActive,
  prevActive,
  type FindMatch,
  type FindMatchesOptions,
} from '@silurus/ooxml-core';
import { formatA1 } from './a1.js';

/** One cell's searchable content (1-based row/col + its rendered text). */
export interface FindCell {
  row: number;
  col: number;
  text: string;
  /** Other texts the cell may display. A General number shortens to its
   *  column width at paint (ECMA-376 §18.8.30), so find also matches each
   *  shorter form; `text` is searched first, and the cell's matches come from
   *  the first of these texts that has any, so no cell is counted twice.
   *  They are asked for only when `text` has no match and read one at a time
   *  up to the first that has one, so a search never holds the forms of a
   *  whole sheet. The query is passed so that a cell none of whose forms can
   *  contain it produces none. */
  alternates?: (query?: string) => Iterable<string>;
}

/** The cells of one sheet, in document order. A search reads them one at a
 *  time, giving the host a turn between slices, so a source that produces a
 *  cell's text as it is read (a generator over the worksheet) keeps the
 *  formatting of a large sheet interruptible as well. */
export interface FindSheetCells extends Iterable<FindCell> {
  /** Called once the search has stopped reading, whether it finished, failed
   *  or was replaced: releases what the source holds (a worksheet lease). */
  release?(): void;
}

/** What a search needs from its host to stay interruptible. */
export interface FindSchedule {
  /** A monotonic clock, in milliseconds. */
  now(): number;
  /** Resolves once the host has had a turn (input, paint, a newer search). */
  pause(): Promise<void>;
}

/** How long a search matches cells before it gives the host a turn. */
const FIND_SLICE_MS = 12;
/** Cells matched between two readings of the clock. */
const FIND_CLOCK_INTERVAL = 256;

const hostSchedule: FindSchedule = {
  now: () => performance.now(),
  // A message task, not a timer: nested timers are clamped to 4 ms and
  // throttled in a background tab.
  pause: () => new Promise<void>((resolve) => {
    const Channel = (globalThis as { MessageChannel?: typeof MessageChannel }).MessageChannel;
    if (!Channel) {
      setTimeout(resolve, 0);
      return;
    }
    const channel = new Channel();
    channel.port1.onmessage = () => {
      channel.port1.close();
      resolve();
    };
    channel.port2.postMessage(null);
  }),
};

/** Where an xlsx match lives: the sheet, its name, and the cell (A1 + row/col). */
export interface XlsxMatchLocation {
  /** 0-based sheet index. */
  sheet: number;
  /** The sheet's display name. */
  sheetName: string;
  /** A1 cell reference, e.g. `"B7"`. */
  ref: string;
  /** 1-based row. */
  row: number;
  /** 1-based column. */
  col: number;
}

interface XlsxResolvedMatch {
  sheet: number;
  sheetName: string;
  row: number;
  col: number;
  text: string;
}

export class XlsxFindController {
  private _matches: XlsxResolvedMatch[] = [];
  private _active = -1;
  private _generation = 0;

  constructor(
    private readonly _sheetCount: () => number,
    private readonly _sheetName: (sheet: number) => string,
    /** Return every non-empty cell of a sheet, with its rendered display text. */
    private readonly _collectSheetCells: (sheet: number) => Promise<FindSheetCells>,
    private readonly _schedule: FindSchedule = hostSchedule,
  ) {}

  /** Drop matches + cursor (call on reload). */
  invalidate(): void {
    this._generation++;
    this._matches = [];
    this._active = -1;
  }

  /** Matched cells on a sheet, each tagged active — the highlight overlay input. */
  sheetHighlights(sheet: number): { row: number; col: number; active: boolean }[] {
    const out: { row: number; col: number; active: boolean }[] = [];
    for (let i = 0; i < this._matches.length; i++) {
      const m = this._matches[i];
      if (m.sheet === sheet) out.push({ row: m.row, col: m.col, active: i === this._active });
    }
    return out;
  }

  /** The active match's location, or null. */
  activeLocation(): XlsxMatchLocation | null {
    return this._locationAt(this._active);
  }

  private _locationAt(index: number): XlsxMatchLocation | null {
    const m = this._matches[index];
    if (!m) return null;
    return {
      sheet: m.sheet,
      sheetName: m.sheetName,
      ref: formatA1(m.row, m.col),
      row: m.row,
      col: m.col,
    };
  }

  /** The public match list for the current query. */
  matches(): FindMatch<XlsxMatchLocation>[] {
    return this._matches.map((m, i) => {
      const loc = this._locationAt(i) as XlsxMatchLocation;
      return { matchIndex: i, text: m.text, location: loc };
    });
  }

  /** Run a fresh query across every sheet, resetting the cursor. Matches are in
   *  document order: sheet ascending, then a sheet's cells in the order
   *  `collectSheetCells` returns them (row-major from the parser). Reading
   *  and matching a large sheet gives the host a turn every few milliseconds,
   *  after which a search that a newer one or `invalidate` replaced stops. */
  async find(query: string, opts: FindMatchesOptions = {}): Promise<FindMatch<XlsxMatchLocation>[]> {
    const generation = ++this._generation;
    if (query.length === 0) {
      this._matches = [];
      this._active = -1;
      return [];
    }

    const sheets = this._sheetCount();
    const matches: XlsxResolvedMatch[] = [];
    const caseSensitive = opts.caseSensitive ?? false;
    // The query as the index searches for it, where that is its lowercase.
    // (A query or a text whose lowercase changes its length is left to the
    // index, which folds it by code point.)
    const needle = caseSensitive ? query : query.toLowerCase();
    const direct = needle.length === query.length;
    for (let sheet = 0; sheet < sheets; sheet++) {
      let cells: FindSheetCells;
      try {
        cells = await this._collectSheetCells(sheet);
      } catch (error) {
        if (generation !== this._generation) return [];
        throw error;
      }
      try {
        if (generation !== this._generation) return [];
        const sheetName = this._sheetName(sheet);
        // Each occurrence within the cell is one match (browser find-count
        // semantics); the located text is the matched substring in original case.
        // Most texts have no match, so a text is first tested as the index
        // would search it and indexed only when that finds the query: the
        // fold of the index keeps the length of every text, so a query that
        // is not in the folded text has no match in its index either.
        const matchText = (cell: FindCell, candidate: string): boolean => {
          if (candidate === '') return false;
          if (direct) {
            const searched = caseSensitive ? candidate : candidate.toLowerCase();
            if (searched.length === candidate.length && !searched.includes(needle)) return false;
          }
          const hits = findMatches(buildTextIndex([{ text: candidate }]), query, opts);
          for (const tm of hits) {
            const slice = tm.slices[0];
            const text = candidate.slice(slice.start, slice.end);
            matches.push({ sheet, sheetName, row: cell.row, col: cell.col, text });
          }
          return hits.length > 0;
        };
        let sliceStart = this._schedule.now();
        let read = 0;
        // The source is read by hand, not with for…of, so that a turn of the
        // host can be taken between two cells.
        const reader = cells[Symbol.iterator]();
        try {
          for (let next = reader.next(); !next.done; next = reader.next()) {
            const cell = next.value;
            if (!matchText(cell, cell.text) && cell.alternates) {
              for (const candidate of cell.alternates(query)) {
                if (matchText(cell, candidate)) break;
              }
            }
            if (++read % FIND_CLOCK_INTERVAL === 0 && this._schedule.now() - sliceStart >= FIND_SLICE_MS) {
              await this._schedule.pause();
              if (generation !== this._generation) return [];
              sliceStart = this._schedule.now();
            }
          }
        } finally {
          reader.return?.();
        }
      } finally {
        cells.release?.();
      }
    }
    if (generation !== this._generation) return [];
    this._matches = matches;
    this._active = -1;
    return this.matches();
  }

  next(): FindMatch<XlsxMatchLocation> | null {
    this._active = nextActive(this._active, this._matches.length);
    return this._activePublic();
  }

  prev(): FindMatch<XlsxMatchLocation> | null {
    this._active = prevActive(this._active, this._matches.length);
    return this._activePublic();
  }

  private _activePublic(): FindMatch<XlsxMatchLocation> | null {
    const loc = this._locationAt(this._active);
    if (!loc) return null;
    return { matchIndex: this._active, text: this._matches[this._active].text, location: loc };
  }
}
