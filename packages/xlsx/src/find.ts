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
 * {@link buildTextIndex}, and {@link findAcceptedMatches} counts every occurrence within
 * the cell (so "the the" registers two matches, like a browser find bar). The
 * active-match cursor is core `nextActive`/`prevActive`. A match's location is
 * `{ sheet, sheetName, ref, row, col }`.
 */
import {
  buildTextIndex,
  nextActive,
  normalizeFindQuery,
  prevActive,
  withFindColor,
  type FindMatch,
  type FindMatchesOptions,
  type FindQuery,
} from '@silurus/ooxml-core';
import { findAcceptedMatches } from '@silurus/ooxml-core/internal/find-controller';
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
  term: number;
  color?: string;
}

/** One matched cell to box. */
export interface XlsxCellHighlight {
  row: number;
  col: number;
  active: boolean;
  /** The colour of the cell's first match, when its term set one. */
  color?: string;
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

  /** Matched cells on a sheet — the highlight overlay input. However many
   *  matches a cell holds it has one box, in the colour of its first match and
   *  active when one of them is. */
  sheetHighlights(sheet: number): XlsxCellHighlight[] {
    const out: XlsxCellHighlight[] = [];
    for (let i = 0; i < this._matches.length; i++) {
      const { sheet: on, row, col, color } = this._matches[i];
      if (on !== sheet) continue;
      // A cell's matches are consecutive.
      const last = out.at(-1);
      if (last?.row === row && last.col === col) last.active ||= i === this._active;
      else out.push(withFindColor({ row, col, active: i === this._active }, color));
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
    return this._matches.map((_, i) => this._publicAt(i) as FindMatch<XlsxMatchLocation>);
  }

  /** Run a fresh query across every sheet, resetting the cursor. Matches are in
   *  document order: sheet ascending, then a sheet's cells in the order
   *  `collectSheetCells` returns them (row-major from the parser). Reading
   *  and matching a large sheet gives the host a turn every few milliseconds,
   *  after which a search that a newer one or `invalidate` replaced stops. */
  async find(query: FindQuery, opts: FindMatchesOptions = {}): Promise<FindMatch<XlsxMatchLocation>[]> {
    const generation = ++this._generation;
    const terms = normalizeFindQuery(query, opts);
    if (terms.length === 0) {
      this._matches = [];
      this._active = -1;
      return [];
    }

    const sheets = this._sheetCount();
    const matches: XlsxResolvedMatch[] = [];
    // Each term as the index searches for it, where that is its lowercase.
    // (A term or a text whose lowercase changes its length is left to the
    // index, which folds it by code point.)
    const probes = terms.map(({ text, caseSensitive }) => {
      const needle = caseSensitive ? text : text.toLowerCase();
      return { needle, caseSensitive, direct: needle.length === text.length };
    });
    const folds = terms.some((term) => !term.caseSensitive);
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
        // would search it and indexed only when that finds a term: the fold
        // of the index keeps the length of every text, so a term that is not
        // in the folded text has no match in its index either.
        const matchText = (cell: FindCell, candidate: string): boolean => {
          if (candidate === '') return false;
          const folded = folds ? candidate.toLowerCase() : candidate;
          if (!probes.some(({ needle, caseSensitive, direct }) => caseSensitive
            ? candidate.includes(needle)
            : !direct || folded.length !== candidate.length || folded.includes(needle))) return false;
          const hits = findAcceptedMatches(buildTextIndex([{ text: candidate }]), terms, () => true);
          for (const tm of hits) {
            const slice = tm.slices[0];
            const text = candidate.slice(slice.start, slice.end);
            matches.push(withFindColor(
              { sheet, sheetName, row: cell.row, col: cell.col, text, term: tm.term }, tm.color));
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
              // Each term rules out the cells none of whose forms can contain
              // it; what the forms are does not depend on the term.
              for (const { text } of terms) {
                let possible = false;
                for (const candidate of cell.alternates(text)) {
                  possible = true;
                  if (matchText(cell, candidate)) break;
                }
                if (possible) break;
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
    return this._publicAt(this._active);
  }

  private _publicAt(matchIndex: number): FindMatch<XlsxMatchLocation> | null {
    const location = this._locationAt(matchIndex);
    if (!location) return null;
    const { text, term, color } = this._matches[matchIndex];
    return withFindColor({ matchIndex, text, location, term }, color);
  }
}
