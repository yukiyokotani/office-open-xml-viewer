import { buildTextIndex, findAcceptedMatches, normalizeFindQuery, withFindColor } from '../search/text-index';
import { FindCursor } from './find-sessions';
import type { FindMatchesOptions, FindQuery, SearchRun, TextMatch } from '../search/text-index';
import type { FindMatch } from '../search/find-match';

interface ResolvedMatch {
  unit: number;
  text: string;
  slices: TextMatch['slices'];
  term: number;
  color?: string;
}

/** One match to paint over a unit's runs. */
export interface UnitHighlight {
  slices: TextMatch['slices'];
  active: boolean;
  /** The colour of the term that found it, when that term set one. */
  color?: string;
}

type CollectRuns<Run> = (unit: number) => Promise<Run[]>;
type AcceptMatch<Run> = (runs: Run[], slices: TextMatch['slices']) => boolean;
type RunsAdjoin<Run> = (runs: Run[], left: number, right: number) => boolean;

/** Search state for a sequence of rendered units. The adapter names the unit in
 * public locations and may reject matches spanning separate text containers.
 * All sessions of a viewer read one cache of the units' runs. */
export class UnitFindController<Run extends SearchRun, Location> extends FindCursor<ResolvedMatch, Location> {
  private readonly _cache: UnitFindController<Run, Location>;
  /** Read and written on `_cache` only. */
  private _runs = new Map<number, Run[]>();
  /** Runs asked for since the last committed scan, for scans that overlap it. */
  private _collecting?: Map<number, Promise<Run[]>>;

  constructor(
    private readonly _count: () => number,
    private readonly _collectRuns: CollectRuns<Run>,
    private readonly _location: (unit: number) => Location,
    private readonly _acceptMatch: AcceptMatch<Run> = () => true,
    /** Units excluded from the search (e.g. hidden slides the viewer never
     *  draws) are neither collected nor matched. Evaluated per `find`. */
    private readonly _includeUnit: (unit: number) => boolean = () => true,
    /** Whether the texts of two consecutive non-empty runs are continuous, so
     *  that a word may run across the seam (`wholeWord`). */
    private readonly _runsAdjoin: RunsAdjoin<Run> = () => true,
    root?: UnitFindController<Run, Location>,
  ) {
    super(root);
    this._cache = root ?? this;
  }

  /** A further session over the same units and the same runs. */
  fork(): UnitFindController<Run, Location> {
    return new UnitFindController(this._count, this._collectRuns, this._location,
      this._acceptMatch, this._includeUnit, this._runsAdjoin, this._cache);
  }

  protected override _release(): void {
    this._runs.clear();
    this._collecting = undefined;
  }

  unitRuns(unit: number): Run[] | undefined { return this._cache._runs.get(unit); }

  setUnitRuns(unit: number, runs: Run[]): void { this._cache._runs.set(unit, runs); }

  /** What every session has to paint over a unit, bottom to top. */
  unitHighlights(unit: number): UnitHighlight[] {
    return this._paintOrder((matches, active, out) => {
      for (let i = 0; i < matches.length; i++) {
        const match = matches[i];
        if (match.unit === unit) {
          out.push(withFindColor({ slices: match.slices, active: i === active }, match.color));
        }
      }
    });
  }

  activeUnit(): number | null { return this._matches[this._active]?.unit ?? null; }

  async find(query: FindQuery, opts: FindMatchesOptions = {}): Promise<FindMatch<Location>[]> {
    const scan = ++this._scan;
    const terms = normalizeFindQuery(query, opts);
    if (terms.length === 0 || this.disposed) {
      this.clear();
      return [];
    }
    this.engage();

    const collected = new Map<number, Run[]>();
    const units = this._count();
    const included: boolean[] = [];
    for (let unit = 0; unit < units; unit++) included.push(this._includeUnit(unit));
    for (let unit = 0; unit < units; unit++) {
      if (!included[unit] || this.unitRuns(unit)) continue;
      let runs: Run[];
      try {
        runs = await this._cache._collect(unit);
      } catch (error) {
        if (scan !== this._scan) return [];
        throw error;
      }
      if (scan !== this._scan) return [];
      collected.set(unit, runs);
    }

    // Visible renders can publish fresher geometry while an offscreen scan is
    // awaiting a unit: those runs stay, and slices are resolved against them.
    for (const [unit, runs] of collected) {
      if (!this.unitRuns(unit)) this.setUnitRuns(unit, runs);
    }
    this._cache._collecting = undefined;
    const matches: ResolvedMatch[] = [];
    for (let unit = 0; unit < units; unit++) {
      if (!included[unit]) continue;
      const runs = this.unitRuns(unit) ?? [];
      // Acceptance is part of the scan: an occurrence that is not accepted
      // must not take the place of an accepted one that overlaps it.
      for (const match of findAcceptedMatches(buildTextIndex(runs), terms,
        (slices) => this._acceptMatch(runs, slices),
        (left, right) => this._runsAdjoin(runs, left, right))) {
        const text = match.slices.map((slice) =>
          runs[slice.runIndex].text.slice(slice.start, slice.end)).join('');
        matches.push(withFindColor({ unit, text, slices: match.slices, term: match.term }, match.color));
      }
    }
    this._matches = matches;
    this._active = -1;
    return this.matches();
  }

  private _collect(unit: number): Promise<Run[]> {
    const collecting = this._collecting ??= new Map();
    let runs = collecting.get(unit);
    if (!runs) {
      runs = this._collectRuns(unit);
      collecting.set(unit, runs);
      // A failure is not kept: the next search asks again.
      runs.catch(() => collecting.delete(unit));
    }
    return runs;
  }

  protected override _publicAt(matchIndex: number): FindMatch<Location> | null {
    const match = this._matches[matchIndex];
    if (!match) return null;
    const { text, term, color } = match;
    return withFindColor({ matchIndex, text, location: this._location(match.unit), term }, color);
  }
}
