import { buildTextIndex, findAcceptedMatches, normalizeFindQuery, withFindColor } from '../search/text-index';
import { FindCursor } from './find-sessions';
import type { FindMatchesOptions, FindQuery, SearchRun, SearchTerm, TextMatch } from '../search/text-index';
import type { FindMatch } from '../search/find-match';

/** A match that a session holds. */
export interface ResolvedMatch {
  unit: number;
  text: string;
  slices: TextMatch['slices'];
  term: number;
  /** Index of the mark it belongs to, which can have one in several units. */
  mark?: number;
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
export class UnitFindController<Run extends SearchRun, Location, Place = unknown> extends FindCursor<ResolvedMatch, Location, Place> {
  private readonly _cache: UnitFindController<Run, Location, Place>;
  /** Read and written on `_cache` only. */
  private _runs = new Map<number, Run[]>();
  /** What `_runs` had before a change of layout, for the marks that stay drawn
   *  until they are found again. */
  private _released?: Map<number, Run[]>;
  /** What `_matches` were found with. */
  private _terms?: readonly SearchTerm[];
  /** Runs that a scan asked for and has not committed. Other sessions' scans
   *  take them while that scan is `live`; one that replaces it asks again. */
  private readonly _collecting = new Map<number, { runs: Promise<Run[]>; live: () => boolean }>();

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
    /** A match as a place, if it has one. */
    private readonly _place?: (unit: number, runs: Run[], slices: TextMatch['slices']) => Place | undefined,
    root?: UnitFindController<Run, Location, Place>,
  ) {
    super(root);
    this._cache = root ?? this;
  }

  /** A further session over the same units and the same runs. */
  fork(): UnitFindController<Run, Location, Place> {
    return new UnitFindController(this._count, this._collectRuns, this._location,
      this._acceptMatch, this._includeUnit, this._runsAdjoin, this._place, this._cache);
  }

  protected override _release(): void {
    this._released = this.relocating ? new Map([...this._released ?? [], ...this._runs]) : undefined;
    this._runs = new Map();
  }

  /** Once no session needs them any more. */
  forgetReleased(): void { if (!this.relocating) this._cache._released = undefined; }

  knownRuns(): ReadonlyMap<number, Run[]> { return this._cache._runs; }

  /** The runs of what is on the screen: until a changed unit is rendered, those
   *  from before, which a search does not read. */
  drawnRuns(unit: number): Run[] | undefined {
    return this.unitRuns(unit) ?? (this.relocating ? this._cache._released?.get(unit) : undefined);
  }

  unitRuns(unit: number): Run[] | undefined { return this._cache._runs.get(unit); }

  /** Runs of a unit that was rendered. Slices name runs by index, so where a
   *  unit has wrapped its text otherwise they are found again. */
  setUnitRuns(unit: number, runs: Run[]): void {
    const before = this.unitRuns(unit);
    this._cache._runs.set(unit, runs);
    if (before && (before.length !== runs.length || before.some(({ text }, index) => text !== runs[index].text))) {
      for (const session of this._cache._sessions()) session.redivided(unit, before);
    }
  }

  override redivided(unit: number, before: Run[]): void {
    if (!this._terms) return;
    const from = this._matches.filter((match) => match.unit < unit).length;
    const old = this._matches.filter((match) => match.unit === unit);
    const found = this._matchesIn(unit, this._terms);
    const active = this._active - from;
    if (active >= old.length) this._active += found.length - old.length;
    else if (active >= 0) {
      // The same text: that with the same place, or else the same in number.
      const keys = (runs: Run[], matches: ResolvedMatch[]) => matches.map(({ term, slices }) =>
        `${term} ${JSON.stringify(this._place?.(unit, runs, slices))}`);
      const known = keys(before, old);
      const nth = known.slice(0, active).filter((key) => key === known[active]).length;
      const same = keys(this.unitRuns(unit)!, found).flatMap((key, index) => key === known[active] ? [index] : [])[nth];
      this._active = from + (same ?? Math.min(active, found.length - 1));
    }
    this._matches = [...this._matches.slice(0, from), ...found, ...this._matches.slice(from + old.length)];
  }

  protected override _drop(cancel: boolean, gone = cancel): void {
    super._drop(cancel, gone);
    this._terms = undefined;
  }

  private _matchesIn(unit: number, terms: readonly SearchTerm[]): ResolvedMatch[] {
    if (!this._includeUnit(unit)) return [];
    const runs = this.unitRuns(unit) ?? [];
    // Acceptance is part of the scan: an occurrence that is not accepted
    // must not take the place of an accepted one that overlaps it.
    return findAcceptedMatches(buildTextIndex(runs), terms,
      (slices) => this._acceptMatch(runs, slices),
      (left, right) => this._runsAdjoin(runs, left, right)).map((match) => withFindColor({
      unit, slices: match.slices, term: match.term,
      text: match.slices.map((slice) => runs[slice.runIndex].text.slice(slice.start, slice.end)).join(''),
    }, match.color));
  }

  /** What every session has to paint over a unit, bottom to top. */
  unitHighlights(unit: number): UnitHighlight[] {
    return this._paintOrder((matches, active, out) => {
      for (let i = 0; i < matches.length; i++) {
        const match = matches[i];
        if (match.unit === unit) {
          out.push(withFindColor({ slices: match.slices, active: (match.mark ?? i) === active }, match.color));
        }
      }
    });
  }

  /** Collect the runs of `units` that are not known yet, for their highlights. */
  async ensureRuns(units: Iterable<number>): Promise<void> {
    const known = this._cache._runs;
    for (const unit of units) {
      if (known.has(unit)) continue;
      const runs = await this._collectRuns(unit);
      // Released meanwhile: these are the runs of a layout that is gone.
      if (this._cache._runs !== known || !this.anyEngaged) return;
      if (!known.has(unit)) known.set(unit, runs);
    }
  }

  activeUnit(): number | null { return this._matches[this._active]?.unit ?? null; }

  async find(query: FindQuery, opts: FindMatchesOptions = {}): Promise<FindMatch<Location, Place>[]> {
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
    const live = () => scan === this._scan;
    const collecting = this._cache._collecting;
    try {
      for (let unit = 0; unit < units; unit++) {
        if (!included[unit] || this.unitRuns(unit)) continue;
        let entry = collecting.get(unit);
        if (!entry?.live()) collecting.set(unit, entry = { runs: this._collectRuns(unit), live });
        const runs = await entry.runs;
        if (!live()) return [];
        collected.set(unit, runs);
      }
    } catch (error) {
      if (!live()) return [];
      this.disengage();
      throw error;
    } finally {
      for (const [unit, entry] of collecting) if (entry.live === live) collecting.delete(unit);
    }

    // Visible renders can publish fresher geometry while an offscreen scan is
    // awaiting a unit: those runs stay, and slices are resolved against them.
    for (const [unit, runs] of collected) {
      if (!this.unitRuns(unit)) this.setUnitRuns(unit, runs);
    }
    const matches: ResolvedMatch[] = [];
    for (let unit = 0; unit < units; unit++) {
      if (included[unit]) for (const match of this._matchesIn(unit, terms)) matches.push(match);
    }
    this._terms = terms;
    this._matches = matches;
    this._active = -1;
    return this.matches();
  }

  protected override _publicAt(matchIndex: number): FindMatch<Location, Place> | null {
    const match = this._matches[matchIndex];
    if (!match) return null;
    const { text, term, color, unit } = match;
    const runs = this.unitRuns(unit);
    const place = runs && this._place?.(unit, runs, match.slices);
    return withFindColor({
      matchIndex, text, location: this._location(unit), term, ...(place === undefined ? {} : { place }),
    }, color);
  }
}
