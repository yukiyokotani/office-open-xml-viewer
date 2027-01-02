import { withFindColor, type MatchRunSlice, type SearchRun } from '../search/text-index';
import type { Mark, MarkMatch, MarkSession } from '../search/mark-session';
import type { FindMatch } from '../search/find-match';
import type { ResolvedMatch, UnitFindController } from './find-controller';
import { FindCursor } from './find-sessions';
import type { LocatedPlace, MarkControl } from './mark-control';
export type { LocatedPlace };

/** What a viewer's entry has for marks. The rest is loaded with the first ones. */
export interface MarkHost<Place, Location, Run> {
  /** Whether there is a document to mark. */
  ready(): boolean;
  /** Draw the highlights of all sessions anew on the mounted units. */
  redraw(): void;
  /** Run `wait`, whose caller receives a failure of the layout: the viewer
   *  does not report that one itself. */
  own<T>(wait: () => Promise<T>): Promise<T>;
  load(cursor: MarkCursor<Place, Location, Run>): Promise<MarkControl<Place, Location>>;
}

const isMark = <Place>(mark: Place | Mark<Place>): mark is Mark<Place> =>
  typeof mark === 'object' && mark !== null && 'place' in mark;

/** One mark session among the sessions of its viewer's find root, which paints
 *  its marks like matches. Unlike matches, marks outlive a change of layout.
 *  This part keeps the order of the calls; `MarkControl` does the work. */
export class MarkCursor<Place, Location, Run = unknown> extends FindCursor<ResolvedMatch, Location> {
  marks: readonly Mark<Place>[] = [];
  private _reveals = 0;
  private _control?: MarkControl<Place, Location>;
  /** While the marks are looked up again: the runs that they were found in. */
  private _before?: ReadonlyMap<number, Run[]>;
  /** Units whose text was divided otherwise into runs since. */
  private readonly _redivided = new Set<number>();

  constructor(
    private readonly _units: UnitFindController<Run & SearchRun, Location>,
    private readonly _host: MarkHost<Place, Location, Run>,
  ) {
    super(_units);
  }

  async show(marks: readonly (Place | Mark<Place>)[]): Promise<MarkMatch<Place, Location>[]> {
    if (this.disposed) return [];
    super.clear();
    const request = this.begin();
    const wanted = marks.map((mark) => structuredClone(isMark(mark) ? mark : { place: mark }));
    if (wanted.length === 0 || !this._host.ready()) {
      this._host.redraw();
      return [];
    }
    this.marks = wanted;
    this.engage();
    return this._host.own(async () => {
      const current = () => this.isCurrent(request);
      const control = await this._loaded(current);
      return control && current() ? control.show(current) : [];
    });
  }

  async reveal(markIndex: number): Promise<MarkMatch<Place, Location> | null> {
    const reveal = ++this._reveals;
    const move = this._callMove();
    const current = () => !this.disposed && reveal === this._reveals && this._isLastMove(move);
    if (!this.marks[markIndex]) return null;
    return this._host.own(async () => {
      const control = await this._loaded(current);
      return control && current() ? control.reveal(markIndex, current, () => this._makeActive(markIndex, move)) : null;
    });
  }

  getClientRects(markIndex: number): DOMRect[] { return this._control?.getClientRects(markIndex) ?? []; }

  override clear(): void {
    super.clear();
    // Disposal clears too, and paints once itself.
    if (!this.disposed) this._host.redraw();
  }

  override dispose(): void {
    if (this.disposed) return;
    super.dispose();
    this._host.redraw();
  }

  /** The runs of a mounted unit that the marks are drawn on. Nothing when a
   *  change of layout has changed them and the marks are not found again yet. */
  drawnRuns(unit: number): Run[] | undefined {
    if (this._redivided.has(unit)) return undefined;
    const now = this._units.drawnRuns(unit);
    const before = this._before ? this._before.get(unit) : now;
    return before === now || (now && JSON.stringify(before) === JSON.stringify(now)) ? now : undefined;
  }

  /** What to paint for the marks. */
  paint(found: readonly { unit: number; slices: MatchRunSlice[]; mark: number }[]): void {
    this._before = undefined;
    this._redivided.clear();
    this._units.forgetReleased();
    this._matches = found.flatMap(({ unit, slices, mark }) => {
      const { color } = this.marks[mark];
      return color === null ? [] : [withFindColor({ unit, text: '', slices, term: mark, mark }, color)];
    });
  }

  protected override _publicAt(): FindMatch<Location> | null { return null; }

  protected override get _pending(): boolean { return this._before !== undefined; }

  protected override _paintable(): readonly ResolvedMatch[] {
    if (!this._before && this._redivided.size === 0) return this._matches;
    const drawn = new Map<number, boolean>();
    return this._matches.filter(({ unit }) => {
      if (!drawn.has(unit)) drawn.set(unit, this.drawnRuns(unit) !== undefined);
      return drawn.get(unit);
    });
  }

  override redivided(unit: number): void {
    if (!this._control || this.marks.length === 0) return;
    this._redivided.add(unit);
    this._control.relocate(false);
  }

  /** A change of layout leaves the marks, which are looked up again. Until
   *  then they stay drawn where the text and its place are as before. */
  protected override _drop(cancel: boolean, gone = cancel): void {
    if (!gone && this.marks.length > 0) {
      if (this._control) this._before ??= this._units.knownRuns();
      this._control?.relocate(true);
      return;
    }
    super._drop(cancel);
    this.marks = [];
    this._before = undefined;
    this._redivided.clear();
    this._reveals++;
    this._control?.drop();
  }

  /** Nothing when that fails for a call that is no longer `current`: the one
   *  that replaced it loads again. */
  private async _loaded(current: () => boolean): Promise<MarkControl<Place, Location> | undefined> {
    try {
      const control = this._control ?? await this._host.load(this);
      return this._control ??= control;
    } catch (error) {
      if (current()) throw error;
      return undefined;
    }
  }
}

/** A mark session of the viewer whose default find session is `root`. */
export function createMarkSession<Place, Location, Run>(
  root: UnitFindController<Run & SearchRun, Location>, host: MarkHost<Place, Location, Run>,
): MarkSession<Place, Location> {
  const cursor = new MarkCursor(root, host);
  return {
    show: (marks) => cursor.show(marks),
    reveal: (markIndex) => cursor.reveal(markIndex),
    getClientRects: (markIndex) => cursor.getClientRects(markIndex),
    clear: () => cursor.clear(),
    dispose: () => cursor.dispose(),
  };
}
