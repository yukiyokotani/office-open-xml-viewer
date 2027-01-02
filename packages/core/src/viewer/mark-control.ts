import type { MatchRunSlice } from '../search/text-index';
import type { MarkBox, MarkMatch, MarkStatus } from '../search/mark-session';
import type { MarkCursor } from './mark-sessions';

/** Where a place is, as a format finds it. */
export interface LocatedPlace {
  status: MarkStatus;
  /** Whether further units of a document that is still being laid out cannot
   *  change the status. */
  settled: boolean;
  /** The marked text by page or slide, ascending; empty unless `shown`, and
   *  while what is not laid out yet can still make the place ambiguous. */
  units: readonly { unit: number; slices: MatchRunSlice[] }[];
  /** What the marked text covers, once settled. */
  boxes?: readonly MarkBox[];
}

/** What the marks of a viewer need from it. */
export interface MarkViewer<Place, Location> {
  /** Find the places in what is laid out now. Where that takes a while for
   *  each page or slide, it may answer for some of them, and for the place
   *  `first` before others; the rest is not settled. */
  locate(places: readonly Place[], first?: number): Promise<readonly LocatedPlace[]>;
  /** Whether the last answer of `locate` left out places that it can find now. */
  more?(): boolean;
  location(unit: number): Location;
  /** Resolves when places that are not settled should be looked up again, or
   *  with `change`, whichever is first; a failure of the layout rejects. */
  layout(change: Promise<void>): Promise<void>;
  /** Make the runs of the mounted units known, so that they can be drawn on. */
  collect(): Promise<void>;
  /** Draw the highlights of all sessions anew on the mounted units. */
  redraw(): void;
  /** Bring the start of the marked text into view, unless the call is no
   *  longer `current` by then. */
  reveal(at: LocatedPlace['units'][number], current: () => boolean): Promise<void>;
  /** Client rectangles of the slices, where their unit is mounted. */
  clientRects(units: LocatedPlace['units']): DOMRect[];
  /** Deliver a failure that no caller waits for. */
  report(error: unknown): void;
}

/** Looks up, paints and measures the marks of one session. Formats load this
 *  module with the first marks; it imports only types, so that the bundler
 *  leaves the modules of the entry where they are. */
export class MarkControl<Place, Location> {
  private _places: readonly LocatedPlace[] | undefined;
  /** Those before, which stay drawn until all marks are found again. */
  private _earlier?: readonly LocatedPlace[];
  /** Whether all marks have to be found first: the layout changed, so what is
   *  found of them at first does not hold those that were drawn. */
  private _hold = false;
  private _failure?: { error: unknown };
  /** The mark that the last `reveal` asked for. */
  private _first?: number;
  private _scan = 0;
  private _changed?: () => void;
  private _change?: Promise<void>;
  /** The lookup that is under way. */
  private _locating?: Promise<void>;

  constructor(private readonly _cursor: Pick<MarkCursor<Place, Location>, 'marks' | 'paint'>, private readonly _viewer: MarkViewer<Place, Location>) {}

  async show(current: () => boolean): Promise<MarkMatch<Place, Location>[]> {
    void this._locate();
    const marks = this._cursor.marks;
    const places = await this._settled(current, marks.keys());
    return places ? marks.map((_, index) => this._matchAt(places, index)) : [];
  }

  async reveal(
    markIndex: number, current: () => boolean, makeActive: () => void,
  ): Promise<MarkMatch<Place, Location> | null> {
    this._first = markIndex;
    if (this._failure) void this._locate();
    const places = await this._settled(current, [markIndex]);
    if (!places || !current()) return null;
    const match = this._matchAt(places, markIndex);
    if (match.status !== 'shown') return match;
    makeActive();
    try {
      await this._viewer.reveal(places[markIndex].units[0], current);
    } catch (error) {
      // Of a call that was replaced, perhaps with its document.
      if (current()) throw error;
    }
    // A unit that is rendered only now can have wrapped its text otherwise.
    const now = await this._settled(current, [markIndex]);
    if (!now || !current()) return null;
    this._viewer.redraw();
    return this._matchAt(now, markIndex);
  }

  getClientRects(markIndex: number): DOMRect[] {
    const units = (this._earlier ?? this._places)?.[markIndex]?.units;
    return units?.length ? this._viewer.clientRects(units) : [];
  }

  /** Look the marks up again: after a change of `layout`, or for one unit. */
  relocate(layout: boolean): void {
    this._hold ||= layout;
    this._earlier ??= this._places;
    this._places = undefined;
    this._scan++;
    // The viewer adopts the layout that made it drop its matches first.
    queueMicrotask(() => { if (this._cursor.marks.length > 0 && !this._places) void this._locate(); });
  }

  drop(): void {
    this._scan++;
    this._hold = false;
    this._places = this._earlier = this._first = this._failure = undefined;
    this._notify();
  }

  private _notify(): void {
    this._changed?.();
    this._changed = this._change = undefined;
  }

  private _locate(): Promise<void> {
    const locating = this._lookUp().finally(() => { if (this._locating === locating) this._locating = undefined; });
    return this._locating = locating;
  }

  private async _lookUp(): Promise<void> {
    const scan = ++this._scan;
    this._failure = undefined;
    let more = false;
    try {
      do {
        const places = await this._viewer.locate(this._cursor.marks.map((mark) => mark.place), this._first);
        if (scan !== this._scan) return;
        this._places = places;
        // Read at once: a lookup that was replaced can still answer later.
        more = this._viewer.more?.() === true;
        if (!this._hold || !more) {
          // The marks are found all the same when they cannot be painted. Until
          // the text to paint them on is there, those before stay.
          await this._viewer.collect().catch((error) => { if (scan === this._scan) this._viewer.report(error); });
          if (scan !== this._scan) return;
          this._paint();
          this._viewer.redraw();
        }
        this._notify();
      } while (more);
    } catch (error) {
      if (scan !== this._scan) return;
      // What was drawn for the marks before is not theirs.
      this._paint();
      this._viewer.redraw();
      if (this._change) this._failure = { error };
      else this._viewer.report(error);
      this._notify();
    }
  }

  /** Draw the marks that are found, and no longer those from before. */
  private _paint(): void {
    this._earlier = undefined;
    this._hold = false;
    this._cursor.paint((this._places ?? []).flatMap(({ units }, mark) => units.map((unit) => ({ ...unit, mark }))));
  }

  /** What the marks `indices` are once they are settled; nothing once not
   *  `current`. */
  private async _settled(
    current: () => boolean, indices: Iterable<number>,
  ): Promise<readonly LocatedPlace[] | undefined> {
    const wanted = [...indices];
    while (current()) {
      if (this._failure) throw this._failure.error;
      // A lookup that nobody waited for has failed.
      if (!this._places && !this._locating) void this._locate();
      const places = this._places;
      if (places && wanted.every((index) => places[index].settled)) return places;
      const change = this._change ??= new Promise((resolve) => { this._changed = resolve; });
      // Only more of the layout settles the rest; its failure ends the wait.
      if (places) {
        await this._viewer.layout(change);
        if (current() && this._places === places) await (this._locating ?? this._locate());
      } else await change;
    }
    return undefined;
  }

  private _matchAt(places: readonly LocatedPlace[], markIndex: number): MarkMatch<Place, Location> {
    const { status, units, boxes } = places[markIndex];
    return {
      markIndex, place: structuredClone(this._cursor.marks[markIndex].place), status,
      ...(units.length > 0 ? { location: this._viewer.location(units[0].unit) } : {}),
      ...(boxes ? { boxes: structuredClone(boxes) } : {}),
    };
  }
}

/** The client rectangles of the boxes that `build` draws into a layer like
 *  `layer`, without painting them. */
export function measureBoxes(layer: HTMLElement, build: (into: HTMLDivElement) => void): DOMRect[] {
  const probe = layer.cloneNode(false) as HTMLDivElement;
  probe.style.visibility = 'hidden';
  layer.parentNode?.insertBefore(probe, layer);
  try {
    build(probe);
    return [...probe.querySelectorAll('div')].filter((box) => !box.firstElementChild)
      .map((box) => box.getBoundingClientRect());
  } finally {
    probe.remove();
  }
}
