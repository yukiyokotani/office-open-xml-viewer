import { withFindColor, type MatchRunSlice } from '../search/text-index';
import type { Mark, MarkBox, MarkMatch, MarkSession, MarkStatus } from '../search/mark-session';
import type { FindMatch } from '../search/find-match';
import type { ResolvedMatch } from './find-controller';
import { FindCursor } from './find-sessions';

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
  /** Whether there is a document to mark. */
  ready(): boolean;
  /** Find the places in what is laid out now. Where that takes a while for
   *  each page or slide, it may answer for some of them, and for the place
   *  `first` before others; the rest is not settled. */
  locate(places: readonly Place[], first?: number): Promise<readonly LocatedPlace[]>;
  location(unit: number): Location;
  /** Run `wait`, whose caller receives a failure of the layout: the viewer
   *  does not report that one itself. */
  own<T>(wait: () => Promise<T>): Promise<T>;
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

const isMark = <Place>(mark: Place | Mark<Place>): mark is Mark<Place> =>
  typeof mark === 'object' && mark !== null && 'place' in mark;

/** One mark session among the sessions of its viewer's find root, which paints
 *  its marks like matches. Unlike matches, marks outlive a change of layout. */
class MarkCursor<Place, Location> extends FindCursor<ResolvedMatch, Location> {
  private _marks: Mark<Place>[] = [];
  private _places: readonly LocatedPlace[] | undefined;
  private _failure?: { error: unknown };
  private _reveals = 0;
  /** The mark that the last `reveal` asked for. */
  private _first?: number;
  private _relocating = false;
  private _changed?: () => void;
  private _change?: Promise<void>;
  /** The lookup that is under way. */
  private _locating?: Promise<void>;

  constructor(root: FindCursor<ResolvedMatch, Location>, private readonly _viewer: MarkViewer<Place, Location>) {
    super(root);
  }

  async show(marks: readonly (Place | Mark<Place>)[]): Promise<MarkMatch<Place, Location>[]> {
    if (this.disposed) return [];
    super.clear();
    const request = this.begin();
    this._marks = marks.map((mark) => structuredClone(isMark(mark) ? mark : { place: mark }));
    if (this._marks.length === 0 || !this._viewer.ready()) {
      this._marks = [];
      this._viewer.redraw();
      return [];
    }
    this.engage();
    void this._locate();
    const places = await this._viewer.own(() => this._settled(() => this.isCurrent(request), this._marks.keys()));
    return places ? this._marks.map((_, index) => this._matchAt(places, index)) : [];
  }

  async reveal(markIndex: number): Promise<MarkMatch<Place, Location> | null> {
    const reveal = ++this._reveals;
    const move = this._callMove();
    const current = () => !this.disposed && reveal === this._reveals && this._isLastMove(move);
    if (!this._marks[markIndex]) return null;
    this._first = markIndex;
    if (this._failure) void this._locate();
    const places = await this._viewer.own(() => this._settled(current, [markIndex]));
    if (!places || !current()) return null;
    const match = this._matchAt(places, markIndex);
    if (match.status !== 'shown') return match;
    this._makeActive(markIndex, move);
    try {
      await this._viewer.reveal(places[markIndex].units[0], current);
    } catch (error) {
      // Of a call that was replaced, perhaps with its document.
      if (current()) throw error;
    }
    if (!current()) return null;
    this._viewer.redraw();
    return match;
  }

  getClientRects(markIndex: number): DOMRect[] {
    const units = this._places?.[markIndex]?.units;
    return units?.length ? this._viewer.clientRects(units) : [];
  }

  override clear(): void {
    super.clear();
    // Disposal clears too, and paints once itself.
    if (!this.disposed) this._viewer.redraw();
  }

  override dispose(): void {
    if (this.disposed) return;
    super.dispose();
    this._viewer.redraw();
  }

  protected override _publicAt(): FindMatch<Location> | null { return null; }

  protected override get _pending(): boolean { return this._relocating; }

  /** A change of layout leaves the marks, which are looked up again. */
  protected override _drop(cancel: boolean, gone = cancel): void {
    if (!gone && this._marks.length > 0) {
      this._places = undefined;
      this._matches = [];
      this._relocating = true;
      this._scan++;
      // The viewer adopts the layout that made it drop its matches first.
      queueMicrotask(() => { if (this._marks.length > 0 && !this._places) void this._locate(); });
      return;
    }
    super._drop(cancel);
    this._marks = [];
    this._places = this._first = undefined;
    this._failure = undefined;
    this._relocating = false;
    this._reveals++;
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
    try {
      const places = await this._viewer.locate(this._marks.map((mark) => mark.place), this._first);
      if (scan !== this._scan) return;
      this._places = places;
      this._matches = places.flatMap(({ units }, mark) => {
        const { color } = this._marks[mark];
        return color === null ? [] : units.map(({ unit, slices }) =>
          withFindColor({ unit, text: '', slices, term: mark, mark }, color));
      });
      // The marks are found all the same when they cannot be painted.
      await this._viewer.collect().catch((error) => { if (scan === this._scan) this._viewer.report(error); });
      if (scan !== this._scan) return;
      this._relocating = false;
      this._viewer.redraw();
    } catch (error) {
      if (scan !== this._scan) return;
      this._relocating = false;
      // What was drawn for the marks before is not theirs.
      this._viewer.redraw();
      if (this._change) this._failure = { error };
      else this._viewer.report(error);
    }
    if (scan === this._scan) this._notify();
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
      markIndex, place: structuredClone(this._marks[markIndex].place), status,
      ...(units.length > 0 ? { location: this._viewer.location(units[0].unit) } : {}),
      ...(boxes ? { boxes: structuredClone(boxes) } : {}),
    };
  }
}

/** A mark session of the viewer whose default find session is `root`. */
export function createMarkSession<Place, Location>(
  root: FindCursor<ResolvedMatch, Location>, viewer: MarkViewer<Place, Location>,
): MarkSession<Place, Location> {
  const cursor = new MarkCursor(root, viewer);
  return {
    show: (marks) => cursor.show(marks),
    reveal: (markIndex) => cursor.reveal(markIndex),
    getClientRects: (markIndex) => cursor.getClientRects(markIndex),
    clear: () => cursor.clear(),
    dispose: () => cursor.dispose(),
  };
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
