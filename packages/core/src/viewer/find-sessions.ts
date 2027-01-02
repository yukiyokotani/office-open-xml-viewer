import { nextActive, prevActive } from '../search/find-cursor';
import type { FindMatch } from '../search/find-match';
import type { FindSession } from '../search/find-session';
import type { FindMatchesOptions, FindQuery } from '../search/text-index';

/**
 * The matches and the position of one find session, and its place among the
 * sessions of its viewer. The viewer's default session is the root: it lists
 * the sessions made from it and knows which one moved last, whose active match
 * is the one painted. What concerns all sessions is asked of the root.
 */
export abstract class FindCursor<Match, Location, Place = unknown> {
  protected _matches: Match[] = [];
  protected _active = -1;
  /** Bumped by everything that replaces the running scan. */
  protected _scan = 0;
  private _request = 0;
  private _engaged = false;
  private _disposed = false;
  private _created?: FindCursor<Match, Location, Place>[];
  private _painted?: FindCursor<Match, Location, Place>;
  /** On the root: the calls that move to a match, and the one that did last. */
  private _moves = 0;
  private _moved = 0;
  private readonly _root: FindCursor<Match, Location, Place>;
  /** Settles when a created session is disposed. */
  private _ended?: Promise<void>;
  private _end?: () => void;

  constructor(root?: FindCursor<Match, Location, Place>) {
    this._root = root ?? this;
    if (!root) return;
    this._disposed = root._disposed;
    if (!root._disposed) (root._created ??= []).push(this);
  }

  protected abstract _publicAt(index: number): FindMatch<Location, Place> | null;
  /** Called on the root when no session needs what a search collected. */
  protected _release(): void {}

  get disposed(): boolean { return this._disposed; }

  /** Whether any session has a query, so that rendered units must keep the
   *  geometry of their text. */
  get anyEngaged(): boolean { return this._root._sessions().some((session) => session._engaged); }

  /** Whether a session still looks for what it had on the previous layout. */
  get relocating(): boolean { return this._root._sessions().some((session) => session._pending); }

  /** Called on every session when `unit` was rendered again with its text
   *  divided otherwise into runs, which were `before`. */
  redivided(_unit: number, _before: readonly unknown[]): void {}

  protected get _pending(): boolean { return false; }

  /** The matches that can be painted now. */
  protected _paintable(): readonly Match[] { return this._matches; }

  /** Start a request on this session, replacing the one that is pending. */
  begin(): number { return ++this._request; }

  isCurrent(request: number): boolean { return !this._disposed && request === this._request; }

  /** `wait`, or the disposal of this created session if that comes first: it
   *  then no longer waits, and a failure of `wait` is not its to deliver. */
  orDisposed(wait: Promise<void>): Promise<void> {
    if (this._root === this || this._disposed) return wait;
    this._ended ??= new Promise((resolve) => { this._end = resolve; });
    return Promise.race([wait, this._ended]);
  }

  engage(): void { this._engaged = !this._disposed; }

  /** Undo {@link engage} for a search that failed, unless the matches of an
   *  earlier one are still shown. */
  disengage(): void {
    if (this._matches.length > 0) return;
    this._engaged = false;
    this._releaseUnused();
  }

  matches(): FindMatch<Location, Place>[] {
    return this._matches.map((_, index) => this._publicAt(index) as FindMatch<Location, Place>);
  }

  next(): FindMatch<Location, Place> | null { return this._move(nextActive); }

  prev(): FindMatch<Location, Place> | null { return this._move(prevActive); }

  /** Drop this session's matches, position and pending request. */
  clear(): void {
    this._drop(true);
    this._releaseUnused();
  }

  /** Drop the matches and the position of every session. A request that is
   *  still waiting to search stays, unless `cancel` is set. Marks go only with
   *  the document, which is `gone`. */
  invalidate(cancel = false, gone = cancel): void {
    for (const session of this._root._sessions()) session._drop(cancel, gone);
    this._root._release();
  }

  /** Dispose this session; the root disposes all of them. */
  dispose(): void {
    if (this._disposed) return;
    const root = this._root;
    for (const session of this === root ? root._sessions() : [this]) {
      session._disposed = true;
      session.clear();
      session._end?.();
    }
    root._created = this === root ? undefined : root._created?.filter((session) => session !== this);
    if (this === root || root._painted === this) root._painted = undefined;
  }

  /** Bottom to top: created sessions in the order of their creation, then the
   *  default one. */
  protected _sessions(): FindCursor<Match, Location, Place>[] {
    return this._created ? [...this._created, this] : [this];
  }

  /** What to paint for a unit, bottom to top: the highlights `collect` adds
   *  for each session, with the active one moved above all others. */
  protected _paintOrder<Highlight extends { active: boolean }>(
    collect: (matches: readonly Match[], active: number, out: Highlight[]) => void,
  ): Highlight[] {
    const root = this._root;
    const out: Highlight[] = [];
    for (const session of root._sessions()) {
      collect(session._paintable(), session === root._painted ? session._active : -1, out);
    }
    const active = root._created ? out.findIndex((highlight) => highlight.active) : -1;
    if (active >= 0) out.push(...out.splice(active, 1));
    return out;
  }

  private _releaseUnused(): void { if (!this.anyEngaged) this._root._release(); }

  private _move(step: (active: number, count: number) => number): FindMatch<Location, Place> | null {
    const active = step(this._active, this._matches.length);
    const match = this._publicAt(active);
    if (match) this._makeActive(active);
    else this._active = active;
    return match;
  }

  /** Count a call that will move to a match. */
  protected _callMove(): number { return ++this._root._moves; }

  /** Whether no later call than `move` has moved to a match, in any session. */
  protected _isLastMove(move: number): boolean { return move >= this._root._moved; }

  /** Make this session's match `index` the one active match of the viewer, for
   *  the call `move`. */
  protected _makeActive(index: number, move = this._callMove()): void {
    this._active = index;
    this._root._painted = this;
    this._root._moved = move;
  }

  /** Lose what the running scan found; `cancel` also ends the pending request. */
  protected _drop(cancel: boolean, _gone = cancel): void {
    this._scan++;
    this._matches = [];
    this._active = -1;
    this._engaged = false;
    if (cancel) this._request++;
  }
}

/** The public handle of a session a viewer created. A disposed session
 *  resolves with nothing; a failure that its caller can no longer receive goes
 *  to `report`. */
export function findSessionHandle<Match, Location, Place, Cursor extends FindCursor<Match, Location, Place>>(
  cursor: Cursor,
  viewer: {
    find(cursor: Cursor, query: FindQuery, options: FindMatchesOptions): Promise<FindMatch<Location, Place>[]>;
    activate(match: FindMatch<Location, Place> | null, cursor: Cursor): Promise<FindMatch<Location, Place> | null>;
    repaint(cursor: Cursor): void;
    /** Deliver a failure the way the viewer does without an awaiting caller,
     *  which for a destroyed viewer is not at all. */
    report(error: unknown): void;
  },
): FindSession<Location, Place> {
  const unlessDisposed = async <T>(run: () => Promise<T>, nothing: T): Promise<T> => {
    if (cursor.disposed) return nothing;
    try {
      const result = await run();
      return cursor.disposed ? nothing : result;
    } catch (error) {
      if (!cursor.disposed) throw error;
      viewer.report(error);
      return nothing;
    }
  };
  const drop = (how: 'clear' | 'dispose') => (): void => {
    if (cursor.disposed) return;
    cursor[how]();
    viewer.repaint(cursor);
  };
  return {
    find: (query, options = {}) => unlessDisposed(() => viewer.find(cursor, query, options), []),
    next: () => unlessDisposed(() => viewer.activate(cursor.next(), cursor), null),
    prev: () => unlessDisposed(() => viewer.activate(cursor.prev(), cursor), null),
    clear: drop('clear'),
    dispose: drop('dispose'),
  };
}
