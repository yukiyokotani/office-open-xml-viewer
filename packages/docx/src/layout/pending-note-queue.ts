/**
 * The footnotes closed pages left unfinished, in band order, each with the
 * cursor its unpainted suffix starts at (body-paginator.ts
 * placePendingFootnoteContinuations).
 *
 * A page works on the front of the queue only: the notes it reaches are
 * taken from the front and what is left of them is put back there, while
 * the notes behind them stay where they are. So a page costs work in the
 * notes it reaches, not in the length of the queue (#2377), and a snapshot
 * of the queue (a page checkpoint, the queue as a page found it) is a few
 * numbers and a reference: entries behind the front are appended and
 * consumed, never rewritten.
 */
export type PendingNote<Cursor> = Readonly<{ id: string; cursor: Cursor }>;

export type PendingNoteQueueSnapshot<Cursor> = Readonly<{
  front: readonly PendingNote<Cursor>[];
  head: number;
  end: number;
}>;

export class PendingNoteQueue<Cursor> {
  /** What is left of the notes a page reached, ahead of `back`. */
  private front: readonly PendingNote<Cursor>[] = Object.freeze([]);
  /** The notes no page has reached since they were queued, from `head`. */
  private readonly back: PendingNote<Cursor>[] = [];
  private head = 0;
  /** The index in `back` each id was last pushed at. An index at or past
   * `back.length`, or holding another id, is stale (`restore`). */
  private readonly backIndexById = new Map<string, number>();
  /** The end of `back` that `takeUnvisited` last read to. */
  private visited = 0;

  get size(): number { return this.front.length + this.back.length - this.head; }

  /** Queues a note behind every other. */
  push(note: PendingNote<Cursor>): void {
    this.backIndexById.set(note.id, this.back.length);
    this.back.push(note);
  }

  /** The note at `index` in band order. */
  at(index: number): PendingNote<Cursor> | undefined {
    return index < this.front.length ? this.front[index] : this.back[this.head + index - this.front.length];
  }

  /** Takes the first `count` notes and puts `left`, what is left of them,
   * back at the front in their place. */
  replacePrefix(count: number, left: readonly PendingNote<Cursor>[]): void {
    if (!Number.isSafeInteger(count) || count < 0 || count > this.size) {
      throw new RangeError('Invalid pending note prefix');
    }
    const fromFront = Math.min(count, this.front.length);
    this.head += count - fromFront;
    this.front = Object.freeze([...left, ...this.front.slice(fromFront)]);
  }

  snapshot(): PendingNoteQueueSnapshot<Cursor> {
    return Object.freeze({ front: this.front, head: this.head, end: this.back.length });
  }

  /** The queue as it was at `snapshot`: the notes queued since are dropped. */
  restore(snapshot: PendingNoteQueueSnapshot<Cursor>): void {
    this.front = snapshot.front;
    this.head = snapshot.head;
    this.back.length = snapshot.end;
    this.visited = Math.min(this.visited, snapshot.end);
  }

  /** The notes queued behind every other since the last call (or since the
   * restore that dropped them) that are still in the queue. Each entry is
   * returned once, so a caller visiting every waiting note on each page
   * does work in the notes, not in notes × pages. */
  takeUnvisited(): PendingNote<Cursor>[] {
    const unvisited = this.back.slice(Math.max(this.head, this.visited));
    this.visited = this.back.length;
    return unvisited;
  }

  /** Whether the note `id` waited in the queue as it was at `snapshot`
   * (which this queue has not been restored past). The front is the few
   * notes a page reached; the rest is one lookup. */
  waitedAt(snapshot: PendingNoteQueueSnapshot<Cursor>, id: string): boolean {
    const index = this.backIndexById.get(id);
    if (index !== undefined && index >= snapshot.head && index < snapshot.end && this.back[index]?.id === id) {
      return true;
    }
    return snapshot.front.some(note => note.id === id);
  }

  /** Every note of the queue as it was at `snapshot`, in band order (work in
   * the queue's length: only for a consumer that reads the whole queue). */
  entries(snapshot: PendingNoteQueueSnapshot<Cursor> = this.snapshot()): PendingNote<Cursor>[] {
    return [...snapshot.front, ...this.back.slice(snapshot.head, snapshot.end)];
  }
}
