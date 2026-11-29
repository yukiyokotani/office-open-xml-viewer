/**
 * The footnotes a closed page left unfinished, in band order: each with the
 * cursor its unpainted suffix starts at, or null for a note that has not
 * started (body-paginator.ts admitPageStartNotes).
 *
 * A page works on the front of the queue only: the notes it reaches are
 * taken from the front and what is left of them is put back there, while
 * the notes behind them stay where they are. So a page costs work in the
 * notes it reaches, not in the length of the queue, and a snapshot of the
 * queue (a page checkpoint, the queue as a page found it) is three numbers
 * and a reference: entries behind the front are appended and consumed,
 * never rewritten.
 */
export type PendingNote<Cursor> = Readonly<{ id: string; cursor: Cursor | null }>;

export type PendingNoteQueueSnapshot<Cursor> = Readonly<{
  front: readonly PendingNote<Cursor>[];
  frontUnstarted: number;
  head: number;
  end: number;
  backUnstarted: number;
  frontIds: ReadonlySet<string>;
}>;

export class PendingNoteQueue<Cursor> {
  /** What is left of the notes a page reached, ahead of `back`. */
  private front: readonly PendingNote<Cursor>[] = Object.freeze([]);
  private frontUnstarted = 0;
  private frontIds: ReadonlySet<string> = new Set();
  /** The notes no page has reached since they were queued, from `head`. */
  private readonly back: PendingNote<Cursor>[] = [];
  private head = 0;
  private backUnstarted = 0;
  /** Where each note was appended to `back`, ascending; an index outside
   * `head` to the end of `back` (consumed, or dropped by `restore`) is stale. */
  private readonly backAt = new Map<string, number[]>();

  get size(): number { return this.front.length + this.back.length - this.head; }

  /** Whether a note that has not started waits in the queue. */
  get hasUnstarted(): boolean { return this.frontUnstarted + this.backUnstarted > 0; }

  /** Whether the note `id` waits in the queue. */
  has(id: string): boolean {
    if (this.frontIds.has(id)) return true;
    const at = this.backAt.get(id);
    return at !== undefined && at.some((index) => index >= this.head && index < this.back.length
      && this.back[index]!.id === id);
  }

  /** Queues a note behind every other. A note waits in the queue once: one
   * that already waits keeps its entry, and its place. */
  push(note: PendingNote<Cursor>): void {
    if (this.has(note.id)) return;
    const at = this.backAt.get(note.id);
    if (at) {
      // Drop the stale indexes past the end (restored away) before appending.
      while (at.length > 0 && at.at(-1)! >= this.back.length) at.pop();
      at.push(this.back.length);
    } else this.backAt.set(note.id, [this.back.length]);
    this.back.push(note);
    if (note.cursor === null) this.backUnstarted += 1;
  }

  /** The note at `index` in band order. */
  at(index: number): PendingNote<Cursor> | undefined {
    return index < this.front.length ? this.front[index] : this.back[this.head + index - this.front.length];
  }

  /** Takes the first `count` notes and puts `left`, what is left of them,
   * back at the front in their place. */
  replacePrefix(count: number, left: readonly PendingNote<Cursor>[]): void {
    const fromFront = Math.min(count, this.front.length);
    const fromBack = count - fromFront;
    for (let index = 0; index < fromBack; index += 1) {
      if (this.back[this.head + index]!.cursor === null) this.backUnstarted -= 1;
    }
    this.head += fromBack;
    this.front = Object.freeze([...left, ...this.front.slice(fromFront)]);
    this.frontUnstarted = this.front.reduce((sum, note) => sum + (note.cursor === null ? 1 : 0), 0);
    this.frontIds = new Set(this.front.map((note) => note.id));
  }

  snapshot(): PendingNoteQueueSnapshot<Cursor> {
    return Object.freeze({
      front: this.front, frontUnstarted: this.frontUnstarted, frontIds: this.frontIds,
      head: this.head, end: this.back.length, backUnstarted: this.backUnstarted,
    });
  }

  /** The queue as it was at `snapshot`: the notes queued since are dropped. */
  restore(snapshot: PendingNoteQueueSnapshot<Cursor>): void {
    this.front = snapshot.front;
    this.frontUnstarted = snapshot.frontUnstarted;
    this.frontIds = snapshot.frontIds;
    this.head = snapshot.head;
    this.back.length = snapshot.end;
    this.backUnstarted = snapshot.backUnstarted;
  }

  /** How many notes the queue held at `snapshot`. */
  static sizeOf<Cursor>(snapshot: PendingNoteQueueSnapshot<Cursor>): number {
    return snapshot.front.length + snapshot.end - snapshot.head;
  }

  /** The note at `index` of the queue as it was at `snapshot` (which this
   * queue has not been restored past). */
  atSnapshot(snapshot: PendingNoteQueueSnapshot<Cursor>, index: number): PendingNote<Cursor> | undefined {
    if (index < snapshot.front.length) return snapshot.front[index];
    const at = snapshot.head + index - snapshot.front.length;
    return at < snapshot.end ? this.back[at] : undefined;
  }

  /** Every note of the queue in band order (work in the queue's length:
   * for a consumer that takes the whole queue). */
  entries(snapshot: PendingNoteQueueSnapshot<Cursor> = this.snapshot()): PendingNote<Cursor>[] {
    return [...snapshot.front, ...this.back.slice(snapshot.head, snapshot.end)];
  }

  /** Replaces the whole queue (see `entries`). */
  replaceAll(notes: readonly PendingNote<Cursor>[]): void {
    this.replacePrefix(this.size, notes);
  }
}
