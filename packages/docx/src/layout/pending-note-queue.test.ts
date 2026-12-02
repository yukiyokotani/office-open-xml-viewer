import { describe, expect, it } from 'vitest';
import { PendingNoteQueue } from './pending-note-queue.js';

const ids = (queue: PendingNoteQueue<number>) => queue.entries().map((note) => `${note.id}:${note.cursor}`);

describe('PendingNoteQueue', () => {
  it('puts what is left of the notes a page reaches back at the front, in band order', () => {
    const queue = new PendingNoteQueue<number>();
    for (const id of ['a', 'b', 'c', 'd']) queue.push({ id, cursor: 0 });
    // The page reaches a and b: a ends, b is cut.
    queue.replacePrefix(2, [{ id: 'b', cursor: 3 }]);
    queue.push({ id: 'e', cursor: 1 });
    expect(ids(queue)).toEqual(['b:3', 'c:0', 'd:0', 'e:1']);
    expect([queue.at(0)!.id, queue.at(1)!.id, queue.at(3)!.id, queue.at(4)]).toEqual(['b', 'c', 'e', undefined]);
    // The next page reaches b, c and d and finishes them.
    queue.replacePrefix(3, []);
    expect(ids(queue)).toEqual(['e:1']);
    expect(queue.size).toBe(1);
    expect(() => queue.replacePrefix(2, [])).toThrow(RangeError);
  });

  it('restores a snapshot and answers which notes waited at it', () => {
    const queue = new PendingNoteQueue<number>();
    queue.push({ id: 'a', cursor: 1 });
    queue.push({ id: 'b', cursor: 2 });
    const open = queue.snapshot();
    queue.replacePrefix(1, [{ id: 'a', cursor: 5 }]);
    queue.push({ id: 'c', cursor: 3 });
    // c was queued after the snapshot; a and b waited at it.
    expect(['a', 'b', 'c', 'z'].map((id) => queue.waitedAt(open, id))).toEqual([true, true, false, false]);
    expect(queue.entries(open).map((note) => note.id)).toEqual(['a', 'b']);
    queue.restore(open);
    expect(ids(queue)).toEqual(['a:1', 'b:2']);
    // A note finished before a later snapshot did not wait at it, even when
    // a restore dropped the entry its id last pointed at.
    queue.replacePrefix(2, []);
    queue.push({ id: 'b', cursor: 7 });
    const later = queue.snapshot();
    expect(queue.waitedAt(later, 'b')).toBe(true);
    expect(queue.waitedAt(later, 'a')).toBe(false);
    queue.restore(Object.freeze({ ...later, end: later.end - 1 }));
    expect(queue.waitedAt(queue.snapshot(), 'b')).toBe(false);
  });

  it('returns each waiting note queued behind the others once', () => {
    const queue = new PendingNoteQueue<number>();
    queue.push({ id: 'a', cursor: 0 });
    queue.push({ id: 'b', cursor: 0 });
    const open = queue.snapshot();
    expect(queue.takeUnvisited().map((note) => note.id)).toEqual(['a', 'b']);
    expect(queue.takeUnvisited()).toEqual([]);
    queue.push({ id: 'c', cursor: 0 });
    queue.restore(open);
    queue.push({ id: 'd', cursor: 0 });
    queue.replacePrefix(1, []);
    expect(queue.takeUnvisited().map((note) => note.id)).toEqual(['d']);
  });

  it('counts the notes that have not started through prefix replacement', () => {
    const queue = new PendingNoteQueue<number>();
    for (const id of ['a', 'b', 'c', 'd']) queue.push({ id, cursor: null });
    expect(queue.hasUnstarted).toBe(true);
    // The page reaches a and b: a ends, b is cut.
    queue.replacePrefix(2, [{ id: 'b', cursor: 3 }]);
    queue.push({ id: 'e', cursor: 1 });
    expect(ids(queue)).toEqual(['b:3', 'c:null', 'd:null', 'e:1']);
    expect([queue.at(0)!.id, queue.at(1)!.id, queue.at(3)!.id, queue.at(4)]).toEqual(['b', 'c', 'e', undefined]);
    // The next page reaches b, c and d and finishes them.
    queue.replacePrefix(3, []);
    expect(ids(queue)).toEqual(['e:1']);
    expect(queue.hasUnstarted).toBe(false);
    expect(queue.size).toBe(1);
  });

  it('reads a snapshot by index and replaces the whole queue', () => {
    const queue = new PendingNoteQueue<number>();
    queue.push({ id: 'a', cursor: 1 });
    queue.push({ id: 'b', cursor: null });
    const open = queue.snapshot();
    queue.replacePrefix(1, []);
    queue.push({ id: 'c', cursor: null });
    expect(PendingNoteQueue.sizeOf(open)).toBe(2);
    expect([queue.atSnapshot(open, 0)!.id, queue.atSnapshot(open, 1)!.id, queue.atSnapshot(open, 2)]).toEqual(['a', 'b', undefined]);
    expect(queue.entries(open).map((note) => note.id)).toEqual(['a', 'b']);
    queue.restore(open);
    expect(ids(queue)).toEqual(['a:1', 'b:null']);
    queue.replaceAll([{ id: 'z', cursor: 2 }]);
    expect(ids(queue)).toEqual(['z:2']);
    expect(queue.hasUnstarted).toBe(false);
  });
});
