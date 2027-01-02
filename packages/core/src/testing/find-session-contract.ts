import { expect, it } from 'vitest';
import type { FindMatch } from '../search/find-match';
import type { FindSession } from '../search/find-session';
import type { FindQuery } from '../search/text-index';

/** The find surface every viewer has. */
interface FindViewer {
  findText(query: FindQuery): Promise<FindMatch[]>;
  findNext(): Promise<FindMatch | null>;
  clearFind(): void;
  createFindSession(): FindSession;
  destroy(): void;
}

/** One viewer over a document whose first page, slide or sheet holds 'alpha
 *  beta' twice, in two runs or cells. Its `findHighlightColors` are `match`
 *  'plain' and `active` 'active'. */
export interface FindSessionFixture {
  viewer: FindViewer;
  /** The backgrounds of the highlight boxes on that unit, bottom to top. */
  boxes(): string[];
  /** What drops the matches of every session, by name. */
  drops: Record<string, () => unknown>;
  /** Make the document one that is still being laid out; the returned function
   *  completes it. Absent where a document is always complete. */
  incomplete?(): () => void;
  /** Make such a document fail instead, as its loader reports it. */
  failLayout?(error: Error): void;
  /** What the viewer's `onError` received. */
  errors?: unknown[];
  /** Whether any session makes the rendered units keep their runs. */
  engaged?(): boolean;
  /** Whether `createFindSession` rejects a destroyed viewer, as the viewer's
   *  other methods do. */
  closedAfterDestroy?: boolean;
}

/** The behaviour of find sessions that is the same in all six viewers. */
export function findSessionContract(open: () => Promise<FindSessionFixture>): void {
  const searched = async () => {
    const fixture = await open();
    const first = fixture.viewer.createFindSession();
    const second = fixture.viewer.createFindSession();
    // The order of the searches does not matter for the order of painting.
    expect(await fixture.viewer.findText('alpha beta')).toHaveLength(2);
    expect(await second.find([{ text: 'beta', color: 'blue' }])).toHaveLength(2);
    expect(await first.find([{ text: 'alpha', color: 'red' }])).toHaveLength(2);
    return { ...fixture, first, second };
  };

  it('paints created sessions in creation order, the default one above them and one active match on top', async () => {
    const { viewer, first, second, boxes } = await searched();
    expect(boxes()).toEqual(['red', 'red', 'blue', 'blue', 'plain', 'plain']);
    expect(await first.next()).toMatchObject({ matchIndex: 0, text: 'alpha', color: 'red' });
    expect(boxes()).toEqual(['red', 'blue', 'blue', 'plain', 'plain', 'active']);
    expect(await second.next()).toMatchObject({ matchIndex: 0, text: 'beta' });
    expect(boxes()).toEqual(['red', 'red', 'blue', 'plain', 'plain', 'active']);
    // The first session kept its position although its active match lost its paint.
    expect(await first.next()).toMatchObject({ matchIndex: 1 });
    expect(await viewer.findNext()).toMatchObject({ matchIndex: 0, text: 'alpha beta' });
    expect(boxes()).toEqual(['red', 'red', 'blue', 'blue', 'plain', 'active']);
    expect(await second.prev()).toMatchObject({ matchIndex: 1 });
    viewer.destroy();
  });

  it('searches, clears and disposes one session without touching the others', async () => {
    const { viewer, first, second, boxes } = await searched();
    await second.next();
    await first.next();
    await first.find([{ text: 'alpha', color: 'green' }]);
    expect(boxes()).toEqual(['green', 'green', 'blue', 'blue', 'plain', 'plain']);
    viewer.clearFind();
    expect(boxes()).toEqual(['green', 'green', 'blue', 'blue']);
    expect(await viewer.findNext()).toBeNull();
    expect(await second.next()).toMatchObject({ matchIndex: 1 });
    second.clear();
    expect(boxes()).toEqual(['green', 'green']);
    expect(await second.next()).toBeNull();
    expect(await second.find('beta')).toHaveLength(2);
    expect(boxes()).toEqual(['green', 'green', 'plain', 'plain']);
    expect(await second.find('')).toEqual([]);
    first.dispose();
    expect(boxes()).toEqual([]);
    expect(await first.find('alpha')).toEqual([]);
    expect(await first.next()).toBeNull();
    expect(await first.prev()).toBeNull();
    first.clear();
    first.dispose();
    expect(await viewer.findText('alpha')).toHaveLength(2);
    expect(boxes()).toEqual(['plain', 'plain']);
    viewer.destroy();
  });

  it('drops the matches and positions of every session with the document, and keeps the handles', async () => {
    const { viewer, first, second, boxes, drops } = await searched();
    expect(Object.keys(drops)).not.toHaveLength(0);
    for (const [name, drop] of Object.entries(drops)) {
      expect(await first.next(), name).not.toBeNull();
      await drop();
      expect(boxes(), name).toEqual([]);
      for (const move of [() => first.next(), () => second.prev(), () => viewer.findNext()]) {
        expect(await move(), name).toBeNull();
      }
      await first.find([{ text: 'alpha', color: 'red' }]);
      await viewer.findText('beta');
      expect(boxes(), name).toEqual(['red', 'red', 'plain', 'plain']);
    }
    viewer.destroy();
  });

  it('disposes every session with the viewer', async () => {
    const { viewer, first, second, closedAfterDestroy } = await searched();
    await first.next();
    const pending = second.find('alpha');
    viewer.destroy();
    expect(await pending).toEqual([]);
    for (const session of [first, second]) {
      expect(await session.find('alpha')).toEqual([]);
      expect(await session.next()).toBeNull();
      expect(await session.prev()).toBeNull();
      session.clear();
      session.dispose();
    }
    if (closedAfterDestroy) {
      expect(() => viewer.createFindSession()).toThrow('destroyed');
      return;
    }
    const late = viewer.createFindSession();
    expect(await late.find('alpha')).toEqual([]);
    expect(await late.next()).toBeNull();
  });

  it.each(['none', 'clear', 'dispose'] as const)(
    'delivers a layout failure once while a session waits: %s', async (action) => {
      const { viewer, incomplete, failLayout, engaged, errors = [] } = await open();
      if (incomplete && failLayout) {
        const failure = new Error('layout failed');
        incomplete();
        const session = viewer.createFindSession();
        const pending = session.find('alpha').catch((error: unknown) => error);
        if (action !== 'none') session[action]();
        // Ownership of the failure ends with the promise jobs of the disposal.
        await new Promise((resolve) => setTimeout(resolve));
        failLayout(failure);
        await new Promise((resolve) => setTimeout(resolve));
        expect(await pending).toEqual(action === 'dispose' ? [] : failure);
        expect(errors).toEqual(action === 'dispose' ? [failure] : []);
        expect(engaged?.()).toBe(false);
      }
      viewer.destroy();
    });

  it('clears at once for an empty query while the document is laid out', async () => {
    const { viewer, boxes, incomplete } = await open();
    await viewer.findText('alpha');
    expect(boxes()).toHaveLength(2);
    const complete = incomplete?.();
    const cleared = viewer.findText('');
    await new Promise((resolve) => setTimeout(resolve));
    expect(boxes()).toEqual([]);
    complete?.();
    expect(await cleared).toEqual([]);
    viewer.destroy();
  });

  it('lets each session wait for the complete layout by itself', async () => {
    const { viewer, boxes, incomplete } = await open();
    if (incomplete) {
      const first = viewer.createFindSession();
      const second = viewer.createFindSession();
      const complete = incomplete();
      const waiting = [
        first.find('alpha'), second.find('beta'), viewer.findText('alpha'),
      ];
      second.clear();
      const replaced = viewer.findText([{ text: 'beta', color: 'blue' }]);
      complete();
      expect((await Promise.all([...waiting, replaced])).map((matches) => matches.length))
        .toEqual([2, 0, 0, 2]);
      expect(boxes()).toEqual(['plain', 'plain', 'blue', 'blue']);
    }
    viewer.destroy();
  });
}
