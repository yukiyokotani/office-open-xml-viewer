import { describe, expect, it, vi } from 'vitest';
import { UnitFindController } from './find-controller';
import { findSessionHandle } from './find-sessions';

const TEXT = 'alpha beta alpha';
const collected = (text = TEXT) => vi.fn(async (_unit: number) => [{ text }]);
const over = (collect: (unit: number) => Promise<{ text: string }[]>, units = 3) =>
  new UnitFindController(() => units, collect, (unit) => ({ unit }));

describe('find sessions over one document', () => {
  it('collects each unit once for sessions that search at the same time', async () => {
    const collect = collected();
    const root = over(collect);
    const created = root.fork();
    const [both, one] = await Promise.all([created.find(['alpha', 'beta']), root.find('beta')]);
    expect([both.length, one.length]).toEqual([9, 3]);
    expect(collect.mock.calls.map(([unit]) => unit)).toEqual([0, 1, 2]);
    await root.fork().find('alpha');
    expect(collect).toHaveBeenCalledTimes(3);
    expect(created.unitRuns(0)).toBe(root.unitRuns(0));
  });

  it('asks again for a unit that could not be collected', async () => {
    const collect = collected().mockRejectedValueOnce(new Error('offline'));
    const root = over(collect, 1);
    await expect(root.find('beta')).rejects.toThrow('offline');
    await expect(root.fork().find('beta')).resolves.toHaveLength(1);
  });

  it('keeps the runs until no session has a query', async () => {
    const root = over(collected());
    const created = root.fork();
    expect(root.anyEngaged).toBe(false);
    await Promise.all([root.find('beta'), created.find('alpha')]);
    root.clear();
    expect([root.anyEngaged, root.unitRuns(0)?.length, root.matches()]).toEqual([true, 1, []]);
    created.dispose();
    expect([root.anyEngaged, root.unitRuns(0)]).toEqual([false, undefined]);
  });

  it('stops only the scan and the request of the session that is cleared', async () => {
    const root = over(collected());
    const created = root.fork();
    const requests = [root.begin(), created.begin()];
    const pending = [root.find('beta'), created.find('beta')];
    created.clear();
    expect([root.isCurrent(requests[0]), created.isCurrent(requests[1])]).toEqual([true, false]);
    expect((await Promise.all(pending)).map((matches) => matches.length)).toEqual([3, 0]);
  });

  it('drops all matches with the document, and pending requests only when told to', async () => {
    const root = over(collected());
    const created = root.fork();
    await Promise.all([root.find('beta'), created.find('alpha')]);
    created.next();
    const request = created.begin();
    root.invalidate();
    expect([root.matches(), created.matches(), root.unitHighlights(0)]).toEqual([[], [], []]);
    expect([created.isCurrent(request), root.anyEngaged, root.unitRuns(0)]).toEqual([true, true, undefined]);
    root.invalidate(true);
    expect([created.isCurrent(request), root.anyEngaged]).toEqual([false, false]);
  });

  it('paints no active match once the session that moved last searched again', async () => {
    const root = over(collected(), 1);
    const created = root.fork();
    await Promise.all([root.find('beta'), created.find('alpha')]);
    root.next();
    created.next();
    await created.find('beta');
    expect(root.unitHighlights(0).some((highlight) => highlight.active)).toBe(false);
    // A move that finds nothing leaves the painted match alone.
    root.next();
    await created.find('nothing');
    expect(created.next()).toBeNull();
    expect(root.unitHighlights(0)).toMatchObject([{ active: true }]);
  });

  it('keeps the failure of a disposed session to itself', async () => {
    let fail!: (reason: Error) => void;
    const root = over(() => new Promise((_resolve, reject) => { fail = reject; }), 1);
    const viewer = { find: vi.fn((session, query, options) => session.find(query, options)),
      activate: vi.fn(async (match) => match), repaint: vi.fn() };
    const session = findSessionHandle(root.fork(), viewer);
    const pending = session.find('beta');
    root.dispose();
    fail(new Error('worker closed'));
    await expect(pending).resolves.toEqual([]);
    await expect(session.find('beta')).resolves.toEqual([]);
    session.clear();
    session.dispose();
    expect([viewer.find, viewer.repaint].map((hook) => hook.mock.calls.length)).toEqual([1, 0]);
    expect(root.fork().disposed).toBe(true);
  });
});
