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

  it('searches again on its own after replacing a scan, whose failure is not its own', async () => {
    const failures: ((reason: Error) => void)[] = [];
    const collect = vi.fn((unit: number) => unit === 1 && failures.length === 0
      ? new Promise<{ text: string }[]>((_resolve, reject) => { failures.push(reject); })
      : Promise.resolve([{ text: TEXT }]));
    const root = over(collect, 2);
    const first = root.find('beta');
    await new Promise((resolve) => setTimeout(resolve));
    const second = root.find('beta');
    const created = root.fork().find('beta');
    failures[0](new Error('superseded'));
    expect((await Promise.all([first, second, created])).map((matches) => matches.length)).toEqual([0, 2, 2]);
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
    // Nothing is highlighted any more, so no unit has to keep its runs.
    expect([created.isCurrent(request), root.anyEngaged, root.unitRuns(0)]).toEqual([true, false, undefined]);
    root.invalidate(true);
    expect(created.isCurrent(request)).toBe(false);
  });

  it('is not engaged by a search that failed, unless earlier matches stay', async () => {
    let failure: Error | undefined;
    const root = new UnitFindController(() => 1, async () => {
      if (failure) throw failure;
      return [{ text: 'alpha' }];
    }, (page) => ({ page }));
    failure = new Error('no runs');
    await expect(root.find('alpha')).rejects.toBe(failure);
    expect(root.anyEngaged).toBe(false);
    failure = undefined;
    expect(await root.find('alpha')).toHaveLength(1);
    expect(root.anyEngaged).toBe(true);
  });

  it('drops the geometry that a failed search leaves behind', async () => {
    const root = new UnitFindController(() => 2, async (unit): Promise<{ text: string }[]> => {
      if (unit === 1) throw new Error('no runs');
      return [{ text: 'alpha' }];
    }, (unit) => ({ unit }));
    const pending = root.find('alpha');
    // A mounted unit renders while the search runs.
    root.setUnitRuns(0, [{ text: 'alpha' }]);
    await expect(pending).rejects.toThrow('no runs');
    expect(root.unitRuns(0)).toBeUndefined();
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

  it('hands the failure of a navigation to the viewer when its session is gone', async () => {
    const root = over(collected(), 1);
    let fail!: (reason: Error) => void;
    const report = vi.fn();
    const session = findSessionHandle(root.fork(), {
      find: (cursor, query, options) => cursor.find(query, options),
      activate: () => new Promise<never>((_resolve, reject) => { fail = reject; }),
      repaint: vi.fn(),
      report,
    });
    await session.find('beta');
    const failure = new Error('paint failed');
    const kept = session.next();
    fail(failure);
    await expect(kept).rejects.toBe(failure);
    const given = session.next();
    session.dispose();
    fail(failure);
    await expect(given).resolves.toBeNull();
    expect(report.mock.calls).toEqual([[failure]]);
  });

  it('keeps the failure of a disposed session to itself', async () => {
    let fail!: (reason: Error) => void;
    const root = over(() => new Promise((_resolve, reject) => { fail = reject; }), 1);
    const viewer = { find: vi.fn((session, query, options) => session.find(query, options)),
      activate: vi.fn(async (match) => match), repaint: vi.fn(), report: vi.fn() };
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
