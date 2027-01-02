import { expect, it, vi } from 'vitest';
import { UnitFindController } from './find-controller';
import { MarkControl, type LocatedPlace } from './mark-control';
import { createMarkSession } from './mark-sessions';

const runs = () => [{ text: 'alpha' }];
const shown = (unit: number): LocatedPlace => ({ status: 'shown', settled: true, units: [{ unit, slices: [{ runIndex: 0, start: 0, end: 5 }] }] });
const open: LocatedPlace = { status: 'not-drawn', settled: false, units: [] };

/** A session whose places are units, which are looked up one at a time. */
function setUp() {
  const find = new UnitFindController<{ text: string }, number>(() => 3, async () => runs(), (unit) => unit);
  let known = new Map<number, LocatedPlace>();
  let more = false;
  const read = vi.fn(async (_unit: number): Promise<void> => {});
  const load = vi.fn(async () => {});
  const report = vi.fn();
  const collect = vi.fn(async () => {});
  const reveal = vi.fn(async () => {});
  const session = createMarkSession<number, number, { text: string }>(find, {
    ready: () => true, redraw() {}, own: (wait) => wait(),
    load: async (cursor) => {
      await load();
      return new MarkControl<number, number>(cursor, {
        locate: async (places) => {
          const next = places.find((unit) => !known.has(unit));
          if (next !== undefined) {
            await read(next);
            await find.ensureRuns([next]);
            if (find.unitRuns(next)) known.set(next, shown(next));
          }
          more = places.some((unit) => !known.has(unit));
          return places.map((unit) => known.get(unit) ?? open);
        },
        more: () => more,
        location: (unit) => unit, layout: (change) => change, collect, redraw() {},
        reveal, report,
        clientRects: (units) => units.filter(({ unit }) => cursor.drawnRuns(unit)).map(({ unit }) => unit as unknown as DOMRect),
      });
    },
  });
  return {
    find, session, load, read, report, collect, reveal,
    painted: () => [0, 1, 2].filter((unit) => find.unitHighlights(unit).length > 0),
    relayout: () => { known = new Map(); find.invalidate(true, false); },
  };
}

it('finds all marks again after a change of layout that nobody waits for', async () => {
  const { find, session, painted, relayout, read } = setUp();
  await session.show([0, 1, 2]);
  let go!: () => void;
  read.mockImplementationOnce(() => new Promise<void>((resolve) => { go = resolve; }));
  relayout();
  await vi.waitFor(() => expect(go).toBeDefined());
  expect(painted()).toEqual([0, 1, 2]);
  // A unit with other text is not marked before all of them are found.
  find.setUnitRuns(2, [{ text: 'other' }]);
  expect(painted()).toEqual([0, 1]);
  go();
  await vi.waitFor(() => expect(painted()).toEqual([0, 1, 2]));
  expect(find.relocating).toBe(false);
});

it('loads again for a reveal when loading has failed', async () => {
  const { session, load, painted } = setUp();
  load.mockRejectedValueOnce(new Error('load'));
  await expect(session.show([0, 1])).rejects.toThrow('load');
  expect(await session.reveal(1)).toMatchObject({ status: 'shown' });
  await vi.waitFor(() => expect(painted()).toEqual([0, 1]));
});

it('resolves a call that was replaced before loading failed', async () => {
  const { session, load } = setUp();
  load.mockRejectedValue(new Error('load'));
  const pending = session.show([0]);
  const revealed = session.reveal(0);
  session.dispose();
  expect(await pending).toEqual([]);
  expect(await revealed).toBeNull();
});

it('keeps the marks that were found when another cannot be looked up', async () => {
  const { session, read, painted } = setUp();
  read.mockImplementation(async (unit) => { if (unit === 2) throw new Error('unit'); });
  await expect(session.show([0, 1, 2])).rejects.toThrow('unit');
  expect(painted()).toEqual([0, 1]);
  expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
  expect(painted()).toEqual([0, 1]);
});

it('looks marks up again when a unit divides its text otherwise', async () => {
  const { find, session, painted } = setUp();
  await session.show([0, 1]);
  find.setUnitRuns(1, [{ text: 'al' }, { text: 'pha' }]);
  // Until then nothing is marked there, and the other unit stays as it is.
  expect(painted()).toEqual([0]);
  expect(session.getClientRects(1)).toEqual([]);
  expect(session.getClientRects(0)).toEqual([0]);
  await vi.waitFor(() => expect(painted()).toEqual([0, 1]));
  expect(session.getClientRects(1)).toEqual([1]);
  // The same division in other places needs no lookup.
  find.setUnitRuns(1, [{ text: 'al' }, { text: 'pha' }]);
  expect(painted()).toEqual([0, 1]);
});

it('measures marks on an unchanged unit at any time after a change of layout', async () => {
  const { find, session, painted, relayout, collect } = setUp();
  await session.show([0]);
  let go!: () => void;
  collect.mockImplementationOnce(async () => {
    // A format whose places do not need the text of a page.
    (find as unknown as { _runs: Map<number, unknown> })._runs.delete(0);
    await new Promise<void>((resolve) => { go = resolve; });
    await find.ensureRuns([0]);
  });
  relayout();
  await vi.waitFor(() => expect(go).toBeDefined());
  expect(session.getClientRects(0)).toEqual([0]);
  expect(painted()).toEqual([0]);
  go();
  await vi.waitFor(() => expect(find.relocating).toBe(false));
  expect(session.getClientRects(0)).toEqual([0]);
});

it('paints what is found again step by step when only one unit divided its text otherwise', async () => {
  const { find, session, painted, read } = setUp();
  const waiting: (() => void)[] = [];
  read.mockImplementation((unit) => unit === 0 ? Promise.resolve() : new Promise<void>((resolve) => { waiting.push(resolve); }));
  const shown = session.show([0, 1, 2]);
  await vi.waitFor(() => expect(painted()).toEqual([0]));
  find.setUnitRuns(0, [{ text: 'al' }, { text: 'pha' }]);
  expect(painted()).toEqual([]);
  await vi.waitFor(() => expect(waiting).toHaveLength(2));
  waiting[1]();
  // The last one is still to be looked up.
  await vi.waitFor(() => expect(waiting).toHaveLength(3));
  expect(painted()).toEqual([0, 1]);
  waiting[2]();
  expect(await shown).toMatchObject([{ status: 'shown' }, { status: 'shown' }, { status: 'shown' }]);
});

it('waits in a reveal for the marks of a unit that is rendered only then', async () => {
  const { find, session, reveal } = setUp();
  await session.show([0, 1]);
  reveal.mockImplementationOnce(async () => { find.setUnitRuns(1, [{ text: 'al' }, { text: 'pha' }]); });
  expect(await session.reveal(1)).toMatchObject({ status: 'shown' });
  expect(session.getClientRects(1)).toEqual([1]);
});
