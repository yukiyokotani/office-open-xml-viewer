import { describe, expect, it, vi } from 'vitest';
import { setDocumentLayoutValidation } from '../testing/validation-policy.js';
import {
  deepFreezePlainData,
  deepFreezePlainDataWithFrozenAliases,
  isProcessedPlainDataRoot,
  markCallerDerivedPlainDataRoot,
  sealPlainData,
  sealPlainDataWithFrozenAliases,
  snapshotPlainData,
} from './plain-data.js';

// These cases exercise the strict diagnostic boundary on deliberately invalid
// inputs. Production snapshots receive engine-owned data and omit this pre-pass.
vi.mock('./validation-policy.js', () => ({ documentLayoutValidationEnabled: vi.fn(() => true) }));

describe('plain layout data snapshots', () => {
  it('freezes mutable descendants of an already frozen wrapper', () => {
    const child = { value: 1 };
    const wrapper = Object.freeze({ child });
    deepFreezePlainData(wrapper);

    expect(Object.isFrozen(child)).toBe(true);
  });

  it('freezes new occurrence values beside a deeply frozen source alias', () => {
    const source = deepFreezePlainData({ shared: { values: [1, 2] } });
    const projected = deepFreezePlainDataWithFrozenAliases({
      shared: source.shared,
      occurrence: { id: 'second', bounds: { xPt: 10 } },
    }, source);

    expect(projected.shared).toBe(source.shared);
    expect(Object.isFrozen(projected.occurrence)).toBe(true);
    expect(Object.isFrozen(projected.occurrence.bounds)).toBe(true);
    expect(structuredClone(projected)).toEqual({
      shared: { values: [1, 2] }, occurrence: { id: 'second', bounds: { xPt: 10 } },
    });
  });

  it('freezes an owned projection in place when its source root is deeply frozen', () => {
    const source = deepFreezePlainData({ shared: { values: [1, 2] }, xPt: 0 });
    const projected = { ...source, xPt: 10, occurrence: { id: 'page-2' } };
    const snapshot = snapshotPlainData(projected, 'layout payload', source);

    expect(snapshot).toBe(projected);
    expect(snapshot.shared).toBe(source.shared);
    expect(Object.isFrozen(snapshot.occurrence)).toBe(true);
    expect(structuredClone(snapshot)).toEqual({
      shared: { values: [1, 2] }, xPt: 10, occurrence: { id: 'page-2' },
    });
  });

  it('copies an owned projection whose source root is only shallowly frozen', () => {
    const source = Object.freeze({ shared: { values: [1, 2] } });
    const snapshot = snapshotPlainData({ ...source, xPt: 10 }, 'layout payload', source);
    source.shared.values[0] = 99;

    expect(snapshot.shared).not.toBe(source.shared);
    expect(snapshot.shared.values).toEqual([1, 2]);
  });

  it('preserves signed unbounded finite DrawingML source-rectangle percentages exactly', () => {
    const authored = { l: -0.25, t: 1.25, r: 1.5, b: -0.75 };
    const source = { srcRect: { ...authored } };
    const snapshot = snapshotPlainData(source, 'paint resource');
    source.srcRect.l = 0;

    expect(snapshot.srcRect).toEqual(authored);
    expect(structuredClone(snapshot).srcRect).toEqual(authored);
  });

  it('clones and deeply freezes plain data while preserving optional undefined values', () => {
    const source = { optional: undefined, nested: { values: [1, 'two'] } };
    const snapshot = snapshotPlainData(source, 'layout payload');

    source.nested.values[0] = 99;

    expect(snapshot).toEqual({ optional: undefined, nested: { values: [1, 'two'] } });
    expect(Object.isFrozen(snapshot)).toBe(true);
    expect(Object.isFrozen(snapshot.nested)).toBe(true);
    expect(Object.isFrozen(snapshot.nested.values)).toBe(true);
  });

  it.each([
    [() => undefined],
    [Symbol('invalid')],
    [1n],
    [new Map([['key', 'value']])],
  ])('rejects non-plain data %#', (invalid) => {
    expect(() => snapshotPlainData({ invalid }, 'layout payload'))
      .toThrow(/structured-clone-safe plain data/i);
  });

  it('rejects cyclic plain data', () => {
    const cyclic: { self?: object } = {};
    cyclic.self = cyclic;

    expect(() => snapshotPlainData(cyclic, 'layout payload'))
      .toThrow(/structured-clone-safe plain data/i);
  });

  it('preserves a shared plain-data DAG', () => {
    const shared = { value: 7 };
    const snapshot = snapshotPlainData({ first: shared, second: shared }, 'layout payload');
    expect(snapshot.first).toBe(snapshot.second);
  });

  it('preserves sparse-array length and holes exactly', () => {
    const sparse = new Array<string>(4);
    sparse[2] = 'present';

    const snapshot = snapshotPlainData(sparse, 'layout payload');

    expect(snapshot).toHaveLength(4);
    expect(0 in snapshot).toBe(false);
    expect(1 in snapshot).toBe(false);
    expect(2 in snapshot).toBe(true);
    expect(3 in snapshot).toBe(false);
  });

  it('rejects proxies like structuredClone', () => {
    const proxied = new Proxy({ value: 1 }, {});

    expect(() => structuredClone(proxied)).toThrow();
    expect(() => snapshotPlainData(proxied, 'layout payload'))
      .toThrow(/structured-clone-safe plain data/i);
    expect(() => sealPlainData(proxied, 'layout payload'))
      .toThrow(/structured-clone-safe plain data/i);
  });

  it('returns the identical reference for an already-processed graph', () => {
    const snapshot = snapshotPlainData({ nested: { values: [1, 2, 3] } }, 'layout payload');

    expect(snapshotPlainData(snapshot, 'layout payload')).toBe(snapshot);
  });

  it('reuses an already-processed subtree by reference inside a fresh wrapper', () => {
    const inner = snapshotPlainData({ big: [1, 2, 3] }, 'layout payload');
    const wrapped = snapshotPlainData({ inner, extra: 'new' }, 'layout payload');

    expect(wrapped.inner).toBe(inner);
    expect(wrapped.extra).toBe('new');
    expect(Object.isFrozen(wrapped)).toBe(true);
  });

  it('still validates new data next to an already-processed subtree', () => {
    const inner = snapshotPlainData({ ok: 1 }, 'layout payload');

    expect(() => snapshotPlainData({ inner, bad: () => undefined }, 'layout payload'))
      .toThrow(/structured-clone-safe plain data/i);
  });

  it('still validates frozen graphs that were never processed', () => {
    // Frozen alone does not imply validated: deepFreezePlainData never marks a
    // graph as processed, so this graph must still be walked and rejected.
    const frozenInvalid = deepFreezePlainData({ bad: () => undefined });

    expect(() => snapshotPlainData({ frozenInvalid }, 'layout payload'))
      .toThrow(/structured-clone-safe plain data/i);
  });

  it('freezes and checks a numeric-looking non-index array property', () => {
    const list = Object.assign([1], { '-1': { value: 1 } });
    deepFreezePlainData(list);
    expect(Object.isFrozen(list['-1'])).toBe(true);

    const invalid = Object.assign([1], { '-1': { value: Number.NaN } });
    expect(() => deepFreezePlainData(invalid)).toThrow(/finite/);
  });

  it('shares block layouts copied by an earlier snapshot', () => {
    // A table cell holds a sealed paragraph layout; the first snapshot copies
    // it (sealing alone is not verification), later snapshots share the copy.
    const paragraph = deepFreezePlainData({ kind: 'paragraph', lines: [{ xPt: 1 }] });
    const input = snapshotPlainData({ cells: [{ blocks: [{ layout: paragraph }] }] }, 'layout payload');
    const copied = input.cells[0]!.blocks[0]!.layout;
    expect(copied).not.toBe(paragraph);

    const result = snapshotPlainData({ rows: [{ blocks: [{ layout: copied, offsetPt: 2 }] }] }, 'layout payload');
    expect(result.rows[0]!.blocks[0]!.layout).toBe(copied);
    expect(structuredClone(result)).toEqual({
      rows: [{ blocks: [{ layout: { kind: 'paragraph', lines: [{ xPt: 1 }] }, offsetPt: 2 }] }],
    });
  });

  it('treats sealed builder-owned data as already processed', () => {
    const child = { value: 1 };
    const sealed = sealPlainData({ first: child, second: child }, 'layout payload');

    expect(snapshotPlainData(sealed, 'layout payload')).toBe(sealed);
    expect(sealed.first).toBe(sealed.second);
    expect(Object.isFrozen(sealed.first)).toBe(true);
    expect(structuredClone(sealed)).toEqual({ first: { value: 1 }, second: { value: 1 } });
  });

  it('preserves an own enumerable __proto__ data property like structuredClone', () => {
    const source = Object.defineProperty({ marker: 1 }, '__proto__', {
      value: { polluted: false },
      enumerable: true,
      writable: true,
      configurable: true,
    });
    const snapshot = snapshotPlainData(source, 'layout payload') as Record<string, unknown>;

    expect(Object.prototype.hasOwnProperty.call(snapshot, '__proto__')).toBe(true);
    expect((snapshot as { __proto__: unknown }).__proto__).toEqual({ polluted: false });
    expect(Object.getPrototypeOf(snapshot)).toBe(Object.prototype);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });

  it.each([
    ['accessor', (value: object) => Object.defineProperty(value, 'hidden', {
      enumerable: true, get: () => ({ retainedClosure: true }),
    })],
    ['non-enumerable', (value: object) => Object.defineProperty(value, 'hidden', {
      enumerable: false, value: 'secret',
    })],
    ['symbol', (value: object) => Object.defineProperty(value, Symbol('hidden'), {
      enumerable: true, value: 'secret',
    })],
  ])('rejects %s properties before sealing builder-owned data', (_kind, define) => {
    const value = {};
    define(value);
    expect(() => sealPlainData(value, 'layout payload'))
      .toThrow(/enumerable|string|data property/i);
  });

  it('seals projections over processed roots and never brands a caller-derived accessor graph', () => {
    const processed = sealPlainData({ shared: { values: [1, 2] }, xPt: 0 }, 'layout payload');
    const projected = sealPlainDataWithFrozenAliases(
      { ...processed, xPt: 10, extra: { yPt: 5 } },
      'layout payload',
      processed,
    );
    expect(isProcessedPlainDataRoot(projected)).toBe(true);
    expect(projected.shared).toBe(processed.shared);
    expect(Object.isFrozen(projected.extra)).toBe(true);

    const frozenInvalid = deepFreezePlainData({ bad: new Date() });
    expect(() => sealPlainDataWithFrozenAliases({ ...frozenInvalid, xPt: 1 }, 'layout payload', frozenInvalid))
      .toThrow(/structured-clone-safe plain data/i);

    // An accessor is never vouched for as plain data: it may answer
    // differently on each read. The seal rejects it with its strict pre-pass.
    // With that pass disabled, a root holding what a caller-supplied service
    // returned is caller-derived: its first snapshot copies it rather than
    // branding it, and no projection aliases it.
    let reads = 0;
    const accessor = Object.freeze({
      get value() {
        reads += 1;
        return reads;
      },
    });
    expect(() => sealPlainData({ shared: accessor, xPt: 0 }, 'layout payload'))
      .toThrow(/data property/i);
    setDocumentLayoutValidation(false);
    try {
      const freezeOnly = deepFreezePlainData({ shared: accessor, xPt: 0 });
      markCallerDerivedPlainDataRoot(freezeOnly);
      expect(isProcessedPlainDataRoot(freezeOnly)).toBe(false);
      const copy = snapshotPlainData(freezeOnly, 'layout payload');
      expect(copy).not.toBe(freezeOnly);
      expect(isProcessedPlainDataRoot(copy)).toBe(true);
      expect(Object.getOwnPropertyDescriptor(copy.shared, 'value')).toHaveProperty('value');
      const answered = copy.shared.value;
      // Later snapshots of the same root share the first copy: what the
      // accessor answers afterwards never reaches retained data.
      expect(snapshotPlainData(freezeOnly, 'layout payload')).toBe(copy);
      expect(copy.shared.value).toBe(answered);
      const projected = snapshotPlainData({ ...freezeOnly, xPt: 1 }, 'layout payload', freezeOnly);
      expect(Object.getOwnPropertyDescriptor(projected.shared, 'value')).toHaveProperty('value');
      // A graph sealed over a caller-derived root is frozen, never branded.
      const sealed = sealPlainData({ inner: freezeOnly }, 'layout payload');
      expect(isProcessedPlainDataRoot(sealed)).toBe(false);
      expect(Object.getOwnPropertyDescriptor(
        snapshotPlainData(sealed, 'layout payload').inner.shared, 'value',
      )).toHaveProperty('value');
    } finally {
      setDocumentLayoutValidation(true);
    }
  });
});
