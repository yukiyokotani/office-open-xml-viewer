import { describe, expect, it, vi } from 'vitest';
import type { WasmParserHost } from '../worker/wasm-guard';
import { isArchiveUnavailableError } from '../worker/archive-unavailable';
import type { OpenedModelSourceModule } from './model-source';
import {
  copyingCursorArchive, runModelSourceOperation, WorkerModelSourceOwner,
  type OoxmlSourceArchive, type WorkerSourceArchive,
} from './worker-model-source';

describe('copyingCursorArchive', () => {
  it('copies the cursor bytes and keeps the archive as `this`', () => {
    const shared = new Uint8Array([9, 1, 2, 3, 9]);
    const archive = {
      offset: 1,
      pull(length: number) { return shared.subarray(this.offset, this.offset + length); },
      other() { return this.offset; },
    };
    const wrapped = copyingCursorArchive(archive, 'pull');
    const bytes = wrapped.pull(3);
    expect([...bytes]).toEqual([1, 2, 3]);
    expect(bytes.buffer).not.toBe(shared.buffer);
    expect(bytes.byteOffset).toBe(0);
    expect(bytes.buffer.byteLength).toBe(3);
    expect(wrapped.other()).toBe(1);
  });
});

describe('runModelSourceOperation', () => {
  it('closes the source only on a WASM trap, then rethrows', () => {
    const onTrap = vi.fn(() => { throw new Error('close failed'); });
    const trap = new WebAssembly.RuntimeError('unreachable');
    expect(() => runModelSourceOperation(() => { throw trap; }, onTrap)).toThrow(trap);
    expect(onTrap).toHaveBeenCalledTimes(1);
    const ordinary = new Error('ordinary');
    expect(() => runModelSourceOperation(() => { throw ordinary; }, onTrap)).toThrow(ordinary);
    expect(onTrap).toHaveBeenCalledTimes(1);
    expect(runModelSourceOperation(() => 7, onTrap)).toBe(7);
  });
});

describe('WorkerModelSourceOwner', () => {
  interface TestArchive extends WorkerSourceArchive { pull(): Uint8Array }
  type TestModel = TestArchive & Partial<OoxmlSourceArchive>;
  type TestOoxml = TestArchive & OoxmlSourceArchive;

  class TestOwner extends WorkerModelSourceOwner<TestArchive, TestModel, TestOoxml> {
    constructor(host: WasmParserHost<TestOoxml>) { super(host, { noun: 'Thing', cursorMethod: 'pull' }); }
    open(opened: OpenedModelSourceModule<TestModel>, superseded?: boolean) {
      return this.adopt(opened, (value) => {
        if ('bad' in value) throw new TypeError('bad view default');
        return { ...value };
      }, superseded);
    }
  }

  const shared = new Uint8Array([9, 1, 2, 9]);
  const model = (extra: Partial<OoxmlSourceArchive> = {}): TestModel => ({
    extract_image: () => shared.subarray(1, 3),
    pull: () => shared.subarray(1, 3),
    ...extra,
  });
  const hostOf = (archive: TestOoxml | null) => {
    const host = { archive, run: vi.fn(<T>(operation: () => T) => operation()) };
    return { host, value: host as unknown as WasmParserHost<TestOoxml> };
  };
  const opened = (archive: TestModel, viewDefaults: Record<string, boolean> = {}) =>
    ({ archive, viewDefaults, close: vi.fn() });

  it('runs the parser archive under its host', () => {
    const archive = { ...model(), resource_usage: () => new Uint8Array([5]), to_markdown: () => '# ooxml' };
    const { host, value } = hostOf(archive);
    const owner = new TestOwner(value);
    expect(owner.kind).toBe('ooxml');
    expect(owner.cursor()).toBe(archive);
    expect(owner.toMarkdown()).toBe('# ooxml');
    expect([...owner.resourceUsage()!]).toEqual([5]);
    expect([...new Uint8Array(owner.extractImage('a'))]).toEqual([1, 2]);
    expect(host.run).toHaveBeenCalledTimes(3);
  });

  it('names the document in the errors of an empty owner', () => {
    const owner = new TestOwner(hostOf(null).value);
    let unavailable: unknown;
    try { owner.execute(() => 0); } catch (error) { unavailable = error; }
    expect(unavailable).toMatchObject({ message: 'Thing not loaded' });
    expect(isArchiveUnavailableError(unavailable)).toBe(true);
    expect(() => owner.toMarkdown()).toThrow('Thing not loaded');
    expect(() => owner.resourceUsage()).toThrow('Thing not loaded');
  });

  it('hands operations the copying archive and cursor() the plain one', () => {
    const { host, value } = hostOf(null);
    const owner = new TestOwner(value);
    const archive = model();
    expect(owner.open(opened(archive, { shown: true }))).toEqual({ shown: true });
    expect(owner.kind).toBe('model-source');
    expect(owner.cursor()).toBe(archive);
    expect(owner.execute((source) => source.pull()).buffer.byteLength).toBe(2);
    expect(owner.resourceUsage()).toBeUndefined();
    expect(() => owner.toMarkdown()).toThrow('Markdown conversion is unsupported for this source');
    expect(host.run).not.toHaveBeenCalled();
  });

  it('closes what it does not adopt', () => {
    const owner = new TestOwner(hostOf(null).value);
    const bad = opened(model(), { bad: true });
    expect(() => owner.open(bad)).toThrow('bad view default');
    const late = opened(model());
    expect(() => owner.open(late, true)).toThrow('Thing source open was superseded');
    const first = opened(model());
    owner.open(first);
    const second = opened(model());
    expect(() => owner.open(second)).toThrow('Thing source open was superseded');
    for (const rejected of [bad, late, second]) expect(rejected.close).toHaveBeenCalledTimes(1);
    expect(first.close).not.toHaveBeenCalled();
  });

  it('closes a source whose archive traps, in an optional method too', () => {
    const owner = new TestOwner(hostOf(null).value);
    const source = opened(model({
      to_markdown() { throw new WebAssembly.RuntimeError('unreachable'); },
    }));
    owner.open(source);
    expect(() => owner.toMarkdown()).toThrow('unreachable');
    expect(source.close).toHaveBeenCalledTimes(1);
    expect(owner.cursor()).toBeNull();
  });
});
