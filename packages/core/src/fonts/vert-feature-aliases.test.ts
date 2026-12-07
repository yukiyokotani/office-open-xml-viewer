import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createLibraryFontFace, prepareVertFeatureAliases, vertFeatureFont } from './vert-feature-aliases.js';

class FakeFontFace {
  status: FontFaceLoadStatus;
  loaded: Promise<FakeFontFace>;
  private settle!: () => void;
  constructor(
    public family: string,
    public source: unknown,
    public descriptors: FontFaceDescriptors = {},
  ) {
    // Byte sources load at once; a url() source waits for load().
    this.status = typeof source === 'string' ? 'unloaded' : 'loaded';
    this.loaded = new Promise((resolve) => { this.settle = () => resolve(this); });
    if (this.status === 'loaded') this.settle();
  }
  load() {
    if (this.status === 'unloaded') {
      this.status = 'loading';
      void Promise.resolve().then(() => { this.status = 'loaded'; this.settle(); });
    }
    return this.loaded;
  }
}

class FakeFontSet extends Set<FakeFontFace> {
  readonly listeners = new Map<string, () => void>();
  addEventListener(name: string, listener: () => void) { this.listeners.set(name, listener); }
  removeEventListener(name: string) { this.listeners.delete(name); }
}

const asSet = (set: FakeFontSet) => set as unknown as FontFaceSet;
const aliasesIn = (set: FakeFontSet) => [...set].filter((face) => face.family.startsWith('ooxml-vert-feature'));

describe('vert feature aliases', () => {
  beforeEach(() => vi.stubGlobal('FontFace', FakeFontFace));
  afterEach(() => vi.unstubAllGlobals());

  it('puts the alias family before each library family and keeps the rest of the shorthand', async () => {
    const set = new FakeFontSet();
    const bytes = new ArrayBuffer(4);
    const regular = createLibraryFontFace('Doc Mincho', bytes, { weight: 'normal', style: 'normal' });
    const bold = createLibraryFontFace('Doc Mincho', bytes, { weight: 'bold', style: 'normal' });
    set.add(regular as unknown as FakeFontFace).add(bold as unknown as FakeFontFace);
    const handle = await prepareVertFeatureAliases(asSet(set));

    expect(vertFeatureFont('bold 16px "Doc Mincho", "Host Mincho", serif', asSet(set)))
      .toBe('bold 16px "ooxml-vert-feature doc mincho", "Doc Mincho", "Host Mincho", serif');
    expect(vertFeatureFont('16px "Host Mincho", serif', asSet(set))).toBe('16px "Host Mincho", serif');
    // One alias per face, with that face's own weight/style and the feature.
    expect(aliasesIn(set).map((face) => [face.descriptors.weight, face.descriptors.featureSettings]))
      .toEqual([['normal', '"vert" 1'], ['bold', '"vert" 1']]);

    handle.release();
    expect(aliasesIn(set)).toHaveLength(0);
    expect(vertFeatureFont('16px "Doc Mincho"', asSet(set))).toBe('16px "Doc Mincho"');
  });

  it('leaves a family alone when the set also holds a face the library did not build', async () => {
    const set = new FakeFontSet();
    set.add(createLibraryFontFace('Shared', new ArrayBuffer(4), { weight: 'normal' }) as unknown as FakeFontFace);
    set.add(new FakeFontFace('Shared', new ArrayBuffer(4), { weight: 'bold' }));
    await prepareVertFeatureAliases(asSet(set));
    expect(vertFeatureFont('16px Shared', asSet(set))).toBe('16px Shared');
  });

  it('follows loads and deletions of the originals', async () => {
    const set = new FakeFontSet();
    const served = createLibraryFontFace('Served', 'url(https://fonts.test/a.woff2)') as unknown as FakeFontFace;
    set.add(served);
    const handle = await prepareVertFeatureAliases(asSet(set));
    // Not loaded yet: no alias is used in its place.
    expect(vertFeatureFont('16px Served', asSet(set))).toBe('16px Served');

    await served.load();
    set.listeners.get('loadingdone')?.();
    // The original loaded: its alias registers and starts loading.
    expect(vertFeatureFont('16px Served', asSet(set))).toBe('16px Served');
    const [alias] = aliasesIn(set);
    await alias!.loaded;
    set.listeners.get('loadingdone')?.();
    expect(vertFeatureFont('16px Served', asSet(set))).toBe('16px "ooxml-vert-feature served", Served');

    set.delete(served);
    expect(vertFeatureFont('16px Served', asSet(set))).toBe('16px Served');
    expect(aliasesIn(set)).toHaveLength(0);
    handle.release();
  });

  it('keeps aliases until the last holder releases them', async () => {
    const set = new FakeFontSet();
    set.add(createLibraryFontFace('Doc', new ArrayBuffer(4)) as unknown as FakeFontFace);
    const first = await prepareVertFeatureAliases(asSet(set));
    const second = await prepareVertFeatureAliases(asSet(set));
    first.release();
    first.release();
    expect(vertFeatureFont('16px Doc', asSet(set))).toBe('16px "ooxml-vert-feature doc", Doc');
    second.release();
    expect(aliasesIn(set)).toHaveLength(0);
  });
});
