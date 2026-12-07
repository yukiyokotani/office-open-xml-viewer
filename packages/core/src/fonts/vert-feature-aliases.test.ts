import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { releaseFaces, retainFace } from './font-registry.js';
import { fillTextAtReference } from '../text/reference-advances.js';
import {
  enterVertFeatureScope,
  exitVertFeatureScope,
  prepareVertFeatureAliases,
  recordVertAliasSource,
  vertFeatureFont,
  vertFeatureScopedFont,
} from './vert-feature-aliases.js';

class FakeFontFace {
  status: FontFaceLoadStatus;
  constructor(
    public family: string,
    public source: unknown,
    public descriptors: FontFaceDescriptors = {},
  ) {
    this.status = typeof source === 'string' ? 'unloaded' : 'loaded';
  }
  load() { return Promise.resolve(this); }
}

class FakeFontSet extends Set<FakeFontFace> {
  readonly listeners = new Map<string, () => void>();
  addEventListener(name: string, listener: () => void) { this.listeners.set(name, listener); }
  removeEventListener(name: string) { this.listeners.delete(name); }
}

const asSet = (set: FakeFontSet) => set as unknown as FontFaceSet;
const asFace = (face: FakeFontFace) => face as unknown as FontFace;
const aliasesIn = (set: FakeFontSet) => [...set].filter((face) => face.family.startsWith('ooxml-vert-'));
let serial = 0;

/** An embedded face registered through the shared registry, its bytes kept. */
function embedded(set: FakeFontSet, family: string, descriptors: FontFaceDescriptors = {}): FakeFontFace {
  const { face } = retainFace(`test:${++serial}`, asSet(set), () => {
    const created = new FakeFontFace(family, new ArrayBuffer(4), descriptors);
    set.add(created);
    return asFace(created);
  });
  recordVertAliasSource(face, () => new ArrayBuffer(4), descriptors);
  return face as unknown as FakeFontFace;
}

describe('vert feature aliases', () => {
  beforeEach(() => vi.stubGlobal('FontFace', FakeFontFace));
  afterEach(() => vi.unstubAllGlobals());

  it('puts one private alias family before an exactly aliased family, face by face', async () => {
    const set = new FakeFontSet();
    const regular = embedded(set, 'Doc Mincho', { weight: 'normal' });
    const bold = embedded(set, 'Doc Mincho', { weight: 'bold' });
    const handle = await prepareVertFeatureAliases(asSet(set), [asFace(regular), asFace(bold)]);

    const [alias] = aliasesIn(set);
    expect(vertFeatureFont('bold 16px "Doc Mincho", "Host Mincho", serif', asSet(set)))
      .toBe(`bold 16px "${alias!.family}", "Doc Mincho", "Host Mincho", serif`);
    expect(vertFeatureFont('16px "Host Mincho", serif', asSet(set))).toBe('16px "Host Mincho", serif');
    expect(aliasesIn(set).map((face) => [face.family, face.descriptors.weight, face.descriptors.featureSettings]))
      .toEqual([[alias!.family, 'normal', '"vert" 1'], [alias!.family, 'bold', '"vert" 1']]);

    handle.release();
    expect(aliasesIn(set)).toHaveLength(0);
    expect(vertFeatureFont('16px "Doc Mincho"', asSet(set))).toBe('16px "Doc Mincho"');
    releaseFaces([asFace(regular), asFace(bold)]);
  });

  it('leaves a family alone unless the alias reproduces every face of it', async () => {
    const set = new FakeFontSet();
    const mixed = embedded(set, 'Mixed');
    set.add(new FakeFontFace('Mixed', new ArrayBuffer(4), { weight: 'bold' }));
    const partial = embedded(set, 'Partial');
    // A face of the family the vertical document does not hold, or one still
    // loading, has no alias, so its family keeps the original matching.
    set.add(new FakeFontFace('Partial', 'url(https://fonts.test/bold.woff2)', { weight: 'bold' }));
    const handle = await prepareVertFeatureAliases(asSet(set), [asFace(mixed), asFace(partial)]);
    expect(vertFeatureFont('16px Mixed', asSet(set))).toBe('16px Mixed');
    expect(vertFeatureFont('16px Partial', asSet(set))).toBe('16px Partial');
    handle.release();
    releaseFaces([asFace(mixed), asFace(partial)]);
  });

  it('allocates names no face uses, and drops a family whose alias name a host face takes', async () => {
    const set = new FakeFontSet();
    const face = embedded(set, 'Doc');
    const handle = await prepareVertFeatureAliases(asSet(set), [asFace(face)]);
    const [alias] = aliasesIn(set);
    expect(vertFeatureFont('16px Doc', asSet(set))).toBe(`16px "${alias!.family}", Doc`);

    set.add(new FakeFontFace(alias!.family, new ArrayBuffer(4), { weight: 'bold' }));
    set.listeners.get('loadingdone')?.();
    expect(vertFeatureFont('16px Doc', asSet(set))).toBe('16px Doc');
    handle.release();
    releaseFaces([asFace(face)]);
  });

  it('removes an alias as soon as its original registration is released', async () => {
    const set = new FakeFontSet();
    const face = embedded(set, 'Doc');
    const first = await prepareVertFeatureAliases(asSet(set), [asFace(face)]);
    const second = await prepareVertFeatureAliases(asSet(set), [asFace(face)]);
    expect(vertFeatureFont('16px Doc', asSet(set))).not.toBe('16px Doc');
    expect(aliasesIn(set)).toHaveLength(1);

    // The last registry holder releases the original while a second document
    // still holds its alias: the alias leaves with it, and a replacement face
    // of the same family (same set size) is not aliased by the stale entry.
    releaseFaces([asFace(face)]);
    expect(aliasesIn(set)).toHaveLength(0);
    set.add(new FakeFontFace('Doc', new ArrayBuffer(4)));
    expect(vertFeatureFont('16px Doc', asSet(set))).toBe('16px Doc');
    first.release();
    second.release();
  });

  it('keeps an alias until the last holder releases it', async () => {
    const set = new FakeFontSet();
    const face = embedded(set, 'Doc');
    const first = await prepareVertFeatureAliases(asSet(set), [asFace(face)]);
    const second = await prepareVertFeatureAliases(asSet(set), [asFace(face)]);
    first.release();
    first.release();
    expect(aliasesIn(set)).toHaveLength(1);
    second.release();
    expect(aliasesIn(set)).toHaveLength(0);
    releaseFaces([asFace(face)]);
  });

  it('applies aliases to a shorthand assigned inside a vert feature scope', async () => {
    const set = new FakeFontSet();
    const face = embedded(set, 'Doc');
    const handle = await prepareVertFeatureAliases(asSet(set), [asFace(face)]);
    const ctx = {};
    expect(vertFeatureScopedFont(ctx, '8px Doc')).toBe('8px Doc');
    const outer = enterVertFeatureScope(ctx, asSet(set));
    expect(vertFeatureScopedFont(ctx, '8px Doc')).toBe(`8px "${aliasesIn(set)[0]!.family}", Doc`);
    exitVertFeatureScope(ctx, outer);
    expect(vertFeatureScopedFont(ctx, '8px Doc')).toBe('8px Doc');
    handle.release();
    releaseFaces([asFace(face)]);
  });

  it('keeps the alias when retained paint draws at the reference em inside the scope', async () => {
    const set = new FakeFontSet();
    const face = embedded(set, 'Doc');
    const handle = await prepareVertFeatureAliases(asSet(set), [asFace(face)]);
    const fonts: string[] = [];
    const ctx = {
      font: '8px Doc',
      letterSpacing: '0px',
      save() {},
      restore() {},
      translate() {},
      scale() {},
      fillText() { fonts.push(this.font); },
    };
    const reference = { font: '64px Doc', scale: 0.125 };
    fillTextAtReference(ctx as never, reference, '「', 0, 0);
    const outer = enterVertFeatureScope(ctx, asSet(set));
    fillTextAtReference(ctx as never, reference, '「', 0, 0);
    exitVertFeatureScope(ctx, outer);
    expect(fonts).toEqual(['64px Doc', `64px "${aliasesIn(set)[0]!.family}", Doc`]);
    handle.release();
    releaseFaces([asFace(face)]);
  });
});
