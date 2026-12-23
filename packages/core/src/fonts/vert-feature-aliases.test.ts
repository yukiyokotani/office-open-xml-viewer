import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { fillTextAtReference } from '../text/reference-advances.js';
import { sentinelFontBytes, SENTINELS } from './route-sentinels.js';
import {
  bindVertAliasSession,
  enterVertFeatureScope,
  exitVertFeatureScope,
  vertAliasSessionOf,
  vertFeatureScopedFont,
} from './vert-alias-binding.js';
import { createVertAliasSession, fontHasVertFeature } from './vert-feature-aliases.js';

class FakeFontFace {
  status: FontFaceLoadStatus = 'unloaded';
  style: string;
  weight: string;
  stretch = 'normal';
  unicodeRange = 'U+0-10FFFF';
  featureSettings: string;
  constructor(
    public family: string,
    public source: unknown,
    descriptors: FontFaceDescriptors = {},
  ) {
    this.style = descriptors.style ?? 'normal';
    this.weight = descriptors.weight ?? 'normal';
    this.featureSettings = descriptors.featureSettings ?? 'normal';
  }
  load() {
    this.status = this.source === 'broken' ? 'error' : 'loaded';
    return this.status === 'loaded' ? Promise.resolve(this) : Promise.reject(new Error('broken'));
  }
}

class FakeFontSet extends Set<FakeFontFace> {
  reads = 0;
  override [Symbol.iterator]() {
    this.reads += 1;
    return super[Symbol.iterator]();
  }
}

/** End the synchronous unit of work: the next probe reads the set again. */
const nextUnit = () => Promise.resolve();

const asSet = (set: FakeFontSet) => set as unknown as FontFaceSet;
const asFace = (face: FakeFontFace) => face as unknown as FontFace;
const twinsIn = (set: FakeFontSet) => [...set].filter((face) => face.family.startsWith('ooxml-vert-'));
const sentinel = SENTINELS[0];
const font = (vert: boolean): Uint8Array => sentinelFontBytes(
  sentinel.advance, sentinel.ascent, sentinel.descent, sentinel.inkUp, sentinel.inkDown, 'Probe',
  vert ? 1024 : undefined,
);

/** A loaded embedded face in `set`, with the bytes it would be built from. */
function embedded(set: FakeFontSet, family: string, descriptors: FontFaceDescriptors = {}): FakeFontFace {
  const face = new FakeFontFace(family, new ArrayBuffer(4), descriptors);
  face.status = 'loaded';
  set.add(face);
  return face;
}

describe('fontHasVertFeature', () => {
  it('reads the GSUB feature list of an sfnt', () => {
    expect(fontHasVertFeature(font(true))).toBe(true);
    expect(fontHasVertFeature(font(false))).toBe(false);
  });

  it('declines data that is not a single well-formed sfnt', () => {
    const bytes = font(true);
    expect(fontHasVertFeature(new Uint8Array(0))).toBe(false);
    expect(fontHasVertFeature(bytes.subarray(0, 40))).toBe(false);
    const collection = bytes.slice();
    collection.set([0x74, 0x74, 0x63, 0x66]); // 'ttcf'
    expect(fontHasVertFeature(collection)).toBe(false);
    // A view into a larger buffer is read from its own offset.
    const padded = new Uint8Array(bytes.length + 8);
    padded.set(bytes, 8);
    expect(fontHasVertFeature(padded.subarray(8))).toBe(true);
  });
});

describe('vert alias session', () => {
  beforeEach(() => vi.stubGlobal('FontFace', FakeFontFace));
  afterEach(() => vi.unstubAllGlobals());

  it('registers an off and an on twin per face with a vert feature, under private families', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const regular = embedded(set, 'Doc Mincho', { weight: 'normal' });
    const bold = embedded(set, 'Doc Mincho', { weight: 'bold' });
    session.add(asFace(regular), font(true), { weight: 'normal', style: 'normal' });
    session.add(asFace(bold), font(true), { weight: 'bold', style: 'normal' });
    // The same registration reported twice adds nothing.
    session.add(asFace(bold), font(true), { weight: 'bold', style: 'normal' });
    await session.ready([asFace(regular), asFace(bold)]);

    const twins = twinsIn(set);
    const [off, on] = [twins[0]!.family, twins[1]!.family];
    expect(twins.map((face) => [face.family, face.weight, face.featureSettings])).toEqual([
      [off, 'normal', 'normal'], [on, 'normal', '"vert" 1'],
      [off, 'bold', 'normal'], [on, 'bold', '"vert" 1'],
    ]);
    expect(off).not.toBe(on);
    expect(session.probeFonts('bold 16px "Doc Mincho", "Host Mincho", serif')).toMatchObject({
      off: `bold 16px "${off}", "Doc Mincho", "Host Mincho", serif`,
      on: `bold 16px "${on}", "Doc Mincho", "Host Mincho", serif`,
    });
    expect(session.paintFont('16px "Doc Mincho"')).toBe(`16px "${on}", "Doc Mincho"`);
    expect(session.probeFonts('16px "Host Mincho", serif')).toBeNull();
    expect(session.paintFont('16px "Host Mincho", serif')).toBe('16px "Host Mincho", serif');
  });

  it('registers nothing for a face without a vert feature', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const plain = embedded(set, 'Plain');
    session.add(asFace(plain), font(false), {});
    await session.ready([asFace(plain)]);
    expect(twinsIn(set)).toHaveLength(0);
    expect(session.probeFonts('16px Plain')).toBeNull();
  });

  it('gives every session its own families, untouched by another session', async () => {
    const set = new FakeFontSet();
    const face = embedded(set, 'Shared');
    const first = createVertAliasSession(asSet(set));
    const second = createVertAliasSession(asSet(set));
    first.add(asFace(face), font(true), {});
    second.add(asFace(face), font(true), {});
    await Promise.all([first.ready([asFace(face)]), second.ready([asFace(face)])]);
    const firstFont = first.paintFont('16px Shared');
    const secondFont = second.paintFont('16px Shared');
    expect(firstFont).not.toBe(secondFont);
    expect(twinsIn(set)).toHaveLength(4);

    // Another document's face under the authored name does not unselect it.
    embedded(set, 'Shared', { weight: 'bold' });
    await nextUnit();
    first.refresh();
    expect(first.paintFont('16px Shared')).toBe(firstFont);

    second.release();
    await nextUnit();
    expect(twinsIn(set)).toHaveLength(2);
    first.refresh();
    expect(first.paintFont('16px Shared')).toBe(firstFont);
    expect(second.paintFont('16px Shared')).toBe('16px Shared');
    expect(second.probeFonts('16px Shared')).toBeNull();
  });

  it('stops using a private family that holds a face it did not register', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const doc = embedded(set, 'Doc');
    session.add(asFace(doc), font(true), {});
    await session.ready([asFace(doc)]);
    const on = twinsIn(set)[1]!;
    expect(session.probeFonts('16px Doc')).not.toBeNull();

    // A loaded page face under the private name reports no event.
    const intruder = embedded(set, on.family, { weight: 'bold' });
    await nextUnit();
    expect(session.probeFonts('16px Doc')).toBeNull();
    // Paint reads the set when the session is bound to its surface.
    const surface = {};
    bindVertAliasSession(surface, session)();
    expect(session.paintFont('16px Doc')).toBe('16px Doc');
    set.delete(intruder);
    await nextUnit();
    expect(session.probeFonts('16px Doc')).not.toBeNull();

    // A twin that left the set, or was renamed, is noticed the same way.
    set.delete(on);
    await nextUnit();
    expect(session.probeFonts('16px Doc')).toBeNull();
    set.add(on);
    await nextUnit();
    on.family = 'Renamed';
    await nextUnit();
    expect(session.probeFonts('16px Doc')).toBeNull();
  });

  it('keeps probe results only while the set holds the same faces', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const doc = embedded(set, 'Doc');
    session.add(asFace(doc), font(true), {});
    await session.ready([asFace(doc)]);
    const results = session.probeFonts('16px Doc')!.results;
    results.set('probe', true);
    expect(session.probeFonts('16px Doc')!.results.get('probe')).toBe(true);
    // A loaded face reports no event when it is added; any one is seen (a
    // family ahead of this one in a shorthand may now paint the text).
    const unrelated = embedded(set, 'Other');
    await nextUnit();
    expect(session.probeFonts('16px Doc')!.results.size).toBe(0);
    results.set('probe', true);
    // A loaded face under the authored name reports no event; it is seen.
    const foreign = embedded(set, 'doc', { weight: 'bold' });
    await nextUnit();
    expect(session.probeFonts('16px Doc')!.results.size).toBe(0);
    results.set('probe', false);
    foreign.weight = '900';
    await nextUnit();
    expect(session.probeFonts('16px Doc')!.results.size).toBe(0);
    results.set('probe', false);
    set.delete(foreign);
    await nextUnit();
    expect(session.probeFonts('16px Doc')!.results.size).toBe(0);
    set.delete(unrelated);
    await nextUnit();
    session.release();
    expect(results.size).toBe(0);
  });

  it('reads the set once per synchronous unit of work, however many glyphs are probed', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const doc = embedded(set, 'Doc');
    session.add(asFace(doc), font(true), {});
    await session.ready([asFace(doc)]);
    for (let face = 0; face < 512; face += 1) embedded(set, `Unrelated ${face}`);
    await nextUnit();
    set.reads = 0;
    for (let glyph = 0; glyph < 4000; glyph += 1) {
      expect(session.probeFonts('16px Doc')).not.toBeNull();
      session.paintFont('16px Doc');
    }
    expect(set.reads).toBe(1);
    // The next unit reads again, and so does a paint that binds the session.
    await nextUnit();
    session.probeFonts('16px Doc');
    expect(set.reads).toBe(2);
    bindVertAliasSession({}, session)();
    expect(set.reads).toBe(3);
  });

  it('does not use a family whose twin failed to load', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const doc = embedded(set, 'Doc');
    session.add(asFace(doc), font(true), {});
    twinsIn(set)[1]!.source = 'broken';
    await session.ready([asFace(doc)]);
    expect(twinsIn(set)).toHaveLength(0);
    expect(session.probeFonts('16px Doc')).toBeNull();
  });

  it('removes the twins of an embedded face that did not load', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const kept = embedded(set, 'Kept');
    const failed = embedded(set, 'Failed');
    session.add(asFace(kept), font(true), {});
    session.add(asFace(failed), font(true), {});
    await session.ready([asFace(kept)]);
    expect(twinsIn(set)).toHaveLength(2);
    expect(session.probeFonts('16px Kept')).not.toBeNull();
    expect(session.probeFonts('16px Failed')).toBeNull();
  });

  it('deletes every face and selects nothing after release', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const face = embedded(set, 'Doc');
    session.add(asFace(face), font(true), {});
    await session.ready([asFace(face)]);
    session.release();
    session.release();
    expect([...set]).toEqual([face]);
    expect(session.paintFont('16px Doc')).toBe('16px Doc');
    // A registration that completes after release adds nothing.
    const late = embedded(set, 'Late');
    await nextUnit();
    session.add(asFace(late), font(true), {});
    await session.ready([asFace(late)]);
    expect(twinsIn(set)).toHaveLength(0);
  });

  it('binds a session to a canvas and restores the previous binding', async () => {
    const set = new FakeFontSet();
    const outer = createVertAliasSession(asSet(set));
    const inner = createVertAliasSession(asSet(set));
    const canvas = {};
    expect(vertAliasSessionOf(canvas)).toBeUndefined();
    const unbindOuter = bindVertAliasSession(canvas, outer);
    const unbindInner = bindVertAliasSession(canvas, inner);
    expect(vertAliasSessionOf(canvas)).toBe(inner);
    unbindInner();
    expect(vertAliasSessionOf(canvas)).toBe(outer);
    unbindOuter();
    expect(vertAliasSessionOf(canvas)).toBeUndefined();
  });

  it('keeps the on twin when retained paint draws at the reference em inside the scope', async () => {
    const set = new FakeFontSet();
    const session = createVertAliasSession(asSet(set));
    const doc = embedded(set, 'Doc');
    session.add(asFace(doc), font(true), {});
    await session.ready([asFace(doc)]);
    const on = twinsIn(set)[1]!.family;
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
    expect(vertFeatureScopedFont(ctx, '8px Doc')).toBe('8px Doc');
    fillTextAtReference(ctx as never, reference, '「', 0, 0);
    const outer = enterVertFeatureScope(ctx, session);
    fillTextAtReference(ctx as never, reference, '「', 0, 0);
    exitVertFeatureScope(ctx, outer);
    expect(vertFeatureScopedFont(ctx, '8px Doc')).toBe('8px Doc');
    expect(fonts).toEqual(['64px Doc', `64px "${on}", Doc`]);
  });
});
