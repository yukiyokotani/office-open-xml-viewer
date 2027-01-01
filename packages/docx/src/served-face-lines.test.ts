import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { LoadedFontSources } from '@silurus/ooxml-core/internal/font-sources';

// Route sentinels need a real engine; the probe wait is what is tested here.
vi.mock('@silurus/ooxml-core', async (original) => ({
  ...await original<typeof import('@silurus/ooxml-core')>(),
  loadNativeRouteSentinels: async () => [],
}));

const { appRegisteredFaces, prepareServedFaceLines, servedFaceLineRequests, SERVED_FACE_PROBE_TIMEOUT_MS } = await import('./served-face-lines.js');
const { releaseFontFaces } = await import('@silurus/ooxml-core');

const G = globalThis as { FontFace?: unknown };
const ORIGINAL = G.FontFace;

/** A FontFace whose load never settles (a stalled second request). */
class StalledFontFace {
  status = 'unloaded';
  constructor(public family: string, public source: unknown) {}
  load(): Promise<this> { return new Promise(() => undefined); }
}

function fakeSet() {
  const faces: StalledFontFace[] = [];
  return {
    faces,
    set: {
      add: (face: StalledFontFace) => { faces.push(face); },
      delete: (face: StalledFontFace) => { const at = faces.indexOf(face); if (at >= 0) faces.splice(at, 1); return at >= 0; },
      [Symbol.iterator]: () => faces[Symbol.iterator](),
    } as unknown as FontFaceSet,
  };
}

const sources = {
  faces: [{
    family: 'Unreadable', weight: '400', style: 'normal', stretch: 'normal', unicodeRange: 'U+0-10FFFF',
    sourceIndex: 0, face: {} as FontFace, probeSource: new ArrayBuffer(8),
  }],
  substitutions: new Map(),
  regularAliases: new Map(),
  families: new Map([['unreadable', 'ooxml-font-source-test-0']]),
} as unknown as LoadedFontSources;

beforeEach(() => { G.FontFace = StalledFontFace; });
afterEach(() => { G.FontFace = ORIGINAL; vi.useRealTimers(); });

describe('served-face probe waits', () => {
  it('end when the document aborts, releasing the probe registration', async () => {
    const { faces, set } = fakeSet();
    const controller = new AbortController();
    const pending = prepareServedFaceLines(sources, set, [], [], controller.signal);
    await Promise.resolve();
    await Promise.resolve();
    expect(faces).toHaveLength(1);
    controller.abort();
    const prepared = await pending;
    expect(prepared.faces).toEqual([]);
    expect(prepared.faceLines.size).toBe(0);
    expect(faces).toHaveLength(0);
  });

  it('end at the probe ceiling when a load never settles', async () => {
    vi.useFakeTimers();
    const { faces, set } = fakeSet();
    const pending = prepareServedFaceLines(sources, set, [], []);
    await vi.advanceTimersByTimeAsync(SERVED_FACE_PROBE_TIMEOUT_MS);
    const prepared = await pending;
    expect(prepared.faces).toEqual([]);
    expect(faces).toHaveLength(0);
  });
});

/** A FontFace that loads at once (the bytes are already in memory). */
class LoadingFontFace {
  status = 'unloaded';
  constructor(public family: string, public source: unknown, public descriptors: FontFaceDescriptors) {}
  load(): Promise<this> { this.status = 'loaded'; return Promise.resolve(this); }
}

function servedSources(buffer: ArrayBuffer): LoadedFontSources {
  const face = (weight: string, unicodeRange: string) => ({
    family: 'Sliced', weight, style: 'normal', stretch: 'normal', unicodeRange,
    sourceIndex: 0, face: {} as FontFace, probeSource: buffer,
  });
  return {
    // Two declarations of one file with equal descriptors, and the same file
    // declared bold (a variable font served for two weights).
    faces: [face('400', 'U+0-FF'), face('400', 'U+100-24F'), face('700', 'U+0-FF')],
    substitutions: new Map(),
    regularAliases: new Map(),
    families: new Map([['sliced', 'ooxml-font-source-test-1']]),
  } as unknown as LoadedFontSources;
}

const LINES = { '400:normal': { ascentRatio: 0.8, descentRatio: 0.2, lineGapRatio: 0.3 } };

describe('served-face probe registrations', () => {
  it('register one probe per source and descriptors, shared by the documents of a realm', async () => {
    G.FontFace = LoadingFontFace;
    const { faces, set } = fakeSet();
    const buffer = new ArrayBuffer(8);
    const measured = [0, 1, 2].map((index) => ({ index, lines: LINES }));
    const first = await prepareServedFaceLines(servedSources(buffer), set, [], measured);
    const second = await prepareServedFaceLines(servedSources(buffer), set, [], measured);
    // Regular and bold of the one file: two probes for six snapshot faces.
    expect(faces).toHaveLength(2);
    expect(new Set((faces as unknown as LoadingFontFace[]).map((face) => face.descriptors.weight))).toEqual(new Set(['400', '700']));
    for (const prepared of [first, second]) {
      expect(prepared.faceLines.get(0)?.ownershipFamily).toBe(prepared.faceLines.get(1)?.ownershipFamily);
      expect(prepared.faceLines.get(0)?.ownershipFamily).not.toBe(prepared.faceLines.get(2)?.ownershipFamily);
      expect(prepared.faceLines.get(2)?.lines).toEqual(LINES);
    }
    expect(second.faceLines.get(2)?.ownershipFamily).toBe(first.faceLines.get(2)?.ownershipFamily);
    // Releasing one document keeps the other's probes; the last release
    // removes them.
    releaseFontFaces(first.faces);
    expect(faces).toHaveLength(2);
    releaseFontFaces(second.faces);
    expect(faces).toHaveLength(0);
  });

  it('register the layout realm probes while the DOM realm measures', async () => {
    G.FontFace = LoadingFontFace;
    const { faces, set } = fakeSet();
    let answer: (measurements: { index: number; lines: typeof LINES }[]) => void = () => undefined;
    const measured = new Promise<{ index: number; lines: typeof LINES }[]>((resolve) => { answer = resolve; });
    const pending = prepareServedFaceLines(servedSources(new ArrayBuffer(8)), set, [], measured);
    for (let turn = 0; turn < 5; turn++) await Promise.resolve();
    expect(faces).toHaveLength(2);
    answer([0, 1, 2].map((index) => ({ index, lines: LINES })));
    const prepared = await pending;
    expect([...prepared.faceLines.keys()]).toEqual([0, 1, 2]);
    releaseFontFaces(prepared.faces);
    expect(faces).toHaveLength(0);
  });
});

describe('subsets of a shared-metric style', () => {
  function slicedSources(): LoadedFontSources {
    const face = (family: string, weight: string, unicodeRange: string, shared: boolean, sourceIndex = 0) => ({
      family, weight, style: 'normal', stretch: 'normal', unicodeRange,
      sourceIndex, face: {} as FontFace, probeSource: new ArrayBuffer(8),
      ...(shared ? { sharedSubsetMetrics: true } : {}),
    });
    return {
      faces: [
        face('Sliced', '400', 'U+4E00-9FFF', true),
        face('Sliced', '400', 'U+0-FF', true),
        face('Sliced', '400', 'U+3000-30FF', true),
        face('Sliced', '700', 'U+0-FF', true),
        // A source without the guarantee: per face.
        face('Plain', '400', 'U+0-FF', false),
        // A style none of whose loaded subsets holds U+0020: per face.
        face('Kanji Only', '400', 'U+4E00-9FFF', true),
        face('Kanji Only', '400', 'U+3000-30FF', true),
        // One served family from two sources (the private family holds both):
        // per face.
        face('Two Sources', '400', 'U+0-FF', true, 0),
        face('Two Sources', '400', 'U+4E00-9FFF', true, 1),
      ],
      substitutions: new Map(),
      regularAliases: new Map(),
      families: new Map([['sliced', 'ooxml-font-source-test-2'], ['plain', 'ooxml-font-source-test-4'],
        ['kanji only', 'ooxml-font-source-test-3'], ['two sources', 'ooxml-font-source-test-5']]),
    } as unknown as LoadedFontSources;
  }

  it('are measured once, through the subset holding U+0020, and judged on the painting family', async () => {
    const sources = slicedSources();
    const requests = servedFaceLineRequests(sources);
    expect(requests.map((request) => [request.index, request.members])).toEqual([
      [1, [0, 1, 2]], [3, [3]], [4, undefined], [5, undefined], [6, undefined], [7, undefined], [8, undefined],
    ]);
    G.FontFace = LoadingFontFace;
    const { faces, set } = fakeSet();
    const measured = requests.map((request) => ({ index: request.index, lines: LINES }));
    const prepared = await prepareServedFaceLines(sources, set, [], measured);
    // The layout realm registers probes only for faces judged on their own.
    expect(faces).toHaveLength(5);
    for (const index of [0, 1, 2]) {
      expect(prepared.faceLines.get(index)).toEqual({ ownershipFamily: 'ooxml-font-source-test-2', lines: LINES });
    }
    expect(prepared.faceLines.get(3)?.ownershipFamily).toBe('ooxml-font-source-test-2');
    for (const index of [4, 5, 6, 7, 8]) expect(prepared.faceLines.get(index)?.ownershipFamily).toMatch(/^__ooxml_served_face_/);
    releaseFontFaces(prepared.faces);
    expect(faces).toHaveLength(0);
  });
});

/** A page whose struts are 1.3 em high, or 0 while its body is hidden. With
 * `units` (ascent, descent and gap of a 2048-unit face) it rounds each to
 * whole pixels, as Chromium does. */
function stubDocument(set: FontFaceSet, units?: readonly [number, number, number]) {
  const page = { hidden: false, reads: 0 };
  const px = (css: string) => Number(/(\d+(?:\.\d+)?)px/.exec(css)?.[1] ?? 0);
  const context = {
    font: '',
    measureText() {
      if (units) {
        const [ascent, descent] = units.map((unit) => Math.round(unit / 2048 * px(this.font)));
        return { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } as TextMetrics;
      }
      const scale = px(this.font) / 1000;
      return { fontBoundingBoxAscent: 800 * scale, fontBoundingBoxDescent: 200 * scale } as TextMetrics;
    },
  };
  vi.stubGlobal('document', {
    fonts: set,
    body: { append() {} },
    defaultView: { getComputedStyle: (strut: { style: { cssText: string } }) => ({ fontFamily: /px ("[^"]*")/.exec(strut.style.cssText)?.[1] ?? '' }) },
    createElement: (tag: string) => tag === 'canvas' ? { getContext: () => context }
      : tag === 'div' ? { style: { cssText: '' }, attachShadow: () => ({ append() {} }), remove() {} }
      : { style: { cssText: '' }, append() {}, get offsetHeight() { page.reads++; const em = px(this.style.cssText);
          return page.hidden ? 0 : units ? units.reduce((sum, unit) => sum + Math.round(unit / 2048 * em), 0) : Math.round(1.3 * em); } },
  });
  return page;
}

describe('served-face probe measurements', () => {
  it('are taken per document, so no page state answers for a later document', async () => {
    G.FontFace = LoadingFontFace;
    const { set } = fakeSet();
    const page = stubDocument(set);
    page.hidden = true;
    try {
      const buffer = new ArrayBuffer(8);
      const sources = {
        faces: [{ family: 'Probed', weight: '400', style: 'normal', stretch: 'normal', unicodeRange: 'U+0-FF', sourceIndex: 0, face: {} as FontFace, probeSource: buffer }],
        substitutions: new Map(), regularAliases: new Map(), families: new Map([['probed', 'ooxml-font-source-test-6']]),
      } as unknown as LoadedFontSources;
      const first = await prepareServedFaceLines(sources, set, []);
      expect(first.faceLines.get(0)?.lines['400:normal']).toBeNull();
      page.hidden = false;
      // The first document still holds the shared probe.
      const second = await prepareServedFaceLines(sources, set, []);
      expect(second.faceLines.get(0)?.lines['400:normal']?.lineGapRatio).toBeCloseTo(0.3, 2);
      page.hidden = true;
      const third = await prepareServedFaceLines(sources, set, []);
      expect(third.faceLines.get(0)?.lines['400:normal']).toBeNull();
      for (const prepared of [first, second, third]) releaseFontFaces(prepared.faces);
    } finally {
      vi.unstubAllGlobals();
    }
  });
});

describe('application-registered families', () => {
  const face = (unicodeRange: string, over: Partial<FontFace> = {}) =>
    ({ family: '"App JP"', weight: '400', style: 'normal', status: 'loaded', unicodeRange, ...over }) as FontFace;
  const set = (...faces: FontFace[]) => new Set(faces) as unknown as FontFaceSet;
  const tuples = (...faces: FontFace[]) => appRegisteredFaces(set(...faces), ['App JP'])
    .map(({ face: chosen, weight, style }) => [chosen.unicodeRange, weight, style]);
  const latin = () => face('U+0-FF');
  const kana = () => face('U+3040-30FF');

  it('are measured through the subset that holds U+0020, in any registration order', () => {
    expect(tuples(latin(), kana())).toEqual([['U+0-FF', 400, 'normal']]);
    expect(tuples(kana(), latin())).toEqual([['U+0-FF', 400, 'normal']]);
  });

  it('are measured once per exact weight and style', () => {
    expect(tuples(kana(), face('U+0-7F', { weight: 'bold' }), latin(), face('U+0-7E', { style: 'italic' }))).toEqual([
      ['U+0-FF', 400, 'normal'], ['U+0-7F', 700, 'normal'], ['U+0-7E', 400, 'italic'],
    ]);
    expect(tuples(face('U+0-FF', { weight: '100 900' }))).toEqual([['U+0-FF', 400, 'normal'], ['U+0-FF', 700, 'normal']]);
  });

  it('are read only where the document names them, and once per page', () => {
    const other = { family: 'Unused', get unicodeRange(): string { throw new Error('read'); } } as FontFace;
    const faces = [latin(), kana()];
    const [first] = appRegisteredFaces(set(other, ...faces), ['App JP']);
    const [second] = appRegisteredFaces(set(other, ...faces), ['App JP']);
    expect(second!.record).toBe(first!.record);
    // A subset the page adds later belongs to the family.
    const [third] = appRegisteredFaces(set(...faces, face('U+4E00-9FFF')), ['App JP']);
    expect(third!.record.ranges).toEqual([[0, 0xff], [0x3040, 0x30ff], [0x4e00, 0x9fff]]);
  });

  it('are read again when the page replaces a later face of the family', () => {
    const [space, letters] = [latin(), kana()];
    const [first] = appRegisteredFaces(set(space, letters), ['App JP']);
    const [second] = appRegisteredFaces(set(space, kana()), ['App JP']);
    expect(second!.record).not.toBe(first!.record);
  });

  it('are read again when the page rewrites a metric of a loaded face', () => {
    const faces = [latin(), kana()];
    const record = () => appRegisteredFaces(set(...faces), ['App JP'])[0]!.record;
    let known = record();
    for (const metric of ['ascentOverride', 'descentOverride', 'lineGapOverride', 'sizeAdjust']) {
      Object.assign(faces[0]!, { [metric]: '130%' });
      const next = record();
      expect(next, metric).not.toBe(known);
      expect(record(), metric).toBe(next);
      known = next;
    }
  });

  it('keep a line for the later documents only once it was measured', async () => {
    const faces = set(latin(), kana());
    const page = stubDocument(faces);
    const line = async () => (await prepareServedFaceLines(undefined, faces, ['App JP'])).familyLines.get('app jp')?.lines['400:normal'];
    try {
      page.hidden = true;
      expect(await line()).toBeNull();
      page.hidden = false;
      expect((await line())?.lineGapRatio).toBeCloseTo(0.3, 2);
      const { reads } = page;
      page.hidden = true;
      expect((await line())?.lineGapRatio).toBeCloseTo(0.3, 2);
      expect(page.reads).toBe(reads);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('take the design units of a 2048-unit face unrounded', async () => {
    const faces = set(latin());
    stubDocument(faces, [1825, 443, 87]);
    try {
      const line = (await prepareServedFaceLines(undefined, faces, ['App JP'])).familyLines.get('app jp')?.lines['400:normal'];
      expect([line!.ascentRatio, line!.descentRatio, line!.lineGapRatio].map((ratio) => ratio * 2048)).toEqual([1825, 443, 87]);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('keep the Canvas box where the subset with U+0020 is absent or not loaded', () => {
    expect(tuples(kana())).toEqual([]);
    expect(tuples(kana(), face('U+0-FF', { status: 'unloaded' }))).toEqual([]);
    expect(tuples(latin(), face('U+0-FF', { status: 'loading' }))).toEqual([]);
    // Another weight's subset does not stand in for it.
    expect(tuples(latin(), face('U+3040-30FF', { weight: '700' }))).toEqual([['U+0-FF', 400, 'normal']]);
  });
});
