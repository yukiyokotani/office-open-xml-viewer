import { afterEach, describe, expect, it, vi } from 'vitest';

vi.mock('./route-sentinels.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('./route-sentinels.js')>()),
  loadNativeRouteSentinels: vi.fn(async () => []),
  sentinelsWork: vi.fn(() => true),
}));

import { probeFontFamilyPresence } from './family-presence';
import { loadNativeRouteSentinels } from './route-sentinels.js';

/** A document whose canvases report one font box for every family the
 * document has installed and a sentinel-dependent box for every other. */
function fakeDocument(installed: readonly string[]) {
  const fonts = {} as FontFaceSet;
  const created: unknown[] = [];
  const doc = {
    fonts,
    createElement: (tag: string) => {
      expect(tag).toBe('canvas');
      const context = {
        font: '',
        measureText() {
          const present = installed.some((family) => context.font.includes(family));
          const sentinelB = context.font.includes('sentinel_b');
          const ascent = present ? 900 : sentinelB ? 700 : 800;
          return { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: 200 };
        },
      };
      created.push(context);
      return { getContext: () => context };
    },
  } as unknown as Document;
  return { doc, fonts, created };
}

describe('probeFontFamilyPresence', () => {
  afterEach(() => vi.mocked(loadNativeRouteSentinels).mockClear());

  it('probes a foreign font set with a canvas of the document that owns it', async () => {
    const foreign = fakeDocument(['Present Face']);
    const result = await probeFontFamilyPresence(['Present Face', 'Absent Face'], foreign.fonts, foreign.doc);
    expect(foreign.created).toHaveLength(1);
    expect([...result.checked].sort()).toEqual(['absent face', 'present face']);
    expect([...result.installed]).toEqual(['present face']);
  });

  it('leaves a foreign set unjudged when its document is not given', async () => {
    const foreign = fakeDocument(['Present Face']);
    const result = await probeFontFamilyPresence(['Present Face'], foreign.fonts);
    expect(result.checked.size).toBe(0);
    expect(result.installed.size).toBe(0);
    expect(foreign.created).toHaveLength(0);
    expect(loadNativeRouteSentinels).not.toHaveBeenCalled();
  });

  it('refuses a document that does not own the set', async () => {
    const foreign = fakeDocument(['Present Face']);
    const result = await probeFontFamilyPresence(['Present Face'], {} as FontFaceSet, foreign.doc);
    expect(result.checked.size).toBe(0);
    expect(foreign.created).toHaveLength(0);
  });
});
