import { afterEach, describe, expect, it, vi } from 'vitest';
import { nativeRouteClusterOwned } from './native-route-line-metrics.js';
import { PROBE_EM, SENTINELS, SENTINEL_UPM } from './route-sentinels.js';

const scale = PROBE_EM / SENTINEL_UPM;

/** A backend whose contexts draw a sentinel by its own geometry and any other
 * font by one fixed box (so a route pair is equal and the control pair differs). */
function installBackend(): { created: () => number } {
  let created = 0;
  class FakeOffscreenCanvas {
    getContext() {
      created += 1;
      const context = {
        font: '10px serif',
        measureText() {
          const sentinel = SENTINELS.find((candidate) => context.font.includes(candidate.family));
          return sentinel
            ? { width: sentinel.advance * scale, actualBoundingBoxLeft: 0, actualBoundingBoxRight: sentinel.advance * scale,
              actualBoundingBoxAscent: sentinel.inkUp * scale, actualBoundingBoxDescent: sentinel.inkDown * scale }
            : { width: 5, actualBoundingBoxLeft: 0, actualBoundingBoxRight: 5, actualBoundingBoxAscent: 1, actualBoundingBoxDescent: 0 };
        },
      };
      return context;
    }
  }
  vi.stubGlobal('OffscreenCanvas', FakeOffscreenCanvas);
  return { created: () => created };
}

describe('the realm ownership probe', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('retries after a creation that found no backend', () => {
    const fonts = ['10px Route', '10px Route'] as const;
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('document', undefined);
    expect(nativeRouteClusterOwned(fonts, 'a')).toBeUndefined();
    const backend = installBackend();
    expect(nativeRouteClusterOwned(fonts, 'a')).toBe(true);
    expect(backend.created()).toBeGreaterThan(0);
  });
});

/** A fresh module (empty realm caches) over a backend recording the font of
 * every measurement; `control` gives the sentinel-only control geometry. */
async function freshRealm(control: (sentinel: (typeof SENTINELS)[number]) => Partial<TextMetrics>) {
  const fonts: string[] = [];
  class RecordingOffscreenCanvas {
    getContext() {
      const context = {
        font: '10px serif',
        measureText() {
          fonts.push(context.font);
          const sentinel = SENTINELS.find((candidate) => context.font.includes(candidate.family));
          return sentinel && !context.font.includes('Route')
            ? control(sentinel)
            : { width: 5, actualBoundingBoxLeft: 0, actualBoundingBoxRight: 5, actualBoundingBoxAscent: 1, actualBoundingBoxDescent: 0 };
        },
      };
      return context;
    }
  }
  vi.stubGlobal('OffscreenCanvas', RecordingOffscreenCanvas);
  vi.resetModules();
  const metrics = await import('./native-route-line-metrics.js');
  const controlMeasurements = () => fonts.filter((font) => !font.includes('Route')).length;
  return { owned: metrics.nativeRouteClusterOwned, controlMeasurements };
}

describe('the realm native line-metric proof (the path of every document)', () => {
  afterEach(() => vi.unstubAllGlobals());
  const sentinelGeometry = (sentinel: (typeof SENTINELS)[number]) => ({
    width: sentinel.advance * scale, actualBoundingBoxLeft: 0, actualBoundingBoxRight: sentinel.advance * scale,
    actualBoundingBoxAscent: sentinel.inkUp * scale, actualBoundingBoxDescent: sentinel.inkDown * scale,
  });

  it('proves the sentinel control of a cluster once, whatever its length or route', async () => {
    const realm = await freshRealm(sentinelGeometry);
    // One grapheme cluster of 17 UTF-16 units, judged on two native routes.
    const cluster = `a${'́'.repeat(16)}`;
    expect(cluster.length).toBe(17);
    expect(realm.owned(['10px Route', '10px Route'], cluster)).toBe(true);
    expect(realm.owned(['10px "Other Route"', '10px "Other Route"'], cluster)).toBe(true);
    // One control pair: the second route reuses the cached control.
    expect(realm.controlMeasurements()).toBe(2);
  });

  it('judges a cluster whose control readings are not finite by its route geometry', async () => {
    const realm = await freshRealm(() => ({
      width: Number.NaN, actualBoundingBoxLeft: 0, actualBoundingBoxRight: Number.NaN,
      actualBoundingBoxAscent: 1, actualBoundingBoxDescent: 0,
    }));
    // Unequal (non-finite) control geometry passes the control, as it always
    // has; the finite, equal route geometry then owns the cluster.
    expect(realm.owned(['10px Route', '10px Route'], 'b')).toBe(true);
  });
});

describe('the Far East class of an installed family', () => {
  afterEach(() => vi.unstubAllGlobals());

  /** A realm with families that draw only the listed characters; every other
   * character falls to the sentinel of the font string. */
  async function judge(drawn: Readonly<Record<string, string>>) {
    vi.stubGlobal('OffscreenCanvas', class {
      getContext() {
        const context = {
          font: '10px serif',
          measureText(text: string) {
            const family = Object.keys(drawn).find((name) => context.font.includes(name));
            const sentinel = SENTINELS.find((candidate) => context.font.includes(candidate.family));
            return sentinel && !(family && drawn[family]!.includes(text))
              ? { width: sentinel.advance * scale, actualBoundingBoxLeft: 0, actualBoundingBoxRight: sentinel.advance * scale,
                actualBoundingBoxAscent: sentinel.inkUp * scale, actualBoundingBoxDescent: sentinel.inkDown * scale }
              : { width: 5, actualBoundingBoxLeft: 0, actualBoundingBoxRight: 5, actualBoundingBoxAscent: 1, actualBoundingBoxDescent: 0 };
          },
        };
        return context;
      }
    });
    vi.resetModules();
    const { nativeFamilyDrawsFarEast } = await import('./native-route-line-metrics.js');
    return Object.keys(drawn).map((family) => nativeFamilyDrawsFarEast(`"${family}"`));
  }

  it('is shown by kana, Han or Hangul alone', async () => {
    expect(await judge({ 'Kana Face': '\u3042', 'Han Face': '\u6f22', 'Hangul Face': '\uac00', 'Latin Face': 'a' }))
      .toEqual([true, true, true, false]);
  });
});
