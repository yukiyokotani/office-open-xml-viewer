import { restoreCanvasLanguage, selectCanvasLanguage } from '../internal/canvas-language.js';
import { enterVertFeatureScope, exitVertFeatureScope, vertFeatureFont } from '../fonts/vert-feature-aliases.js';

type Ctx2D = CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D;

interface ProbeState {
  canvas: HTMLCanvasElement;
  cache: Map<string, boolean>;
  /** Results probed in a caller's Canvas language, apart from {@link cache}
   * and bounded by {@link VERT_PROBE_LANGUAGE_CACHE_LIMIT}. */
  languageCache?: Map<string, boolean>;
  epoch: number;
  /**
   * Which route selects `vert` in this document's engine, decided once, the
   * first time an embedded face's `vert` alias (fonts/vert-feature-aliases.ts)
   * paints a different glyph: `element` when the element route changes that
   * same glyph too (Chromium), `alias` when it does not (Firefox). Until then,
   * and in an engine where neither applies (WebKit, Chromium before 140 for
   * the alias), only the element route is used. Chromium therefore never
   * selects an alias and paints exactly as before aliases existed.
   */
  route?: 'element' | 'alias';
}

const PROBE_SIZE_PX = 256;
const PROBE_FONT_PX = 200;
const probeStates = new WeakMap<Document, ProbeState>();

interface RasterSnapshot {
  alpha: Uint8ClampedArray;
  geometry: number[];
  metrics: number[];
}

export interface VerticalGlyphCellMetrics {
  advancePx: number;
  inkBeforePx: number;
  inkAfterPx: number;
  cellAdvancePx: number;
  originInCellPx: number;
}

function canvasElementFor(ctx: Ctx2D): HTMLCanvasElement | null {
  const candidate = ctx.canvas as HTMLCanvasElement;
  const ownerConstructor = candidate?.ownerDocument?.defaultView?.HTMLCanvasElement;
  if (
    typeof ownerConstructor === 'function'
    && candidate instanceof ownerConstructor
  ) return candidate;
  if (
    typeof HTMLCanvasElement !== 'undefined'
    && candidate instanceof HTMLCanvasElement
  ) return candidate;
  return null;
}

function replaceFontSize(font: string, replacement: string): string {
  return font.replace(
    /(^|\s)\d*\.?\d+(?:px|pt|pc|in|cm|mm|q|em|rem|%)(?:\/[^\s]+)?(?=\s)/i,
    `$1${replacement}`,
  );
}

function composeVertFeature(featureSettings: string, enabled = true): string {
  const normalized = featureSettings.trim();
  const preserved = normalized === '' || normalized.toLowerCase() === 'normal'
    ? []
    : normalized
      .split(',')
      .map((feature) => feature.trim())
      .filter((feature) => !/^(["'])vert\1(?:\s+(?:on|off|\d+))?$/i.test(feature));
  return [...preserved, `"vert" ${enabled ? 1 : 0}`].join(', ');
}

function sourceFeatureSettings(target: HTMLCanvasElement): string {
  try {
    const view = target.ownerDocument?.defaultView;
    const computed = view?.getComputedStyle
      ? view.getComputedStyle(target)
      : typeof getComputedStyle === 'function'
        ? getComputedStyle(target)
        : null;
    if (computed?.fontFeatureSettings) return computed.fontFeatureSettings;
  } catch {
    // Detached/cross-realm canvases can reject computed-style lookup. The inline
    // value is still an exact, restorable feature source for the DOM route.
  }
  return target.style.fontFeatureSettings;
}

/**
 * Chromium only resolves Canvas OpenType feature metrics while the backing
 * element participates in a document. Layout normally owns a detached canvas,
 * whereas paint uses an attached surface, so feature measurement must briefly
 * acquire the same DOM capability. Restore both the caller's tree position and
 * inline presentation exactly; the canvas remains caller-owned.
 */
function withConnectedCanvas<T>(
  canvas: HTMLCanvasElement,
  operation: () => T,
): T {
  if (canvas.isConnected) return operation();

  const doc = canvas.ownerDocument
    ?? (typeof document === 'undefined' ? null : document);
  const connectedParent = doc?.body ?? doc?.documentElement;
  if (!connectedParent) return operation();

  const originalParent = canvas.parentNode;
  const originalNextSibling = canvas.nextSibling;
  const style = canvas.style;
  const previousPresentation = {
    position: style.position,
    left: style.left,
    top: style.top,
    opacity: style.opacity,
    pointerEvents: style.pointerEvents,
  };
  Object.assign(style, {
    position: 'fixed',
    left: '-99999px',
    top: '0',
    opacity: '0',
    pointerEvents: 'none',
  });
  connectedParent.appendChild(canvas);
  let operationThrew = false;
  try {
    return operation();
  } catch (error) {
    operationThrew = true;
    throw error;
  } finally {
    let treeRestoreError: unknown;
    try {
      if (originalParent) {
        const liveAnchor = originalNextSibling?.parentNode === originalParent
          ? originalNextSibling
          : null;
        originalParent.insertBefore(canvas, liveAnchor);
      } else {
        canvas.remove();
      }
    } catch (error) {
      treeRestoreError = error;
      // If the caller changed the original tree beyond repair, do not leave a
      // hidden caller-owned canvas attached to the acquisition document.
      try {
        canvas.remove();
      } catch {
        // Presentation restoration below remains mandatory.
      }
    } finally {
      Object.assign(style, previousPresentation);
    }
    // Preserve the callback's primary failure. A restoration error is surfaced
    // only when the callback itself completed successfully.
    if (treeRestoreError !== undefined && !operationThrew) throw treeRestoreError;
  }
}

/**
 * Keep an element-backed context connected for one synchronous vertical-glyph
 * acquisition unit. Inner feature toggles then use their already-connected
 * fast path, while detached and Offscreen callers retain their ownership.
 */
export function withVertFeatureCanvasScope<T>(
  ctx: Ctx2D,
  operation: () => T,
): T {
  const canvas = canvasElementFor(ctx);
  return canvas === null ? operation() : withConnectedCanvas(canvas, operation);
}

function probeState(doc: Document): ProbeState {
  const existing = probeStates.get(doc);
  if (existing) return existing;

  const canvas = doc.createElement('canvas');
  canvas.width = PROBE_SIZE_PX;
  canvas.height = PROBE_SIZE_PX;
  canvas.setAttribute('aria-hidden', 'true');
  Object.assign(canvas.style, {
    position: 'fixed',
    left: '-99999px',
    top: '0',
    opacity: '0',
    pointerEvents: 'none',
  });
  const state: ProbeState = { canvas, cache: new Map(), epoch: 0 };
  const invalidate = () => {
    state.epoch += 1;
    state.cache.clear();
    state.languageCache?.clear();
  };
  doc.fonts?.addEventListener?.('loadingdone', invalidate);
  doc.fonts?.addEventListener?.('loadingerror', invalidate);
  probeStates.set(doc, state);
  return state;
}

function rasterSnapshot(ctx: CanvasRenderingContext2D, text: string): RasterSnapshot | null {
  const { width, height } = ctx.canvas;
  const data = ctx.getImageData(0, 0, width, height).data;
  const alpha = new Uint8ClampedArray(width * height);
  let minX = width;
  let minY = height;
  let maxX = -1;
  let maxY = -1;
  let alphaSum = 0;
  let weightedX = 0;
  let weightedY = 0;
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const a = data[(y * width + x) * 4 + 3];
      alpha[y * width + x] = a;
      if (a === 0) continue;
      minX = Math.min(minX, x);
      minY = Math.min(minY, y);
      maxX = Math.max(maxX, x);
      maxY = Math.max(maxY, y);
      alphaSum += a;
      weightedX += x * a;
      weightedY += y * a;
    }
  }
  if (maxX < minX || maxY < minY || alphaSum === 0) return null;
  const m = ctx.measureText(text);
  const finite = (value: number | undefined): number =>
    typeof value === 'number' && Number.isFinite(value) ? value : 0;
  return {
    alpha,
    geometry: [minX, minY, maxX, maxY, weightedX / alphaSum, weightedY / alphaSum],
    metrics: [
      finite(m.width),
      finite(m.actualBoundingBoxLeft),
      finite(m.actualBoundingBoxRight),
      finite(m.actualBoundingBoxAscent),
      finite(m.actualBoundingBoxDescent),
    ],
  };
}

function rasterizeProbe(
  ctx: CanvasRenderingContext2D,
  cp: number,
  featureSettings: string,
  font: string = ctx.font,
): RasterSnapshot | null {
  const canvas = ctx.canvas;
  canvas.style.fontFeatureSettings = featureSettings;
  ctx.font = font;
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  const text = String.fromCodePoint(cp);
  ctx.fillText(text, canvas.width / 2, canvas.height / 2);
  return rasterSnapshot(ctx, text);
}

function arrayDifference(a: ArrayLike<number>, b: ArrayLike<number>): number {
  let difference = 0;
  const length = Math.min(a.length, b.length);
  for (let i = 0; i < length; i += 1) difference += Math.abs(a[i] - b[i]);
  return difference;
}

function rasterChanged(
  offFirst: RasterSnapshot,
  offSecond: RasterSnapshot,
  onFirst: RasterSnapshot,
  onSecond: RasterSnapshot,
): boolean {
  const changed = (
    offA: ArrayLike<number>,
    offB: ArrayLike<number>,
    onA: ArrayLike<number>,
    onB: ArrayLike<number>,
  ): boolean => {
    const noise = Math.max(
      arrayDifference(offA, offB),
      arrayDifference(onA, onB),
    );
    const signal = Math.min(
      arrayDifference(offA, onA),
      arrayDifference(offA, onB),
      arrayDifference(offB, onA),
      arrayDifference(offB, onB),
    );
    return signal > noise;
  };
  return changed(offFirst.alpha, offSecond.alpha, onFirst.alpha, onSecond.alpha)
    || changed(offFirst.geometry, offSecond.geometry, onFirst.geometry, onSecond.geometry)
    || changed(offFirst.metrics, offSecond.metrics, onFirst.metrics, onSecond.metrics);
}

const VERT_PROBE_LANGUAGE_CACHE_LIMIT = 4096;

/**
 * Whether this engine's element `font-feature-settings` route changes the
 * glyph of `cp` in `font` (a probe-size shorthand). The canvas sits in a
 * closed shadow tree, out of reach of the host page's selectors, so a host
 * rule on `canvas` cannot make the engine look like one that ignores the
 * route; its inline feature still wins over anything inherited.
 */
function elementRouteApplies(doc: Document, font: string, cp: number, lang: string | undefined): boolean {
  const parent = doc.body ?? doc.documentElement;
  if (!parent || typeof (parent as HTMLElement).attachShadow !== 'function') return false;
  const host = doc.createElement('div');
  Object.assign(host.style, { position: 'fixed', left: '-99999px', top: '0', opacity: '0', pointerEvents: 'none' });
  host.setAttribute('aria-hidden', 'true');
  const canvas = doc.createElement('canvas');
  canvas.width = PROBE_SIZE_PX;
  canvas.height = PROBE_SIZE_PX;
  host.attachShadow({ mode: 'closed' }).appendChild(canvas);
  parent.appendChild(host);
  try {
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (ctx === null) return false;
    if (lang !== undefined) selectCanvasLanguage(ctx, lang);
    ctx.font = font;
    ctx.fillStyle = '#000';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    const off = '"vert" 0';
    const on = '"vert" 1';
    const offFirst = rasterizeProbe(ctx, cp, off);
    const offSecond = rasterizeProbe(ctx, cp, off);
    const onFirst = rasterizeProbe(ctx, cp, on);
    const onSecond = rasterizeProbe(ctx, cp, on);
    return offFirst !== null && offSecond !== null && onFirst !== null && onSecond !== null
      && rasterChanged(offFirst, offSecond, onFirst, onSecond);
  } catch {
    return false;
  } finally {
    host.remove();
  }
}

/**
 * Whether this main-thread canvas/font demonstrably paints a different glyph or
 * placement for `cp` after composing the OpenType `vert` feature. Results are
 * cached by code point, feature settings, and family/weight/style shorthand, and
 * invalidated whenever the document FontFaceSet completes or fails a load.
 */
export function verticalVertGlyphReachable(ctx: Ctx2D, cp: number, lang?: string): boolean {
  const target = canvasElementFor(ctx);
  if (target === null || typeof document === 'undefined') return false;

  const doc = target.ownerDocument ?? document;
  const state = probeState(doc);
  const sourceFeature = sourceFeatureSettings(target);
  // `lang` is the Canvas language the caller draws this text in (HTML canvas
  // text styles): it selects forms (locl) the probe must judge too. It is
  // passed, never read from `ctx`, so callers without languages (XLSX, PPTX,
  // untagged DOCX) probe and key exactly as before.
  // An embedded face's `vert` alias (fonts/vert-feature-aliases.ts) is
  // probed only while the route may be the alias one; such results carry the
  // aliased shorthand and the route state in their key.
  const aliasFont = state.route === 'element' ? ctx.font : vertFeatureFont(ctx.font, doc.fonts);
  const aliased = aliasFont !== ctx.font;
  const baseKey = lang === undefined
    ? `${state.epoch}:${replaceFontSize(ctx.font, '<size>')}:${sourceFeature}:${cp}`
    : `${state.epoch}:${replaceFontSize(ctx.font, '<size>')}:${sourceFeature}:${cp}:lang:${lang}`;
  const key = aliased
    ? `${baseKey}:alias:${state.route ?? 'undecided'}:${replaceFontSize(aliasFont, '<size>')}`
    : baseKey;
  const cache = lang === undefined ? state.cache : (state.languageCache ??= new Map());
  const cached = cache.get(key);
  if (cached !== undefined) return cached;

  let supported = false;
  const parent = doc.body ?? doc.documentElement;
  if (!parent) return false;
  const wasAttached = state.canvas.isConnected;
  if (!wasAttached) parent.appendChild(state.canvas);
  const probe = state.canvas.getContext('2d', { willReadFrequently: true });
  if (probe !== null) {
    const previousFeature = state.canvas.style.fontFeatureSettings;
    const previousLang = lang === undefined ? undefined : selectCanvasLanguage(probe, lang);
    try {
      probe.font = replaceFontSize(ctx.font, `${PROBE_FONT_PX}px`);
      probe.fillStyle = '#000';
      probe.textAlign = 'center';
      probe.textBaseline = 'middle';
      const vertOff = composeVertFeature(sourceFeature, false);
      const vertOn = composeVertFeature(sourceFeature, true);
      const offFirst = rasterizeProbe(probe, cp, vertOff);
      const offSecond = rasterizeProbe(probe, cp, vertOff);
      const onFirst = rasterizeProbe(probe, cp, vertOn);
      const onSecond = rasterizeProbe(probe, cp, vertOn);
      supported =
        offFirst !== null &&
        offSecond !== null &&
        onFirst !== null &&
        onSecond !== null &&
        rasterChanged(offFirst, offSecond, onFirst, onSecond);
      if (aliased && offFirst !== null && offSecond !== null) {
        const fontOff = probe.font;
        const fontAlias = replaceFontSize(aliasFont, `${PROBE_FONT_PX}px`);
        const aliasFirst = rasterizeProbe(probe, cp, vertOff, fontAlias);
        const aliasSecond = rasterizeProbe(probe, cp, vertOff, fontAlias);
        probe.font = fontOff;
        const aliasChanged = aliasFirst !== null && aliasSecond !== null
          && rasterChanged(offFirst, offSecond, aliasFirst, aliasSecond);
        if (state.route === undefined && aliasChanged) {
          state.route = elementRouteApplies(doc, fontOff, cp, lang) ? 'element' : 'alias';
        }
        if (state.route === 'alias') supported = aliasChanged;
      }
    } catch {
      supported = false;
    } finally {
      state.canvas.style.fontFeatureSettings = previousFeature;
      if (previousLang !== undefined) restoreCanvasLanguage(probe, previousLang);
      probe.font = probe.font;
      probe.clearRect(0, 0, state.canvas.width, state.canvas.height);
      if (!wasAttached) state.canvas.remove();
    }
  }
  // Language-bearing results are bounded: their keys add the authored
  // language to the font shorthand, and the cache outlives a viewer session.
  // Results without a language keep the cache they always had.
  if (lang !== undefined && cache.size >= VERT_PROBE_LANGUAGE_CACHE_LIMIT) {
    cache.delete(cache.keys().next().value!);
  }
  cache.set(key, supported);
  return supported;
}

/**
 * Compose `vert` onto the element features, refont, draw, then restore exactly.
 * Where the document's engine takes the alias route ({@link ProbeState.route};
 * Firefox), the embedded faces' `vert` aliases are selected as well, also for
 * a shorthand the draw assigns itself (reference-em paint). WebKit applies
 * neither route and keeps the fallbacks the probe selects.
 */
export function withVertFeature<T>(ctx: Ctx2D, draw: () => T): T {
  const canvas = ctx.canvas as HTMLCanvasElement;
  if (!canvas?.style) return draw();

  const doc = canvas.ownerDocument ?? (typeof document === 'undefined' ? null : document);
  const set = doc && probeStates.get(doc)?.route === 'alias' ? doc.fonts : null;
  if (set) {
    return withVertFeatureCanvasScope(ctx, () => {
      const style = canvas.style;
      const previous = style.fontFeatureSettings;
      const previousFont = ctx.font;
      style.fontFeatureSettings = composeVertFeature(sourceFeatureSettings(canvas));
      ctx.font = vertFeatureFont(previousFont, set);
      const outer = enterVertFeatureScope(ctx, set);
      try {
        return draw();
      } finally {
        exitVertFeatureScope(ctx, outer);
        style.fontFeatureSettings = previous;
        ctx.font = previousFont;
      }
    });
  }

  const applyFeature = () => {
    const style = canvas.style;
    const previous = style.fontFeatureSettings;
    style.fontFeatureSettings = composeVertFeature(sourceFeatureSettings(canvas));
    ctx.font = ctx.font;
    try {
      return draw();
    } finally {
      style.fontFeatureSettings = previous;
      ctx.font = ctx.font;
    }
  };
  return withVertFeatureCanvasScope(ctx, applyFeature);
}

/**
 * Measure one glyph under the exact composed `vert` feature state used by paint.
 * The feature advance defines the vertical cell and its origin stays at the
 * nominal half-advance. A/D are reported for diagnostics, but designed ink pokes
 * may cross a neighbour cell and must not displace the font's glyph origin.
 */
export function measureVerticalVertGlyph(ctx: Ctx2D, ch: string): VerticalGlyphCellMetrics {
  return withVertFeature(ctx, () => {
    const previousAlign = ctx.textAlign;
    const previousBaseline = ctx.textBaseline;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    try {
      const m = ctx.measureText(ch);
      const advancePx = Number.isFinite(m.width) ? Math.max(0, m.width) : 0;
      const hasInkMetrics =
        typeof m.actualBoundingBoxAscent === 'number' &&
        Number.isFinite(m.actualBoundingBoxAscent) &&
        typeof m.actualBoundingBoxDescent === 'number' &&
        Number.isFinite(m.actualBoundingBoxDescent);
      const inkBeforePx = hasInkMetrics ? m.actualBoundingBoxAscent : 0;
      const inkAfterPx = hasInkMetrics ? m.actualBoundingBoxDescent : 0;
      return {
        advancePx,
        inkBeforePx,
        inkAfterPx,
        cellAdvancePx: advancePx,
        originInCellPx: advancePx / 2,
      };
    } finally {
      ctx.textAlign = previousAlign;
      ctx.textBaseline = previousBaseline;
    }
  });
}
