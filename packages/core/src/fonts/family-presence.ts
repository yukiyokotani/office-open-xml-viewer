import { activeFontSet, releaseFaces } from './font-registry.js';
import type { CanvasFontBoxProbeContext } from './canvas-font-box.js';
import { quoteCssFontFamily } from '../internal/css-font-family.js';
import { loadNativeRouteSentinels, PROBE_EM, SENTINEL_FAMILIES, sentinelsWork } from './route-sentinels.js';

/** The key a family name is compared under: CSS family names match
 * case-insensitively (CSS Fonts 4 §5.1), surrounding white space ignored. */
export function normalizeLocalFontMetricFamily(family: string): string {
  return family.trim().toLowerCase();
}

/** Outcome of one family presence probe: normalized families found installed,
 * and every normalized family whose probe completed (installed or not). A
 * family the realm could not judge is in neither. */
export interface FontFamilyPresence {
  readonly installed: ReadonlySet<string>;
  readonly checked: ReadonlySet<string>;
}

/**
 * A 2D context that resolves fonts against `fontSet`. A canvas resolves
 * families against the FontFaceSet of the document that owns it (a worker
 * OffscreenCanvas against the worker's `self.fonts`), so the probe canvas must
 * come from that document: `probeDocument` when the caller names one (a
 * viewer canvas in another frame), otherwise this realm's own canvas when
 * `fontSet` is this realm's set. A foreign set without its document cannot be
 * probed here and yields null (unjudged), never another realm's answer.
 */
function probeContext(
  fontSet: FontFaceSet | null,
  probeDocument: Document | null | undefined,
): CanvasFontBoxProbeContext | null {
  try {
    if (probeDocument) {
      if (probeDocument.fonts !== fontSet || typeof probeDocument.createElement !== 'function') return null;
      return probeDocument.createElement('canvas').getContext('2d');
    }
    if (fontSet !== activeFontSet()) return null;
    if (typeof document !== 'undefined' && document && typeof document.createElement === 'function') {
      return document.createElement('canvas').getContext('2d');
    }
    if (typeof OffscreenCanvas !== 'undefined') return new OffscreenCanvas(1, 1).getContext('2d');
  } catch { /* no probe canvas */ }
  return null;
}

/**
 * Whether each family names a face this realm can draw (a system installation
 * or a loaded FontFace of that family), judged by the route sentinels
 * (route-sentinels.ts): `family, sentinel A` and `family, sentinel B` report
 * the same Canvas font box exactly when the family resolves to a face, since
 * the box is then that face's and not a sentinel's. The judgement uses the
 * family name alone, as CSS font matching does, so every family is probed the
 * same way: no name table, no alias list and no local() full-name lookup.
 *
 * Callers use this to decline an optional font-source face for a family that
 * is present (installed-families.ts) and to tell layout which authored
 * families paint as themselves. A realm whose sentinels cannot be loaded or
 * validated judges nothing: every family is then absent from `checked`, which
 * callers must treat as unproven, not missing.
 */
export async function probeFontFamilyPresence(
  families: readonly string[],
  targetFontSet: FontFaceSet | null = activeFontSet(),
  /** The document that owns `targetFontSet`, when it is not this realm's own
   * set (a viewer canvas in another frame): the probe canvas is created in it. */
  probeDocument?: Document | null,
  /** The owner's lifetime: an abort ends the sentinel wait at once, and the
   * probe then judges nothing. */
  signal?: AbortSignal,
): Promise<FontFamilyPresence> {
  const unique = [...new Map(families
    .map((family) => family.trim())
    .filter(Boolean)
    .map((family) => [normalizeLocalFontMetricFamily(family), family] as const)).values()];
  const installed = new Set<string>();
  const checked = new Set<string>();
  if (unique.length === 0) return { installed, checked };
  const context = probeContext(targetFontSet, probeDocument);
  if (!context) return { installed, checked };
  const faces = await loadNativeRouteSentinels(targetFontSet, signal);
  if (!faces) return { installed, checked };
  try {
    if (!sentinelsWork(context)) return { installed, checked };
    for (const family of unique) {
      const boxes = SENTINEL_FAMILIES.map((sentinel) => {
        context.font = `${PROBE_EM}px ${quoteCssFontFamily(family)}, ${quoteCssFontFamily(sentinel)}`;
        const box = context.measureText('');
        return [box.fontBoundingBoxAscent, box.fontBoundingBoxDescent] as const;
      });
      if (!boxes.every(([ascent, descent]) => Number.isFinite(ascent) && Number.isFinite(descent))) continue;
      const key = normalizeLocalFontMetricFamily(family);
      checked.add(key);
      if (boxes[0]![0] === boxes[1]![0] && boxes[0]![1] === boxes[1]![1]) installed.add(key);
    }
  } finally {
    releaseFaces(faces);
  }
  return { installed, checked };
}
