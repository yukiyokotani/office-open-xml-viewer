import {
  loadNativeRouteSentinels,
  measureNativeRouteNormalLines,
  releaseFontFaces,
  verifyNativeRouteNormalLines,
  type NativeRouteLineRequest,
  type NativeRouteNormalLine,
} from '@silurus/ooxml-core';
import { nullRecord } from '@silurus/ooxml-core/internal/own-key';
import { containsHanScript, fallbackScriptsOf } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { docxRenderedTextUsages } from './document-content.js';
import { nativeRouteMetricKey, type NativeRouteLineMetric } from './layout/font-service.js';
import type { TextLayoutService } from './layout/text.js';
import type { DocxDocumentModel } from './types.js';

/**
 * Line geometry of a native route (LIBRARY_ABSENT_FACE_FALLBACK_LINE_BOX).
 *
 * A native route (`source: 'native'`) paints with the first available face
 * of its CSS family list: the authored face when the host has it installed,
 * otherwise a fallback. Its span is sized from that face's own normal line:
 * the Canvas font box plus the leading Canvas omits, measured with a CSS
 * `line-height: normal` strut in the document realm before layout (core
 * native-route-line-metrics.ts). The pipeline is:
 *
 * 1. {@link docxNativeRouteRequests} enumerates every native family list layout
 *    can request, by resolving the document's rendered font usages through the
 *    production text service itself (language, script slot, generic family,
 *    CJK fallback and scoped substitutes are the resolver's own inputs).
 * 2. The document realm measures each list once ({@link measureDocxNativeRouteLines});
 *    a worker receives the plain numbers over its existing host channel.
 * 3. The layout realm admits a measurement only after re-identifying the same
 *    first available face with the same Canvas box ({@link admitDocxNativeRouteLines}),
 *    so main-thread and worker layout resolve one table and paginate alike.
 *
 * Every identified named face is measured alike, whatever its name. A CSS
 * normal line shows no OS/2 code pages, so the Office line class comes from
 * the document's record of the authored face at selection
 * (line-breaker/font-metrics.ts measuredMetricForAuthoredClass). A generic
 * keyword (an unnamed face) cannot be identified and keeps its Canvas box.
 */
const admitEveryNamedPrimary = (): boolean => true;

const ENUMERATION_HAN_PROBE = '漢';
/** One text per route variant a resolution can select: Latin, Han (regional
 * list), and each fallback script whose library faces a route moves ahead of
 * its generic (core fallbackFamilyList); Kana stands for non-Han CJK. */
const ENUMERATION_PROBES = ['', ENUMERATION_HAN_PROBE, 'あ', 'ب', 'א', 'ก', 'क'] as const;

/** Every native route family list (with its tuple) that layout can request
 * for this document. A list missing here is only ever declined (Canvas box),
 * identically in every realm, because admission reads one shared table. */
export function docxNativeRouteRequests(
  doc: DocxDocumentModel,
  text: Pick<TextLayoutService, 'resolve'>,
): NativeRouteLineRequest[] {
  const requests = new Map<string, NativeRouteLineRequest>();
  const visited = new Set<string>();
  const visit = (
    family: string | null | undefined, bold: boolean, italic: boolean,
    eastAsiaLanguage: string | undefined, usageText?: string,
  ) => {
    const name = family?.trim();
    if (!name) return;
    const weight = bold ? 700 : 400;
    const style = italic ? 'italic' as const : 'normal' as const;
    // A text that mixes scripts resolves to a family list no single-script
    // probe produces: layout gives every fragment the complex scripts of its
    // whole sequence (text.ts slotFallbackScripts) and the CJK fallback of
    // its Han. Such a text is resolved as itself, once per script combination
    // (the scripts, never the text, name the list). The East Asian slot reads
    // only Han and the CJK scripts, which the probes already cover.
    const complex = usageText ? fallbackScriptsOf(usageText).filter((script) => script !== 'cjk') : [];
    const han = usageText ? containsHanScript(usageText) : false;
    const mixed = complex.length + (han ? 1 : 0) >= 2 ? `${han ? 'H' : ''}${complex.join(',')}` : null;
    const key = JSON.stringify([name, weight, style, eastAsiaLanguage ?? null, mixed]);
    if (visited.has(key)) return;
    visited.add(key);
    const fonts = { ascii: name, highAnsi: name, eastAsia: name, complexScript: name };
    // Regional lists apply only to Han spans (language only in the eastAsia
    // slot). Every usage is also resolved as Han and as each fallback script:
    // generated field results (number formats, dates) can produce text that
    // the cached text lacks.
    for (const slot of ['ascii', 'eastAsia', 'complexScript'] as const) {
      const probes: readonly string[] = mixed !== null && slot !== 'eastAsia'
        ? [...ENUMERATION_PROBES, usageText!] : ENUMERATION_PROBES;
      for (const probe of probes) {
        const resolved = text.resolve({ text: probe, eastAsiaLanguage, fonts, slot, weight, style });
        if (resolved.source !== 'native') continue;
        const request = { familyList: resolved.route.familyList, weight: resolved.weight, style: resolved.style };
        requests.set(nativeRouteMetricKey(request.familyList, request.weight, request.style), request);
      }
    }
  };
  visit(doc.majorFont, false, false, undefined);
  visit(doc.minorFont, false, false, undefined);
  for (const usage of docxRenderedTextUsages(doc, 'font-demand')) {
    const bold = usage.bold === true;
    const italic = usage.italic === true;
    for (const family of usage.fontFamilies) visit(family, bold, italic, usage.eastAsiaLanguage, usage.text);
    if (usage.text && (usage.latinFontFamily === null
      || (usage.latinFontFamily === undefined && !usage.fontFamilies.some(Boolean)))) {
      visit(doc.minorFont, bold, italic, usage.eastAsiaLanguage, usage.text);
    }
  }
  return [...requests.values()];
}

/** Measure in the document realm. Sentinels are loaded for the measurement;
 * a main-thread layout keeps them (returned for its release list) because it
 * also judges glyph ownership and symbol-font codes (core symbol-face.ts) in
 * this realm, so it loads them even when no route is measured. */
export async function measureDocxNativeRouteLines(
  requests: readonly NativeRouteLineRequest[],
  retainSentinels: boolean,
): Promise<{ lines: (NativeRouteNormalLine | null)[]; faces: FontFace[] }> {
  const owner = typeof document === 'undefined' ? null : document;
  if ((requests.length === 0 && !retainSentinels) || !owner?.fonts) return { lines: requests.map(() => null), faces: [] };
  const faces = await loadNativeRouteSentinels(owner.fonts);
  if (!faces) return { lines: requests.map(() => null), faces: [] };
  let lines: (NativeRouteNormalLine | null)[] = requests.map(() => null);
  try {
    if (requests.length > 0 && owner.body) lines = measureNativeRouteNormalLines(requests, owner, admitEveryNamedPrimary);
  } catch { /* Declined: Canvas boxes remain. */ }
  if (retainSentinels) return { lines, faces };
  releaseFontFaces(faces);
  return { lines, faces: [] };
}

/** Project admitted measurements into resolver metrics for the layout realm.
 * The layout realm's sentinels must already be loaded (they judge ownership
 * during layout). The measured normal line keeps its leading above the
 * baseline and the Canvas descent below it; the authored face's Office class
 * is applied at selection. */
export function admitDocxNativeRouteLines(
  lines: readonly (NativeRouteNormalLine | null)[],
  fontSet: FontFaceSet | null,
): Record<string, NativeRouteLineMetric> {
  const measured = lines.filter((line): line is NativeRouteNormalLine => line !== null);
  const verified = verifyNativeRouteNormalLines(measured, fontSet);
  // Keys embed authored family lists; keep every key an own entry.
  const metrics = nullRecord<NativeRouteLineMetric>();
  measured.forEach((line, index) => {
    if (!verified[index]) return;
    const ascent = line.ascentRatio + line.lineGapRatio;
    const descent = line.descentRatio;
    if (!(Number.isFinite(ascent) && Number.isFinite(descent) && ascent >= 0 && descent >= 0
      && ascent + descent > 0)) return;
    metrics[nativeRouteMetricKey(line.familyList, line.weight, line.style)] = Object.freeze({
      family: line.primaryFamily,
      requestedFamily: line.primaryFamily,
      weight: line.weight,
      style: line.style,
      requiresGlyphCoverage: true,
      nativeRoutePrimaryFamily: line.primaryFamilyText,
      lineHeightRatio: ascent + descent,
      designAscentRatio: ascent,
      designDescentRatio: descent,
      lineGapRatio: line.lineGapRatio,
      normalAscentRatio: line.ascentRatio,
      normalDescentRatio: line.descentRatio,
      normalLineGapRatio: line.lineGapRatio,
    });
  });
  return metrics;
}
