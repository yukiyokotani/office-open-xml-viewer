import {
  loadNativeRouteSentinels,
  measureNativeRouteNormalLines,
  releaseFontFaces,
  verifyNativeRouteNormalLines,
  type NativeRouteLineRequest,
  type NativeRouteLine,
} from '@silurus/ooxml-core';
import { nullRecord } from '@silurus/ooxml-core/internal/own-key';
import { containsHanScript, fallbackScriptsOf, type FallbackScript } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { docxRenderedTextUsages, type DocxRenderedTextUsage } from './document-content.js';
import {
  nativeRouteGenericFirstKey, nativeRouteMetricKey, nativeRouteTailLists, type NativeRouteLineMetric,
} from './layout/font-service.js';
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

/** One probe character per complex fallback script, in the order of core
 * fallbackScriptsOf, which layout (text.ts complexFallbackScriptsOf) also
 * uses; a probe of several scripts joins their characters. */
const COMPLEX_SCRIPT_PROBES: ReadonlyArray<readonly [FallbackScript, string]> = [
  ['arabic', 'ب'], ['hebrew', 'א'], ['thai', 'ก'], ['devanagari', 'क'],
];
const HAN_BIT = 1 << COMPLEX_SCRIPT_PROBES.length;

/** The complex scripts (low bits) and Han (HAN_BIT) of a text, by the same
 * script collection layout reads. */
function scriptMaskOf(text: string): number {
  if (!text) return 0;
  const present = new Set(fallbackScriptsOf(text));
  let mask = containsHanScript(text) ? HAN_BIT : 0;
  COMPLEX_SCRIPT_PROBES.forEach(([script], bit) => { if (present.has(script)) mask |= 1 << bit; });
  return mask;
}

/** The probe texts of a mixed-script text sequence (text.ts, face resolution
 * for a fragment): layout resolves every fragment of a sequence with the
 * complex scripts of the WHOLE sequence, and with the Han presence of the
 * fragment itself; a fragment's line box may drop any of those scripts. A sequence spans adjacent runs of one formatting, so the
 * candidates are every contiguous stretch `masks[i..j]` of such runs, each
 * with Han absent (a fragment without Han) and, when the stretch holds Han,
 * present. Stretches of one script and no Han are the single-script probes.
 * Per start the union grows at most once per script, so the scan is linear. */
function sequenceProbes(masks: readonly number[], into: Set<string>): void {
  const next: number[] = new Array(HAN_BIT * 2).fill(-1);
  const bits = [...COMPLEX_SCRIPT_PROBES.keys(), COMPLEX_SCRIPT_PROBES.length].map((bit) => 1 << bit);
  for (let start = masks.length - 1; start >= 0; start -= 1) {
    for (const bit of bits) if (masks[start]! & bit) next[bit] = start;
    const ahead = bits.filter((bit) => next[bit]! >= 0).sort((a, b) => next[a]! - next[b]!);
    let union = 0;
    for (const bit of ahead) {
      union |= bit;
      const complex = union & (HAN_BIT - 1);
      if (complex === 0) continue;
      // The line box of a fragment lacking some of those scripts takes the
      // list without their promotion (text.ts lineBoxFaces): every subset of
      // the complex scripts, with the same Han fact.
      for (const han of union & HAN_BIT ? [false, true] : [false]) {
        for (let subset = complex; subset > 0; subset = (subset - 1) & complex) {
          if (!han && (subset & (subset - 1)) === 0) continue;
          into.add(`${subset}:${han ? 1 : 0}`);
        }
      }
    }
  }
}

const probeOf = (code: string): string => {
  const [complex, han] = code.split(':').map(Number) as [number, number];
  return COMPLEX_SCRIPT_PROBES.filter((_, bit) => complex & (1 << bit)).map(([, probe]) => probe).join('')
    + (han ? ENUMERATION_HAN_PROBE : '');
};

/** Every native route family list (with its tuple) that layout can request
 * for this document. A list missing here is only ever declined (Canvas box),
 * identically in every realm, because admission reads one shared table. */
export function docxNativeRouteRequests(
  doc: DocxDocumentModel,
  text: Pick<TextLayoutService, 'resolve'>,
): NativeRouteLineRequest[] {
  const requests = new Map<string, NativeRouteLineRequest>();
  const visited = new Set<string>();
  const request = (name: string, weight: number, style: 'italic' | 'normal',
    eastAsiaLanguage: string | undefined, slot: 'ascii' | 'eastAsia' | 'complexScript', probe: string) => {
    const fonts = { ascii: name, highAnsi: name, eastAsia: name, complexScript: name };
    const resolved = text.resolve({ text: probe, eastAsiaLanguage, fonts, slot, weight, style });
    if (resolved.source !== 'native') return;
    const entry = { familyList: resolved.route.familyList, weight: resolved.weight, style: resolved.style };
    requests.set(nativeRouteMetricKey(entry.familyList, entry.weight, entry.style), entry);
    // A list that promotes complex-script faces: the rest of it each later
    // family before the generic heads, from which a span's line box reads
    // which of those faces the host has (text.ts lineBoxFaces).
    if ((scriptMaskOf(probe) & (HAN_BIT - 1)) === 0) return;
    for (const { list } of nativeRouteTailLists(entry.familyList)) {
      requests.set(nativeRouteMetricKey(list, entry.weight, entry.style),
        { familyList: list, weight: entry.weight, style: entry.style });
    }
  };
  const visit = (
    family: string | null | undefined, bold: boolean, italic: boolean,
    eastAsiaLanguage: string | undefined, sequences?: ReadonlySet<string>,
  ) => {
    const name = family?.trim();
    if (!name) return;
    const weight = bold ? 700 : 400;
    const style = italic ? 'italic' as const : 'normal' as const;
    const key = JSON.stringify(['probes', name, weight, style, eastAsiaLanguage ?? null]);
    if (!visited.has(key)) {
      visited.add(key);
      // Regional lists apply only to Han spans (language only in the eastAsia
      // slot). Every usage is also resolved as Han and as each fallback script:
      // generated field results (number formats, dates) can produce text that
      // the cached text lacks.
      for (const slot of ['ascii', 'eastAsia', 'complexScript'] as const) {
        for (const probe of ENUMERATION_PROBES) request(name, weight, style, eastAsiaLanguage, slot, probe);
      }
    }
    // Mixed-script sequences: the East Asian slot reads only Han and the CJK
    // scripts, which the probes above cover; the language reaches only it.
    for (const code of sequences ?? []) {
      const sequenceKey = JSON.stringify(['sequence', name, weight, style, code]);
      if (visited.has(sequenceKey)) continue;
      visited.add(sequenceKey);
      for (const slot of ['ascii', 'complexScript'] as const) {
        request(name, weight, style, undefined, slot, probeOf(code));
      }
    }
  };
  visit(doc.majorFont, false, false, undefined);
  visit(doc.minorFont, false, false, undefined);
  // The usages of one formatting (every slot's face, weight and style; never
  // the language, which is no sequence boundary) between two boundaries form
  // the candidate text sequences of layout (line-breaker/text-sequence.ts).
  // A run's complex-script usage interleaves with its other usage (document-
  // content.ts textResultUsages), so usages are grouped by formatting, not
  // by adjacency. An empty-text usage (paragraph start, inline object, mark)
  // is a boundary: layout never joins text across one.
  let groups = new Map<string, Array<{ usage: DocxRenderedTextUsage; mask: number }>>();
  const flush = () => {
    for (const group of groups.values()) {
      const sequences = new Set<string>();
      sequenceProbes(group.map((entry) => entry.mask), sequences);
      for (const { usage } of group) {
        const bold = usage.bold === true;
        const italic = usage.italic === true;
        for (const family of usage.fontFamilies) visit(family, bold, italic, usage.eastAsiaLanguage, sequences);
        if (usage.text && (usage.latinFontFamily === null
          || (usage.latinFontFamily === undefined && !usage.fontFamilies.some(Boolean)))) {
          visit(doc.minorFont, bold, italic, usage.eastAsiaLanguage, sequences);
        }
      }
    }
    groups = new Map();
  };
  for (const usage of docxRenderedTextUsages(doc, 'font-demand')) {
    if (!usage.text) flush();
    const key = JSON.stringify([usage.fontFamilies, usage.latinFontFamily ?? null,
      usage.bold === true, usage.italic === true]);
    let group = groups.get(key);
    if (!group) groups.set(key, group = []);
    group.push({ usage, mask: scriptMaskOf(usage.text) });
  }
  flush();
  return [...requests.values()];
}

/** Measure in the document realm. Sentinels are loaded for the measurement;
 * a main-thread layout keeps them (returned for its release list) because it
 * also judges glyph ownership and symbol-font codes (core symbol-face.ts) in
 * this realm, so it loads them even when no route is measured. */
export async function measureDocxNativeRouteLines(
  requests: readonly NativeRouteLineRequest[],
  retainSentinels: boolean,
): Promise<{ lines: (NativeRouteLine | null)[]; faces: FontFace[] }> {
  const owner = typeof document === 'undefined' ? null : document;
  if ((requests.length === 0 && !retainSentinels) || !owner?.fonts) return { lines: requests.map(() => null), faces: [] };
  const faces = await loadNativeRouteSentinels(owner.fonts);
  if (!faces) return { lines: requests.map(() => null), faces: [] };
  let lines: (NativeRouteLine | null)[] = requests.map(() => null);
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
  lines: readonly (NativeRouteLine | null)[],
  fontSet: FontFaceSet | null,
): Record<string, NativeRouteLineMetric> {
  const measured = lines.filter((line): line is NativeRouteLine => line !== null);
  const verified = verifyNativeRouteNormalLines(measured, fontSet);
  // Keys embed authored family lists; keep every key an own entry.
  const metrics = nullRecord<NativeRouteLineMetric>();
  measured.forEach((line, index) => {
    if (!verified[index]) return;
    if (line.generic) {
      // A list whose generic keyword draws first: no line (the unnamed face
      // keeps its Canvas box), only the shared fact, under its own key so no
      // resolution reads it as a measured line (font-service.ts
      // nativeRouteGenericFirst; text.ts lineBoxFaces).
      metrics[nativeRouteGenericFirstKey(line.familyList, line.weight, line.style)] = Object.freeze({
        family: line.primaryFamily, requestedFamily: line.primaryFamily,
        weight: line.weight, style: line.style, nativeRoutePrimaryFamily: line.primaryFamilyText,
      });
      return;
    }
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
