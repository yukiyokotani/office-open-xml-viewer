import {
  formatOrdinalNumber,
  loadNativeRouteSentinels,
  measureNativeRouteNormalLines,
  nativeFamilyDrawsFarEast,
  parseDateTimePictureSwitch,
  parseFieldFormatSwitch,
  releaseFontFaces,
  verifyNativeRouteNormalLines,
  type NativeRouteLineRequest,
  type NativeRouteNormalLine,
  type NumberFormat,
} from '@silurus/ooxml-core';
import { nullRecord } from '@silurus/ooxml-core/internal/own-key';
import { containsHanScript, fallbackScriptsOf, type FallbackScript } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { docxRenderedTextUsages, type DocxRenderedTextUsage } from './document-content.js';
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
 * Every identified face is measured alike, whatever its name. A CSS
 * normal line shows no OS/2 code pages, so the Office line class comes from
 * the document's record of the measured family at selection
 * (line-breaker/font-metrics.ts measuredMetricForAuthoredClass). An authored
 * family the document has no record for, and an alternate name that finds an
 * installed face, takes the class of that face itself, by what it draws
 * (WORD_UNRECORDED_FACE_LINE_CLASS); a fallback that
 * paints in its place does not. A generic keyword is measured as a family of
 * its own: a list of absent families ends there, and its face has leading too.
 */

/** A native list to measure. `judgedFamilies`: names of a displayed font whose
 * installed face gives the line class itself (layout-runtime.ts). */
export interface DocxNativeRouteRequest extends NativeRouteLineRequest {
  readonly judgedFamilies?: readonly string[];
}

/** A measured native line. `farEast`: a judged family of its request itself
 * paints, and it draws Far East characters. */
export interface DocxNativeRouteLine extends NativeRouteNormalLine {
  readonly farEast?: true;
}

const admitEveryPrimary = (): boolean => true;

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

/** One displayed text of a candidate text sequence, by its scripts
 * ({@link scriptMaskOf} bits): `required` it always shows; `optional` it may
 * show in some layout and not in another, any subset of them (a run the final
 * view omits, a generated field result whose script depends on the page). */
interface SequenceItem { readonly required: number; readonly optional: number }

/** The probe texts of a mixed-script text sequence (text.ts, face resolution
 * for a fragment): layout resolves every fragment of a sequence with the
 * complex scripts of the WHOLE sequence, and with the Han presence of the
 * fragment itself. A sequence spans adjacent runs of one formatting, so the
 * candidates are every contiguous stretch `items[i..j]` of such runs, with
 * its required scripts and each subset of its optional ones, each with Han
 * absent (a fragment without Han) and, when the stretch holds Han, present.
 * Stretches of one script and no Han are the single-script probes. Per start
 * the required and the optional union each grow at most once per script, and
 * a union has at most 2^5 subsets, so the scan is linear in the items. */
function sequenceProbes(items: readonly SequenceItem[], into: Set<string>): void {
  // Every probe holds a complex script.
  if (!items.some(({ required, optional }) => ((required | optional) & (HAN_BIT - 1)) !== 0)) return;
  const scripts = COMPLEX_SCRIPT_PROBES.length + 1;
  // Index b < scripts: next item from `start` requiring script b; index
  // scripts + b: next item that may show it.
  const next: number[] = new Array(scripts * 2).fill(-1);
  // The (required, optional) states already expanded: at most 2^10, so the
  // subset expansion is bounded however many stretches reach one state.
  const expanded = new Set<number>();
  for (let start = items.length - 1; start >= 0; start -= 1) {
    const { required, optional } = items[start]!;
    for (let bit = 0; bit < scripts; bit += 1) {
      if (required & (1 << bit)) next[bit] = start;
      if (optional & (1 << bit)) next[scripts + bit] = start;
    }
    const ahead = next.map((at, index) => [at, index] as const).filter(([at]) => at >= 0)
      .sort(([a], [b]) => a - b);
    let union = 0;
    let maybe = 0;
    for (const [index, [at, slot]] of ahead.entries()) {
      if (slot < scripts) union |= 1 << slot;
      else maybe |= 1 << (slot - scripts);
      // Every item up to `at` is in the stretch: emit once per end position.
      if (ahead[index + 1]?.[0] === at) continue;
      const free = maybe & ~union;
      const state = (union << scripts) | free;
      if (expanded.has(state)) continue;
      expanded.add(state);
      // Each subset of the optional scripts the required ones do not hold.
      for (let subset = free; ; subset = (subset - 1) & free) {
        const shown = union | subset;
        const complex = shown & (HAN_BIT - 1);
        if (complex !== 0) {
          for (const han of shown & HAN_BIT ? [false, true] : [false]) {
            if (han || (complex & (complex - 1)) !== 0) into.add(`${complex}:${han ? 1 : 0}`);
          }
        }
        if (subset === 0) break;
      }
    }
  }
}

/** The scripts a page number in `format` can show: for a value of at least
 * one up to the format's largest displayed value, every core converter draws from one
 * table of one script (formatOrdinalNumber); otherwise it shows ASCII decimal
 * digits or nothing, which show none. */
function pageNumberScripts(format: string): number {
  return scriptMaskOf(formatOrdinalNumber(1, format as NumberFormat));
}

/** The scripts of the displayed result of a field whose cached result is
 * `cached`, as layout generates it (line-breaker/text-runs.ts
 * resolveFieldText). A PAGE result shows the scripts of its own `\*` format
 * or of any section's page-number format, and of none for page zero; a
 * NUMPAGES result those of its format. A DATE or TIME picture copies its
 * literals and spells ASCII items (core date-time-picture.ts), so its result
 * shows the picture's scripts at any instant, or, when the formatter declines
 * the picture, the cached result's. */
function fieldItem(
  field: Readonly<{ fieldType: string; instruction: string }>,
  cached: string,
  sectionPageScripts: number,
): SequenceItem {
  if (field.fieldType === 'page' || field.fieldType === 'numPages') {
    const own = parseFieldFormatSwitch(field.instruction);
    const optional = own !== null ? pageNumberScripts(own)
      : field.fieldType === 'page' ? sectionPageScripts : 0;
    return { required: 0, optional };
  }
  if (field.fieldType === 'date' || field.fieldType === 'time') {
    // A picture the formatter supports shows a subset of its own scripts,
    // one it does not the cached result's: either is a subset of both, so
    // the picture is never formatted here (linear in the instruction).
    // (An empty picture is no picture.)
    const picture = parseDateTimePictureSwitch(field.instruction);
    if (picture) return { required: 0, optional: scriptMaskOf(picture) | scriptMaskOf(cached) };
  }
  return { required: scriptMaskOf(cached), optional: 0 };
}

/** The scripts of every page-number format a section names (§17.6.12
 * pgNumType fmt; absent is decimal). */
function sectionPageNumberScripts(doc: DocxDocumentModel): number {
  let scripts = pageNumberScripts(doc.section?.pageNumType?.fmt ?? 'decimal');
  for (const element of doc.body ?? []) {
    if (element.type === 'sectionBreak') scripts |= pageNumberScripts(element.pageNumType?.fmt ?? 'decimal');
  }
  return scripts;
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
  // A second resolver for the families `applies` names, whose lists differ
  // by an outcome enumeration cannot know (layout-runtime.ts
  // nativeRouteLineRequests): both lists are requested in this one walk.
  variant?: { readonly text: Pick<TextLayoutService, 'resolve'>; readonly applies: (family: string) => boolean },
  // The names of a family whose installed face is judged for its line class.
  judged: (family: string) => readonly string[] = () => [],
): DocxNativeRouteRequest[] {
  const requests = new Map<string, DocxNativeRouteRequest>();
  const visited = new Set<string>();
  let displayed = false;
  const request = (name: string, weight: number, style: 'italic' | 'normal',
    eastAsiaLanguage: string | undefined, slot: 'ascii' | 'eastAsia' | 'complexScript', probe: string) => {
    const fonts = { ascii: name, highAnsi: name, eastAsia: name, complexScript: name };
    for (const service of variant?.applies(name) ? [text, variant.text] : [text]) {
      const resolved = service.resolve({ text: probe, eastAsiaLanguage, fonts, slot, weight, style });
      if (resolved.source !== 'native') continue;
      // A theme face no text displays has no line to class.
      const judgedFamilies = displayed ? judged(name) : [];
      const entry = {
        familyList: resolved.route.familyList, weight: resolved.weight, style: resolved.style,
        ...(judgedFamilies.length > 0 ? { judgedFamilies } : {}),
      };
      requests.set(nativeRouteMetricKey(entry.familyList, entry.weight, entry.style), entry);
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
  displayed = true;
  visited.clear();
  // The usages of one formatting (every slot's face, weight and style; never
  // the language, which is no sequence boundary) between two boundaries form
  // the candidate text sequences of layout (line-breaker/text-sequence.ts).
  // A run's complex-script usage interleaves with its other usage (document-
  // content.ts textResultUsages), so usages are grouped by formatting, not
  // by adjacency. An empty-text usage of no text or field run (paragraph
  // start, inline object, mark) is a boundary: layout never joins text
  // across one. An empty text or field run (an unselected optional hyphen
  // among them) and a run the final view omits are no boundary; the omitted
  // run shows its scripts only in the markup view, so they are optional.
  const sectionPageScripts = sectionPageNumberScripts(doc);
  let groups = new Map<string, Array<{ usage: DocxRenderedTextUsage; item: SequenceItem }>>();
  const flush = () => {
    for (const group of groups.values()) {
      const sequences = new Set<string>();
      sequenceProbes(group.map((entry) => entry.item), sequences);
      // Each face tuple of the group once: its sequences are the group's.
      const tuples = new Set<string>();
      const once = (family: string | null | undefined, bold: boolean, italic: boolean,
        eastAsiaLanguage: string | undefined) => {
        const tuple = JSON.stringify([family ?? null, bold, italic, eastAsiaLanguage ?? null]);
        if (tuples.has(tuple)) return;
        tuples.add(tuple);
        visit(family, bold, italic, eastAsiaLanguage, sequences);
      };
      for (const { usage } of group) {
        const bold = usage.bold === true;
        const italic = usage.italic === true;
        for (const family of usage.fontFamilies) once(family, bold, italic, usage.eastAsiaLanguage);
        if (usage.text && (usage.latinFontFamily === null
          || (usage.latinFontFamily === undefined && !usage.fontFamilies.some(Boolean)))) {
          once(doc.minorFont, bold, italic, usage.eastAsiaLanguage);
        }
      }
    }
    groups = new Map();
  };
  for (const usage of docxRenderedTextUsages(doc, 'font-demand')) {
    if (!usage.text && !usage.sequenceText && !usage.finalViewOmitted) flush();
    const key = JSON.stringify([usage.fontFamilies, usage.latinFontFamily ?? null,
      usage.bold === true, usage.italic === true]);
    let group = groups.get(key);
    if (!group) groups.set(key, group = []);
    const shown = usage.field ? fieldItem(usage.field, usage.text, sectionPageScripts)
      : { required: scriptMaskOf(usage.text), optional: 0 };
    group.push({ usage, item: usage.finalViewOmitted
      ? { required: 0, optional: shown.required | shown.optional } : shown });
  }
  flush();
  return [...requests.values()];
}

/** The measured line with the class of a judged family, read
 * here in the document realm so that every layout realm reads one answer. */
function classedLine(line: NativeRouteNormalLine | null, request: DocxNativeRouteRequest): DocxNativeRouteLine | null {
  const painting = line?.primaryFamily.toLowerCase();
  return line && request.judgedFamilies?.some((family) => family.toLowerCase() === painting)
    && nativeFamilyDrawsFarEast(line.primaryFamilyText)
    ? { ...line, farEast: true } : line;
}

/** Measure in the document realm. Sentinels are loaded for the measurement;
 * a main-thread layout keeps them (returned for its release list) because it
 * also judges glyph ownership and symbol-font codes (core symbol-face.ts) in
 * this realm, so it loads them even when no route is measured. */
export async function measureDocxNativeRouteLines(
  requests: readonly DocxNativeRouteRequest[],
  retainSentinels: boolean,
): Promise<{ lines: (DocxNativeRouteLine | null)[]; faces: FontFace[] }> {
  const owner = typeof document === 'undefined' ? null : document;
  if ((requests.length === 0 && !retainSentinels) || !owner?.fonts) return { lines: requests.map(() => null), faces: [] };
  const faces = await loadNativeRouteSentinels(owner.fonts);
  if (!faces) return { lines: requests.map(() => null), faces: [] };
  let lines: (DocxNativeRouteLine | null)[] = requests.map(() => null);
  try {
    if (requests.length > 0 && owner.body) {
      lines = measureNativeRouteNormalLines(requests, owner, admitEveryPrimary)
        .map((line, index) => classedLine(line, requests[index]!));
    }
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
  lines: readonly (DocxNativeRouteLine | null)[],
  fontSet: FontFaceSet | null,
): Record<string, NativeRouteLineMetric> {
  const measured = lines.filter((line): line is DocxNativeRouteLine => line !== null);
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
      ...(line.farEast ? { drawnFarEast: true as const } : {}),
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
