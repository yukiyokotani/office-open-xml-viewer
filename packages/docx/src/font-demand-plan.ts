import { fontTableFact } from './line-breaker/font-routes.js';
import { ScriptPreloadAccumulator, cjkPaintFaceNames, containsHanScript } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import type { CjkLang, FontSubstituteScript } from '@silurus/ooxml-core';
import {
  cjkLangFromCharset,
  cjkLangFromLanguage,
  scriptPreloadNamesForText,
  substituteEntryCoversText,
} from '@silurus/ooxml-core';
import {
  HARD_MAX_FONT_SOURCE_FAMILIES,
  chartFontFamilies,
  fontFamilyKey,
  probeFontFamilyPresence,
  substitutionsFor,
  type FontFamilyPresence,
  type FontSourceDescriptor,
  type FontSubstitution,
} from '@silurus/ooxml-core/internal/font-sources';
import { declaredFontSubstitutions } from './font-substitution-scope.js';
import { docxFontFamilyAlternates, type DocxFontPresence } from './font-plan.js';

export { docxFontPresence, type DocxFontPresence } from './font-plan.js';
import type { DocxDocumentModel } from './types.js';
import { docxRenderedTextUsages } from './document-content.js';

/**
 * DOCX font demand: which families a document asks the configured font
 * sources (`LoadOptions.fonts`) for. Library resource policy: ECMA-376 §17.8
 * names faces and leaves their provision to the host.
 *
 * Demand is computed from the parsed model alone. Which families a source
 * actually serves is the source's business (an allow-list, a stylesheet
 * index, a resolver), so no provider table appears here. Main-thread and
 * worker loads compute it from the same model with the same function, so they
 * demand, register and load identical faces (worker/main pixel equivalence).
 * The demanded Unicode scalars are collected separately, in the lazily loaded
 * `font-source-load.ts`, so the default (no source) path never loads the
 * collector's tables.
 */

// Only a load with font sources plans their demand: the main thread reaches
// this module through the lazily loaded `font-source-load.ts`, so a document
// without sources never loads it (font-plan.ts keeps what every load needs).

/** Every chart model of the document (§17.3.3.9 drawing → c:chart), from
 * one generic walk over the parsed model. */
function* docxChartModels(doc: DocxDocumentModel): Generator<unknown> {
  const pending: unknown[] = [doc];
  const seen = new Set<object>();
  while (pending.length > 0) {
    const value = pending.pop();
    if (value === null || typeof value !== 'object' || seen.has(value) || ArrayBuffer.isView(value)) continue;
    seen.add(value);
    const record = value as Record<string, unknown>;
    if (record.type === 'chart' && record.chart && typeof record.chart === 'object') {
      yield record.chart;
      continue;
    }
    for (const child of Object.values(record)) if (child !== null && typeof child === 'object') pending.push(child);
  }
}

/** Families a document may paint, before the installed-face check. */
export interface DocxFontDemandCandidates {
  /** Theme major/minor, then every rendered authored family, first spelling
   * per family. */
  readonly authored: readonly string[];
  /** The §17.8.3.1 `w:altName` names of each theme or rendered family that
   * has some, in authored order. */
  readonly alternates: readonly { family: string; alternates: readonly string[] }[];
  /** Library script fallback families (Noto per script present in the text,
   * CJK ordered by language). */
  readonly fallback: readonly string[];
  /** word-page-break-line-occupancy: families that only a break line's
   * paragraph mark names (measured, never painted), first spelling per
   * family. Outside `authored`, `alternates` and `substituteScripts`, so the
   * painted demand is the same with or without break lines. */
  readonly markOnly: readonly string[];
  /** Per authored family (lower-cased), the scripts of its declared
   * script-scoped substitutes that its rendered text proves
   * (`FontSessionDemand.substituteScripts`). */
  readonly substituteScripts: Readonly<Record<string, readonly FontSubstituteScript[]>>;
}

/**
 * The families to demand for a document: the theme major/minor fonts, every
 * family rendered text resolves to, plus only the script-fallback faces whose
 * script the document's TEXT actually contains ({@link scriptPreloadNamesForText}).
 *
 * Rendered families come from {@link docxRenderedTextUsages} in its
 * `'font-demand'` projection: all four §17.3.2.26 slots (ascii, hAnsi,
 * eastAsia, cs) resolved through the shaper's own slot rule, across body,
 * tables, headers/footers, notes, complete text-box stories and numbering
 * markers. The document font table alone never adds a name.
 *
 * Every authored family is demanded, so a source serving it under its own
 * name is always consulted (a face of the authored family beats a
 * substitute, design §3.3). A script-scoped substitute (Sakkal Majalla →
 * Noto Naskh Arabic, Arabic only) may paint only text of its script, so
 * `substituteScripts` records, per family, the scoped scripts its rendered
 * text proves; the session consults a scoped substitution only for those, and
 * never requests a substitute nothing would paint. Theme fonts govern
 * paragraph marks and inherited runs whatever their text, so every declared
 * scoped script is admitted for them.
 *
 * Eagerly fetching multi-MB CJK families for a document with no CJK glyphs
 * would block first paint for nothing, so script fallbacks follow the text.
 */
/** The CJK text a routed chain head paints: the Japanese, Chinese and
 * Korean heads all hold Han and Kana, but only the Korean face holds Hangul,
 * so Hangul keeps its script demand (the Korean face, later in every chain). */
const ROUTED_CJK_HEAD_TEXT_RE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/gu;

export function docxFontDemandCandidates(
  doc: DocxDocumentModel,
  substitutions: readonly FontSubstitution[],
  fallback?: CjkLang,
): DocxFontDemandCandidates {
  // The theme faces' fontTable charsets (§17.8.3.2), else the caller's
  // fallback; never a face name.
  const charsets = (doc as { fontFamilyCharsets?: Record<string, string> }).fontFamilyCharsets ?? {};
  // One fontTable lookup per family spelling.
  const charsetLangs = new Map<string, CjkLang | null>();
  const charsetLang = (family: string | undefined) => {
    if (!family) return null;
    let lang = charsetLangs.get(family);
    if (lang === undefined) charsetLangs.set(family, lang = cjkLangFromCharset(fontTableFact(charsets, family)));
    return lang;
  };
  const cjkLang = charsetLang(doc.majorFont) ?? charsetLang(doc.minorFont) ?? fallback ?? null;
  const scripts = new ScriptPreloadAccumulator(cjkLang);
  const languageNames = new Set<string>();
  const authored = new Map<string, string>();
  // Runs repeat a few family spellings many times.
  const keys = new Map<string, string>();
  const familyKey = (name: string) => {
    let key = keys.get(name);
    if (key === undefined) keys.set(name, key = fontFamilyKey(name));
    return key;
  };
  const addAuthored = (family: string | null | undefined) => {
    const name = family?.trim();
    const key = name ? familyKey(name) : '';
    if (name && key && !authored.has(key)) authored.set(key, name);
  };
  const scopedScripts = new Map<string, Set<FontSubstituteScript>>();
  for (const substitution of substitutions) {
    if (!substitution.script) continue;
    const key = fontFamilyKey(substitution.for);
    scopedScripts.set(key, (scopedScripts.get(key) ?? new Set()).add(substitution.script));
  }
  const proven = new Map<string, Set<FontSubstituteScript>>();
  const prove = (key: string, script: FontSubstituteScript) =>
    proven.set(key, (proven.get(key) ?? new Set()).add(script));
  for (const theme of [doc.majorFont, doc.minorFont]) {
    const name = theme?.trim();
    if (!name) continue;
    addAuthored(name);
    for (const script of scopedScripts.get(fontFamilyKey(name)) ?? []) prove(fontFamilyKey(name), script);
  }
  // word-page-break-line-occupancy: families a break line's mark measures.
  // They take no part in the painted demand (authored, script fallback,
  // §17.8.3.1 alternates); those it names alone are `markOnly`.
  const breakLineMarkFamilies: string[] = [];
  for (const usage of docxRenderedTextUsages(doc, 'font-demand')) {
    if (usage.breakLineMark) {
      for (const family of usage.fontFamilies) {
        const name = family?.trim();
        if (name) breakLineMarkFamilies.push(name);
      }
      continue;
    }
    // The usage's effective CJK route is resolved first, in the paint
    // stack's precedence (line-breaker/font-routes.ts): a face's fontTable
    // charset (§17.8.3.2), else the run's East Asian language, and only
    // then the generic script demand with the document hint.
    let routed = false;
    for (const family of usage.fontFamilies) {
      const name = family?.trim();
      if (!name) continue;
      addAuthored(name);
      // A face whose fontTable charset (§17.8.3.2) names a CJK language
      // leads its stack's CJK chain with that language for every text
      // (line-breaker/font-routes.ts sansTail/serifTail): preload the faces
      // that chain paints this text with (core cjkPaintFaceNames).
      for (const face of cjkPaintFaceNames(charsetLang(name), usage.text)) {
        languageNames.add(face);
        routed = true;
      }
      const key = familyKey(name);
      for (const script of scopedScripts.get(key) ?? []) {
        if (!proven.get(key)?.has(script) && substituteEntryCoversText({ script }, usage.text, 'any')) prove(key, script);
      }
    }
    const region = cjkLangFromLanguage(usage.eastAsiaLanguage);
    // Text without Han takes no document CJK fallback and no language list
    // (layout/text.ts resolve): its stack leads with the Japanese chain
    // (font-routes.ts sansTail/serifTail), whatever its Kana or Hangul, so
    // preload that chain's head too. The script demand below still fetches
    // the face that holds its glyphs (Hangul → Korean).
    if (!routed && !containsHanScript(usage.text)) {
      for (const face of cjkPaintFaceNames('jp', usage.text)) languageNames.add(face);
    }
    if (routed) {
      // The route's chain head paints the Han and Kana; the rest, Hangul
      // included, takes the generic demand.
      scripts.addText([usage.text.replace(ROUTED_CJK_HEAD_TEXT_RE, '')]);
    } else if (region) {
      for (const name of scriptPreloadNamesForText([usage.text], region, true)) languageNames.add(name);
    } else {
      scripts.addText([usage.text]);
    }
  }
  // Chart text paints its own faces (title, axes, labels, legend, theme
  // faces) with the loaded unscoped substitutions (ChartModel
  // .fontSubstitutions), so a face named only by a chart is demanded too.
  // §17.8.3.1: a source may serve a rendered or theme family under one of
  // its alternate names. Chart text resolves its own faces by the authored
  // name alone (core chart-font-sources.ts), so a face only a chart names
  // contributes none.
  const alternates = docxFontFamilyAlternates(doc, [...authored.values()]);
  for (const chart of docxChartModels(doc)) for (const family of chartFontFamilies(chart)) addAuthored(family);
  const markOnly = new Map<string, string>();
  for (const name of breakLineMarkFamilies) {
    const key = familyKey(name);
    if (key && !authored.has(key) && !markOnly.has(key)) markOnly.set(key, name);
  }
  return {
    alternates,
    authored: [...authored.values()],
    markOnly: [...markOnly.values()],
    // Routed faces precede the generic script demand.
    fallback: [...new Set([...languageNames, ...scripts.names()])],
    substituteScripts: Object.freeze(Object.fromEntries([...authored.keys()].map((key) =>
      [key, Object.freeze([...(proven.get(key) ?? [])].sort())]))),
  };
}

/** The family part of one document's font demand. */
export interface DocxFontFamilyPlan {
  /** Authored families not proven installed, in demand order. */
  readonly families: readonly string[];
  /** The §17.8.3.1 alternate names of those families still worth locating:
   * authored names, demanded after everything else. */
  readonly alternateFamilies: readonly string[];
  /** Library script fallback families. */
  readonly fallbackFamilies: readonly string[];
  /** word-page-break-line-occupancy: mark-only families
   * ({@link DocxFontDemandCandidates.markOnly}) not proven installed, only as
   * many as the room the painted demand (families, script fallbacks and
   * alternates) leaves under HARD_MAX_FONT_SOURCE_FAMILIES; demanded last. */
  readonly markOnlyFamilies: readonly string[];
  /** See {@link DocxFontDemandCandidates.substituteScripts}. */
  readonly substituteScripts: Readonly<Record<string, readonly FontSubstituteScript[]>>;
  /** Normalised candidate families with a declared substitute whose own face
   * is installed. They are neither demanded nor routed to the substitute, and
   * their script scope is lifted (an installed authored face paints all of
   * its text). */
  readonly installedSubstituteFamilies: readonly string[];
}

/**
 * Library policy: the authored family names the face to use, so an installed
 * authored face is never displaced by a source face. A family counts as
 * installed when the family presence probe (font-plan.ts
 * {@link docxFontPresenceFamilies}, core probeFontFamilyPresence) found it.
 * Installed families are therefore never demanded, and a source is never
 * asked for a family the host already has.
 */
export function docxFontFamilyPlan(
  doc: DocxDocumentModel,
  sources: readonly FontSourceDescriptor[],
  cjkFallback: CjkLang | undefined,
  presence: DocxFontPresence,
): DocxFontFamilyPlan {
  const substitutions = declaredFontSubstitutions(sources);
  const candidates = docxFontDemandCandidates(doc, substitutions, cjkFallback);
  const probed = new Set(presence.installed ?? []);
  const checked = presence.presenceChecked === undefined ? undefined : new Set(presence.presenceChecked);
  const installed = (family: string) => probed.has(family.trim().toLowerCase());
  // Only a family proven missing is demanded: one whose presence the realm
  // could not judge keeps its host face, so a source face never shadows an
  // installed font it was not checked against. Without presence facts every
  // family counts as checked.
  const demandable = (family: string) => !installed(family)
    && (checked === undefined || checked.has(family.trim().toLowerCase()));
  const families = candidates.authored.filter(demandable);
  // §17.8.3.1 alternates are demanded only while the lookup is open: for a
  // family that is not installed, up to its first installed alternate. They
  // are document-authored names, so a `fontResolver` sees them as authored
  // families, not as library script fallbacks. A session admits families
  // and their declarations in demand order, so the alternates are a second
  // demand (font-source-load.ts) after every authored family and script
  // fallback of this plan, and only as many as leave those room under
  // HARD_MAX_FONT_SOURCE_FAMILIES.
  const demanded = new Set([...families, ...candidates.fallback].map((family) => fontFamilyKey(family)));
  const alternateFamilies: string[] = [];
  const room = Math.max(0, HARD_MAX_FONT_SOURCE_FAMILIES - demanded.size);
  for (const { family, alternates } of candidates.alternates) {
    if (alternateFamilies.length >= room) break;
    if (!demandable(family)) continue;
    for (const alternate of alternates) {
      if (installed(alternate) || alternateFamilies.length >= room) break;
      const key = fontFamilyKey(alternate);
      if (!key || demanded.has(key) || !demandable(alternate)) continue;
      demanded.add(key);
      alternateFamilies.push(alternate);
    }
  }
  // word-page-break-line-occupancy: mark-only faces take only the room the
  // painted demand leaves, so they never displace a painted family.
  const markOnlyFamilies: string[] = [];
  const markRoom = Math.max(0, HARD_MAX_FONT_SOURCE_FAMILIES - demanded.size);
  for (const family of candidates.markOnly) {
    if (markOnlyFamilies.length >= markRoom) break;
    const key = fontFamilyKey(family);
    if (!key || demanded.has(key) || !demandable(family)) continue;
    demanded.add(key);
    markOnlyFamilies.push(family);
  }
  // A family with an admissible substitute: unscoped, or scoped to a script
  // its text proves. Only such a substitute could have displaced it.
  // Own-property read: keys are document font names (e.g. `constructor`).
  const scriptsOf = (family: string): readonly FontSubstituteScript[] => {
    const key = fontFamilyKey(family);
    return Object.prototype.hasOwnProperty.call(candidates.substituteScripts, key)
      ? candidates.substituteScripts[key]
      : [];
  };
  const substituted = (family: string) => substitutionsFor(substitutions, family, scriptsOf(family)).length > 0;
  const installedSubstituteFamilies = [...new Set(candidates.authored
    .filter((family) => installed(family) && substituted(family))
    .map((family) => family.trim().toLowerCase()))].sort();
  return Object.freeze({
    families: Object.freeze(families),
    alternateFamilies: Object.freeze(alternateFamilies),
    fallbackFamilies: Object.freeze([...candidates.fallback]),
    markOnlyFamilies: Object.freeze(markOnlyFamilies),
    installedSubstituteFamilies: Object.freeze(installedSubstituteFamilies),
    substituteScripts: candidates.substituteScripts,
  });
}

/**
 * Complete the presence facts of `presence` for font-source demand: every
 * demanded authored candidate (chart faces included) that the load's probe
 * did not prove installed or check is probed now
 * ({@link probeFontFamilyPresence}), and the results are merged. Only called
 * with font sources configured.
 */
export async function completeDocxFontPresence<T extends DocxFontPresence>(
  doc: DocxDocumentModel,
  sources: readonly FontSourceDescriptor[],
  cjkFallback: CjkLang | undefined,
  presence: T,
  probe: (families: readonly string[]) => Promise<FontFamilyPresence> = (families) => probeFontFamilyPresence(families),
): Promise<T> {
  const installed = new Set(presence.installed ?? []);
  const checked = new Set(presence.presenceChecked ?? []);
  const candidates = docxFontDemandCandidates(doc, declaredFontSubstitutions(sources), cjkFallback);
  const unproven = [
    ...candidates.authored,
    ...candidates.alternates.flatMap((entry) => entry.alternates),
    ...candidates.markOnly,
  ]
    .filter((family) => {
      const key = family.trim().toLowerCase();
      return !installed.has(key) && !checked.has(key);
    });
  if (unproven.length > 0) {
    const probed = await probe(unproven);
    for (const family of probed.installed) installed.add(family);
    for (const family of probed.checked) checked.add(family);
  }
  return {
    ...presence,
    ...(installed.size > 0 ? { installed: [...installed].sort() } : {}),
    presenceChecked: [...checked].sort(),
  };
}
