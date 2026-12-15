import { ScriptPreloadAccumulator } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import type { CjkLang } from '@silurus/ooxml-core';
import type { FontFamilyPresence } from '@silurus/ooxml-core/internal/font-sources';

// Kept in a parser-model-free module: layout font routing reads the declared
// scopes, while this module traverses parser-owned facts.
export { declaredFontSubstitutions, scriptScopedSubstitutedFamilies } from './font-substitution-scope.js';
import type {
  DocxDocumentModel,
} from './types.js';
import { docxRenderedTextUsages } from './document-content.js';
import { fontFamilyAlternates } from './font-alt-names.js';

/**
 * DOCX font facts every load gathers: the authored families whose presence
 * on the host is probed (core probeFontFamilyPresence), and the script CJK
 * language. The font-source demand plan (`LoadOptions.fonts` only) is
 * font-demand-plan.ts.
 */

function* docxTextRuns(doc: DocxDocumentModel): Generator<string> {
  for (const usage of docxRenderedTextUsages(doc)) yield usage.text;
}

/** Every authored family rendered text (or a theme face) names, first
 * spelling per family. Each is checked for installation as a family,
 * independent of the styles the document uses: an installed family paints
 * every tuple (layout's installedFamilies) and is never demanded from a font
 * source (font-demand-plan.ts docxFontFamilyPlan). The document font table
 * alone never adds a name. `fontDemand` (font sources configured) collects
 * through the same `'font-demand'` projection as `docxFontDemandCandidates`
 * (font-demand-plan.ts), so every demanded family is probed too. */
export function docxFontPresenceFamilies(
  doc: DocxDocumentModel,
  options: Readonly<{ fontDemand?: boolean }> = {},
): string[] {
  const families = new Map<string, string>();
  const add = (family: string | null | undefined) => {
    const name = family?.trim();
    const key = name?.toLowerCase();
    if (name && key && !families.has(key)) families.set(key, name);
  };
  // Theme faces can govern paragraph marks and inherited runs even when a
  // particular authored run does not repeat its font name.
  add(doc.majorFont);
  add(doc.minorFont);
  // word-page-break-line-occupancy: families a break line's mark measures
  // are probed after the painted ones and their alternates, and add no
  // alternates of their own (font-demand-plan.ts markOnly).
  const marks: (string | null | undefined)[] = [];
  for (const usage of docxRenderedTextUsages(doc, options.fontDemand ? 'font-demand' : 'native-preflight')) {
    if (usage.breakLineMark) marks.push(...usage.fontFamilies);
    else for (const family of usage.fontFamilies) add(family);
  }
  // §17.8.3.1: an alternate name of a rendered family may be the installed
  // one, so it is probed with it.
  for (const alternate of docxAlternateFontFamilies(doc, [...families.values()])) add(alternate);
  for (const family of marks) add(family);
  return [...families.values()];
}


/** The §17.8.3.1 `w:altName` names of `families`, in family then authored
 * order. The font table alone adds nothing: only a name in `families` (a
 * rendered or theme family) contributes its alternates. */
export function docxAlternateFontFamilies(doc: DocxDocumentModel, families: readonly string[]): string[] {
  return docxFontFamilyAlternates(doc, families).flatMap((entry) => entry.alternates);
}

/** Each of `families` that has §17.8.3.1 `w:altName` names, with them in
 * authored order. */
export function docxFontFamilyAlternates(
  doc: DocxDocumentModel,
  families: readonly string[],
): { family: string; alternates: readonly string[] }[] {
  const altNames = (doc as { fontFamilyAltNames?: Record<string, readonly string[]> }).fontFamilyAltNames;
  if (!altNames) return [];
  return families.flatMap((family) => {
    const alternates = fontFamilyAlternates(altNames, family);
    return alternates.length > 0 ? [{ family, alternates }] : [];
  });
}


export function docxScriptCjkLanguage(doc: DocxDocumentModel): CjkLang | null {
  const scripts = new ScriptPreloadAccumulator(null);
  scripts.addText(docxTextRuns(doc));
  return scripts.scriptCjkLanguage();
}

// Kept here, not in font-demand-plan.ts: every load converts its presence
// probe, while the demand plan loads only behind LoadOptions.fonts (import()).
/** The installed-face facts font-demand-plan.ts docxFontFamilyPlan reads: families the
 * presence probe found installed, and every family whose presence probe
 * completed (normalized). */
export type DocxFontPresence = Readonly<{
  installed?: readonly string[];
  presenceChecked?: readonly string[];
}>;

/** A presence probe's outcome as {@link DocxFontPresence}. */
export function docxFontPresence(presence: FontFamilyPresence): DocxFontPresence {
  return {
    ...(presence.installed.size > 0 ? { installed: [...presence.installed].sort() } : {}),
    presenceChecked: [...presence.checked].sort(),
  };
}
