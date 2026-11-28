import { canvasLanguageAxes, scriptSlotLanguage, type FontScriptSlot } from './layout/text.js';

/** Run kinds whose objects carry §17.3.2.20 language facts directly. */
const LANGUAGE_RUN_TYPES = new Set(['text', 'field']);

/** Whether `record` is a run object (text or field), whose language
 * properties {@link recordNamesRunLanguage} may read. Any other object that
 * happens to own a property called `lang` (a font-table entry key, say) is
 * not a run language. */
export function isLanguageRunRecord(record: Record<string, unknown>): boolean {
  const type = record.type;
  return typeof type === 'string' && LANGUAGE_RUN_TYPES.has(type);
}

const unwrap = (field: unknown): string | undefined => {
  const value = field !== null && typeof field === 'object' && 'value' in field
    ? (field as { value: unknown }).value : field;
  return typeof value === 'string' ? value : undefined;
};

const LANGUAGE_SLOTS: readonly FontScriptSlot[] = ['ascii', 'eastAsia', 'complexScript'];

/**
 * Whether a run or run-property fact object names a §17.3.2.20 run language
 * that shaping would hand to Canvas `lang`. The decision is shaping's own
 * (layout/text.ts): an ODF script-class language takes precedence (empty
 * names none), a DOCX axis marked automatic names none, and x-none,
 * ill-formed and extlang tags name none. Such text reaches Canvas `lang`
 * wherever the measuring realm can prove named-family ownership (core
 * createNamedFamilyOracle), so a render worker lays a document carrying one
 * out only where that capability holds; a document without one never consults
 * it and keeps the worker whatever the engine supports. The document-wide
 * fact is collected by the one capability walk in vertical-render-capability.ts
 * (documentRenderCapabilities), which calls this only for run objects and
 * run-property facts, or, where that walk stopped at a vertical section,
 * from the acquired paragraphs ({@link paragraphNamesRunLanguage}).
 */
export function recordNamesRunLanguage(record: Record<string, unknown>): boolean {
  const language = unwrap(record.lang);
  const eastAsia = unwrap(record.langEastAsia);
  const bidi = unwrap(record.langBidi);
  const scriptClass = unwrap(record.langScriptClass);
  if (language === undefined && eastAsia === undefined && bidi === undefined && scriptClass === undefined) return false;
  const request = {
    language,
    eastAsiaLanguage: eastAsia,
    ...(scriptClass !== undefined ? { scriptClassLanguage: scriptClass } : {}),
    ...canvasLanguageAxes({
      langEastAsiaAutomatic: record.langEastAsiaAutomatic === true,
      langBidi: bidi,
      langBidiAutomatic: record.langBidiAutomatic === true,
    }),
  };
  return LANGUAGE_SLOTS.some((slot) => scriptSlotLanguage(request, slot) !== undefined);
}

const factsName = (facts: unknown): boolean => facts !== null && typeof facts === 'object'
  && !Array.isArray(facts) && recordNamesRunLanguage(facts as Record<string, unknown>);

/**
 * Whether one paragraph names a run language shaping would hand to Canvas
 * `lang`: its runs (text and field), the facts of its paragraph mark, of its
 * numbering level and of each inline object host, the records the capability
 * walk reads (vertical-render-capability.ts). Main-thread source acquisition
 * calls it per acquired paragraph (text-box stories are paragraphs of their
 * own) only where that walk stopped at a vertical section, as the
 * vertical-only walk did before languages, so the walk does not continue
 * through the text for the language fact alone.
 */
export function paragraphNamesRunLanguage(source: object): boolean {
  const paragraph = source as Readonly<Record<string, unknown>>;
  if (factsName(paragraph.paragraphMarkFontFacts)) return true;
  const numbering = paragraph.numbering;
  if (numbering !== null && typeof numbering === 'object'
    && factsName((numbering as Record<string, unknown>).fontFacts)) return true;
  const runs = paragraph.runs;
  if (!Array.isArray(runs)) return false;
  for (const run of runs as readonly unknown[]) {
    if (run === null || typeof run !== 'object') continue;
    const record = run as Record<string, unknown>;
    if (typeof record.type === 'string' && LANGUAGE_RUN_TYPES.has(record.type)
      ? recordNamesRunLanguage(record) : factsName(record.__inlineObjectFontFacts)) return true;
  }
  return false;
}
