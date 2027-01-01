import { canvasLanguageAxes, scriptSlotLanguage, type FontScriptSlot } from './layout/text.js';
import { wordRubyGuideLanguageRun } from './layout/line-compatibility.js';
import type { InternalRunTypographyWire } from './layout/typography-input.js';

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
 * ill-formed and unmapped extlang tags name none. Such text reaches Canvas `lang`
 * wherever the measuring realm can prove named-family ownership (core
 * createNamedFamilyOracle), so a render worker lays a document carrying one
 * out only where that capability holds; a document without one never consults
 * it and keeps the worker whatever the engine supports. The document-wide
 * fact is collected by the one capability walk in vertical-render-capability.ts
 * (documentRenderCapabilities), which calls this only for run objects and
 * run-property facts, or, where that walk stopped at a vertical section,
 * from the acquired paragraphs ({@link paragraphFactsNameRunLanguage},
 * {@link runNamesLanguage}).
 */
export function recordNamesRunLanguage(record: Readonly<Record<string, unknown>>): boolean {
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
 * Whether the facts one paragraph holds outside its runs name a run
 * language shaping would hand to Canvas `lang`: those of its paragraph mark
 * and of its numbering level, records the capability walk reads
 * (vertical-render-capability.ts). With {@link runNamesLanguage} for each
 * run, main-thread source acquisition takes the document's language fact
 * from the paragraphs it acquires (text-box stories are paragraphs of their
 * own) only where that walk stopped at a vertical section, as the
 * vertical-only walk did before languages, so the walk does not continue
 * through the text for the language fact alone. The runs are classified in
 * acquisition's own iteration over them, never in a pass of their own.
 */
export function paragraphFactsNameRunLanguage(source: object): boolean {
  const paragraph = source as Readonly<Record<string, unknown>>;
  if (factsName(paragraph.paragraphMarkFontFacts)) return true;
  const numbering = paragraph.numbering;
  return numbering !== null && typeof numbering === 'object'
    && factsName((numbering as Record<string, unknown>).fontFacts);
}

/** Whether the guide of a ruby base (§17.3.3.25; `run` carries
 * `ruby`) names such a language: guide runs hold theirs on the base run's
 * acquisition record, as parsed or as retained (typographyInput). */
export function rubyGuideNamesLanguage(run: Readonly<Record<string, unknown>>): boolean {
  const { __typographyAcquisition, typographyInput } = run as {
    __typographyAcquisition?: InternalRunTypographyWire; typographyInput?: InternalRunTypographyWire };
  const guides = (__typographyAcquisition ?? typographyInput)?.ruby?.guideRuns;
  const languageRun = guides && wordRubyGuideLanguageRun(guides);
  return languageRun !== undefined && recordNamesRunLanguage(languageRun);
}

/** Whether one run of a paragraph names such a language: a text or field
 * run its own properties or those of its ruby guide, any other run the facts
 * of its inline object host (see {@link paragraphFactsNameRunLanguage}). */
export function runNamesLanguage(run: unknown): boolean {
  if (run === null || typeof run !== 'object') return false;
  const record = run as Record<string, unknown>;
  return typeof record.type === 'string' && LANGUAGE_RUN_TYPES.has(record.type)
    ? recordNamesRunLanguage(record) || (record.ruby != null && rubyGuideNamesLanguage(record))
    : factsName(record.__inlineObjectFontFacts);
}

/**
 * Whether a retained paragraph's mark or numbering shape input (plain facts
 * already projected from the parser's run properties) names a run language
 * shaping would hand to Canvas `lang`. Retained note-separator paragraphs
 * hold their mark facts only in this form.
 */
export function shapeInputsNameRunLanguage(source: object): boolean {
  const paragraph = source as Readonly<Record<string, unknown>>;
  return shapeInputNamesLanguage(paragraph.paragraphMarkShapeInput)
    || shapeInputNamesLanguage(paragraph.numberingMarkerShapeInput);
}

export function shapeInputNamesLanguage(input: unknown): boolean {
  if (input === null || typeof input !== 'object') return false;
  const request = input as Readonly<Record<string, string | null | undefined>>;
  const named = {
    language: request.language ?? undefined,
    eastAsiaLanguage: request.eastAsiaLanguage ?? undefined,
    complexScriptLanguage: request.complexScriptLanguage ?? undefined,
    canvasEastAsiaLanguage: request.canvasEastAsiaLanguage,
    scriptClassLanguage: request.scriptClassLanguage ?? undefined,
  };
  return LANGUAGE_SLOTS.some((slot) => scriptSlotLanguage(named, slot) !== undefined);
}
