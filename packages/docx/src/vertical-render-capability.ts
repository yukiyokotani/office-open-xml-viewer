import { recordNamesRunLanguage, rubyGuideNamesLanguage } from './run-language-capability.js';
import type { DocxDocumentModel } from './types.js';

const DOM_VERTICAL_PAGE_DIRECTIONS = new Set(['tbRl', 'tbRlV', 'tbLrV']);
// §20.1.10.83 text-box directions that keep East Asian glyphs upright take the
// tbRl glyph plan (verticalGlyphFlow in line-breaker/segment-builder.ts), whose
// OpenType `vert` probe needs the DOM canvas, as an upright section does.
const DOM_VERTICAL_TEXT_BOX_DIRECTIONS = new Set(['eaVert', 'mongolianVert']);

/** Document-wide facts that decide where a document can be laid out. */
export interface DocumentRenderCapabilities {
  /**
   * Whether correct retained glyph acquisition may require the DOM-only
   * Canvas OpenType `vert` route, so the document is laid out on the main
   * thread rather than taking the worker renderer's geometric fallback.
   * Vertical sections can occur in the body or in a later section
   * transition. Text-box textVert is intentionally excluded: that layout
   * path does not yet use the DOM vertical-glyph planner.
   *
   * Why the worker cannot select `vert` (measured 2026-12, Chromium 156/158,
   * Firefox 157, WebKit 27.2; core fonts/vert-feature-aliases.ts): the
   * standard route, a FontFace with the `featureSettings` descriptor, works
   * in a worker for faces built from bytes or a URL, which only the
   * library's own faces (embedded, font sources) are. A face the document
   * names by family (an installed font), a generic family and per-glyph
   * system fallback cannot be aliased: `local()` matches only full or
   * PostScript names (CSS Fonts 4 §4.3; Chromium enforces it), which the
   * library does not know, and Local Font Access is main-thread only and
   * prompts. Those faces get `vert` only through the element
   * `font-feature-settings` route, which needs a DOM canvas and applies in
   * Chromium alone. WebKit applies neither route. Chromium before 140
   * accepts the descriptor without applying it; the element route still
   * covers it there. On the main thread, an engine that ignores the element
   * route (Firefox) selects `vert` of the document's embedded faces through
   * such aliases (vert-feature-alias-load.ts); Chromium keeps the element
   * route alone.
   */
  readonly requiresDomVerticalGlyphLayout: boolean;
  /** Whether any run names a language Canvas `lang` may take
   * (run-language-capability.ts). */
  readonly carriesRunLanguage: boolean;
}

/** The early answer of a walk asked to stop at vertical layout: the
 * document leaves the worker, so its language fact is not collected. */
export interface DomVerticalGlyphLayoutRequired {
  readonly requiresDomVerticalGlyphLayout: true;
  readonly carriesRunLanguage?: undefined;
}

/** A reserved note separator participant (rule control or content paragraph
 * mark) carries its properties as an untagged wire run; acquisition adds the
 * `text` tag later, so the pre-admission walk reads the carrier itself. */
function separatorCharacterNamesRunLanguage(wire: unknown): boolean {
  if (wire === null || typeof wire !== 'object' || Array.isArray(wire)) return false;
  return factsNameRunLanguage((wire as Record<string, unknown>).run);
}

function factsNameRunLanguage(facts: unknown): boolean {
  if (facts === null || typeof facts !== 'object' || Array.isArray(facts)) return false;
  const fields = facts as Record<string, unknown>;
  return (fields.lang !== undefined || fields.langEastAsia !== undefined || fields.langBidi !== undefined
    || fields.langScriptClass !== undefined) && recordNamesRunLanguage(fields);
}

/**
 * Both capability facts from one walk of the immutable parser model, so a
 * load pays a single traversal whatever it needs to know; the walk stops once
 * both facts hold. Walking the model keeps the decisions independent of where
 * a section property or a run language was authored.
 *
 * With `stopOnVerticalLayout` (render-worker admission) the walk returns as
 * soon as it finds a DOM-only vertical section, as the vertical-only walk did
 * before languages: such a document is laid out on the main thread. The
 * main-thread layout source adapter takes the same early answer and collects
 * the language fact from the paragraphs it acquires
 * (run-language-capability.ts paragraphFactsNameRunLanguage and runNamesLanguage).
 *
 * Each object is visited once (identity set): a subtree shared by several
 * parents in a caller-owned compatibility model costs one visit, and a cyclic
 * one terminates.
 */
export function documentRenderCapabilities(document: DocxDocumentModel): DocumentRenderCapabilities;
export function documentRenderCapabilities(
  document: DocxDocumentModel,
  options: { readonly stopOnVerticalLayout: true },
): DocumentRenderCapabilities | DomVerticalGlyphLayoutRequired;
export function documentRenderCapabilities(
  document: DocxDocumentModel,
  options?: { readonly stopOnVerticalLayout: true },
): DocumentRenderCapabilities | DomVerticalGlyphLayoutRequired {
  const stopOnVerticalLayout = options?.stopOnVerticalLayout === true;
  let requiresDomVerticalGlyphLayout = false;
  let carriesRunLanguage = false;
  const pending: object[] = [document];
  const seen = new Set<object>();
  while (pending.length > 0) {
    const value = pending.pop()!;
    if (seen.has(value)) continue;
    seen.add(value);
    if (Array.isArray(value)) {
      // One push per child: spreading a wide array as call arguments would
      // exceed the engine's argument limit on large documents.
      for (const child of value) {
        if (child !== null && typeof child === 'object' && !seen.has(child)) pending.push(child);
      }
      continue;
    }
    const record = value as Record<string, unknown>;
    // Only run objects carry a run language; a property merely named `lang`
    // elsewhere (a font-table key) must not route the document.
    // A ruby guide is shaped in its own runs' languages. The non-content glyph
    // facts are read from the records that own them (paragraph mark, numbering
    // level, inline object host), not by testing every enumerated property
    // name.
    if (!carriesRunLanguage) {
      // (Field reads first: an object without such a field makes no call.)
      // A run is classified only when it carries a language field at all.
      // Each fact object is classified only when it carries a language field.
      const markFacts = record.paragraphMarkFontFacts as Record<string, unknown> | null | undefined;
      const levelFacts = record.fontFacts as Record<string, unknown> | null | undefined;
      const hostFacts = record.__inlineObjectFontFacts as Record<string, unknown> | null | undefined;
      carriesRunLanguage = ((record.type === 'text' || record.type === 'field')
          && (record.lang !== undefined || record.langEastAsia !== undefined || record.langBidi !== undefined
            || record.langScriptClass !== undefined)
          && recordNamesRunLanguage(record))
        || (record.type === 'text' && record.ruby != null && rubyGuideNamesLanguage(record))
        || (markFacts != null && typeof markFacts === 'object'
          && (markFacts.lang !== undefined || markFacts.langEastAsia !== undefined || markFacts.langBidi !== undefined
            || markFacts.langScriptClass !== undefined)
          && factsNameRunLanguage(markFacts))
        || (levelFacts != null && typeof levelFacts === 'object'
          && (levelFacts.lang !== undefined || levelFacts.langEastAsia !== undefined || levelFacts.langBidi !== undefined
            || levelFacts.langScriptClass !== undefined)
          && factsNameRunLanguage(levelFacts))
        || (hostFacts != null && typeof hostFacts === 'object'
          && (hostFacts.lang !== undefined || hostFacts.langEastAsia !== undefined || hostFacts.langBidi !== undefined
            || hostFacts.langScriptClass !== undefined)
          && factsNameRunLanguage(hostFacts))
        // (A record with neither property makes no predicate call.)
        || (record.control !== undefined && separatorCharacterNamesRunLanguage(record.control))
        || (record.contentMark !== undefined && separatorCharacterNamesRunLanguage(record.contentMark));
    }
    for (const key of Object.keys(record)) {
      const field = record[key];
      if (!requiresDomVerticalGlyphLayout && typeof field === 'string'
        && ((key === 'textDirection' && DOM_VERTICAL_PAGE_DIRECTIONS.has(field))
          || (key === 'textVert' && DOM_VERTICAL_TEXT_BOX_DIRECTIONS.has(field)))) {
        if (stopOnVerticalLayout) return { requiresDomVerticalGlyphLayout: true };
        requiresDomVerticalGlyphLayout = true;
      }
      if (requiresDomVerticalGlyphLayout && carriesRunLanguage) {
        return { requiresDomVerticalGlyphLayout, carriesRunLanguage };
      }
      if (field !== null && typeof field === 'object' && !seen.has(field)) pending.push(field);
    }
  }
  return { requiresDomVerticalGlyphLayout, carriesRunLanguage };
}
