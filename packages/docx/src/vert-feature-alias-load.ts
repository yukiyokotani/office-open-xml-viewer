import {
  activeFontSet,
  createVertAliasSession,
  vertAliasRouteApplies,
  verticalOrientation,
  type VertAliasSession,
} from '@silurus/ooxml-core';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import { PaginationAbortError } from './layout/pagination-scheduler.js';
import type { DocxDocumentModel } from './types.js';

/** The model fields that hold characters a story paints: run, shape,
 * ruby and resolved numbering text, and a field's stored result. */
const TEXT_KEYS = new Set(['text', 'fallbackText']);

/**
 * Whether text that layout can place holds a character whose glyph an
 * OpenType `vert` lookup may replace (UAX #50 Tu or Tr, the candidates of
 * vertical-text.ts). Only the stories are read (body, headers, footers,
 * footnotes and endnotes), and in them only the text fields: a font, style
 * or bookmark name is not text, and neither is a comment or a revision
 * record. A necessary condition for an alias to be used: which story text
 * lands in a vertical flow, and in which face, is known only to layout. A
 * field result that layout computes (a page number in an ideographic format)
 * is not in the model, so it alone opens no session.
 * Each object is visited once.
 */
function storiesHoldVertCandidateText(document: DocxDocumentModel): boolean {
  const pending: unknown[] = [
    document.body, document.headers, document.footers, document.footnotes, document.endnotes,
  ];
  const seen = new Set<object>();
  while (pending.length > 0) {
    const value = pending.pop();
    if (value === null || typeof value !== 'object' || seen.has(value)) continue;
    seen.add(value);
    // One push per child: spreading a wide array as call arguments would
    // exceed the engine's argument limit on large documents.
    if (Array.isArray(value)) {
      for (const child of value) if (child !== null && typeof child === 'object') pending.push(child);
      continue;
    }
    for (const [key, child] of Object.entries(value)) {
      if (typeof child === 'string') {
        if (!TEXT_KEYS.has(key)) continue;
        for (const character of child) {
          const orientation = verticalOrientation(character.codePointAt(0)!);
          if (orientation === 'Tu' || orientation === 'Tr') return true;
        }
      } else if (child !== null && typeof child === 'object') {
        pending.push(child);
      }
    }
  }
  return false;
}

/**
 * Main mode: open the `vert` alias session of a document before its embedded
 * fonts are registered (core fonts/vert-feature-aliases.ts), or null when no
 * alias can be used:
 *
 * - the document has no vertical layout or no embedded font;
 * - the realm does not take the alias route (Chromium keeps the element
 *   route; WebKit applies neither), decided once per realm;
 * - no story text of the document has a `vert` candidate.
 *
 * Every other face keeps the element route, which is why such a document is
 * still laid out on the main thread (vertical-render-capability.ts).
 */
export async function openDocumentVertAliases(
  source: LayoutSourceStore,
  document: DocxDocumentModel,
): Promise<VertAliasSession | null> {
  if (!source.requiresDomVerticalGlyphLayout || !document.embeddedFonts?.length) return null;
  const set = activeFontSet();
  if (!set || !(await vertAliasRouteApplies())) return null;
  return storiesHoldVertCandidateText(document) ? createVertAliasSession(set) : null;
}

/** The document a load opens a `vert` alias session for. */
export interface VertAliasOwner {
  /** Whether the load was cancelled or the document destroyed. */
  cancelled(): boolean;
  /** Takes the session as soon as it exists: teardown releases it while the
   * embedded faces are still being registered, and a released session adds
   * no further face. */
  hold(session: VertAliasSession): void;
}

/**
 * The opener the embedded-font load calls once it has a face to register
 * (embedded-fonts.ts). `document` is the model the load started with:
 * destroy() clears the document's own reference while font preparation is
 * pending. A load cancelled before or during the opening registers nothing:
 * the opener rejects with {@link PaginationAbortError}.
 */
export function documentVertAliasOpener(
  source: LayoutSourceStore,
  document: DocxDocumentModel,
  owner: VertAliasOwner,
): () => Promise<VertAliasSession | null> {
  return async () => {
    if (owner.cancelled()) throw new PaginationAbortError();
    const session = await openDocumentVertAliases(source, document);
    if (owner.cancelled()) {
      session?.release();
      throw new PaginationAbortError();
    }
    if (session) owner.hold(session);
    return session;
  };
}
