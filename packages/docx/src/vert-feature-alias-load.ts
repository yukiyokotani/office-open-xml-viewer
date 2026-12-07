import {
  activeFontSet,
  createVertAliasSession,
  vertAliasRouteApplies,
  verticalOrientation,
  type VertAliasSession,
} from '@silurus/ooxml-core';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import type { DocxDocumentModel } from './types.js';

/**
 * Whether any string of the parser model holds a character whose glyph an
 * OpenType `vert` lookup may replace (UAX #50 Tu or Tr, the candidates of
 * vertical-text.ts). A necessary condition for an alias to be used: which
 * text lands in a vertical flow, and in which face, is known only to layout.
 * Each object is visited once.
 */
function modelHoldsVertCandidateText(document: DocxDocumentModel): boolean {
  const pending: unknown[] = [document];
  const seen = new Set<object>();
  while (pending.length > 0) {
    const value = pending.pop();
    if (typeof value === 'string') {
      for (const character of value) {
        const orientation = verticalOrientation(character.codePointAt(0)!);
        if (orientation === 'Tu' || orientation === 'Tr') return true;
      }
    } else if (value !== null && typeof value === 'object' && !seen.has(value)) {
      seen.add(value);
      // One push per child: spreading a wide array as call arguments would
      // exceed the engine's argument limit on large documents.
      for (const child of Array.isArray(value) ? value : Object.values(value)) {
        if (typeof child === 'string' || (child !== null && typeof child === 'object')) pending.push(child);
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
 * - no text of the document has a `vert` candidate.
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
  return modelHoldsVertCandidateText(document) ? createVertAliasSession(set) : null;
}
