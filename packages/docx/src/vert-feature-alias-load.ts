import { activeFontSet, prepareVertFeatureAliases, type VertFeatureAliases } from '@silurus/ooxml-core';
import type { LayoutSourceStore } from './layout/layout-source-store.js';

/**
 * Main mode: register the OpenType `vert` aliases of the embedded faces a
 * vertical document holds (core fonts/vert-feature-aliases.ts), before layout
 * so the vertical glyph probe and paint see the same faces. Only embedded
 * faces registered with `vertAliasSources` (embedded-fonts.ts) are aliased;
 * every other face keeps the element route, which is why such a document is
 * still laid out on the main thread (vertical-render-capability.ts).
 */
export async function prepareDocumentVertAliases(
  source: LayoutSourceStore,
  embeddedFaces: readonly FontFace[],
): Promise<VertFeatureAliases | null> {
  if (!source.requiresDomVerticalGlyphLayout || embeddedFaces.length === 0) return null;
  return prepareVertFeatureAliases(activeFontSet(), embeddedFaces);
}
