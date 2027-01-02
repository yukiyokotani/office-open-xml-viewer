import type { containerText } from '@silurus/ooxml-core';
import { layoutOptionsForRender } from './layout/options.js';
import { layoutSourceStoreOf, layoutVariantStoreOf } from './layout/runtime-state.js';
import { sourceKey } from './layout/source-key.js';
import { reviewProjectionIndexForDocument, textRunGeometryForPage } from './layout/text-index.js';
import { joinRunRects, runOverlayRects, runTextVisible } from './overlay-geometry.js';
import { visiblePieces } from './run-clip.js';
import { textRunsForPage } from './text-run-projection.js';

/** What places.ts uses of the layout. That module is loaded with the first
 * marks; if it imported these itself, the bundler would take their modules out
 * of the entry's chunk into several shared ones, which costs every user of the
 * entry more than these names. */
export const placeLayoutAccess = {
  joinRunRects, layoutOptionsForRender, layoutSourceStoreOf, layoutVariantStoreOf, reviewProjectionIndexForDocument,
  runOverlayRects, runTextVisible, sourceKey, textRunGeometryForPage, textRunsForPage, visiblePieces,
};

/** The reader of quoted text comes from the viewer, as search is no part of the
 * document's chunk. */
export type PlaceLayoutAccess = typeof placeLayoutAccess & { containerText: typeof containerText };
