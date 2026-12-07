// Browser acceptance (tests/visual/vertical-vert-feature.spec.ts) loads this
// through Vite's `/src` bridge: the production registration and alias
// operations a main-mode vertical document uses, with the vertical draw path.
export { prepareVertFeatureAliases, registerEmbeddedFonts, unregisterEmbeddedFonts } from '@silurus/ooxml-core';
export { drawVerticalRun, verticalVertGlyphReachable } from '../vertical-text.js';
