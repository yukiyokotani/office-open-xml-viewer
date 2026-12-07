// Browser acceptance (tests/visual/vertical-vert-aliases.spec.ts) loads this
// through Vite's `/src` bridge: the production session, probe and measuring
// operations a main-mode vertical document uses.
export {
  bindVertAliasSession,
  createVertAliasSession,
  measureVerticalVertGlyph,
  registerEmbeddedFonts,
  unregisterEmbeddedFonts,
  vertAliasRouteApplies,
  verticalVertGlyphReachable,
} from '@silurus/ooxml-core';
