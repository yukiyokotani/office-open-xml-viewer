// Internal streaming adapter: intentionally excluded from the package root API.
export {
  ScriptPreloadAccumulator,
  containsHanScript,
  containsCjkScript,
  cjkPaintFaceNames,
  fallbackScriptsOf,
  fallbackFamilyList,
  cjkFallbackGroup,
  nonCjkFallbackGroups,
  LATIN_GENERIC_FACES,
} from '../fonts/scripts.js';
export type { CjkLang, FallbackScript, FallbackFamilyStack, ScriptFallbackGroup } from '../fonts/scripts.js';
