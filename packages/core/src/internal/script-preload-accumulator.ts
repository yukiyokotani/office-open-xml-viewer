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
} from '../fonts/scripts.js';
export type { CjkLang, FallbackScript, FallbackFamilyStack, ScriptFallbackGroup } from '../fonts/scripts.js';
