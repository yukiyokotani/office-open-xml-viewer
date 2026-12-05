// Internal streaming adapter: intentionally excluded from the package root API.
export {
  ScriptPreloadAccumulator,
  containsHanScript,
  containsCjkScript,
  cjkPaintFaceNames,
  fallbackScriptsOf,
  promoteScriptFallbacks,
} from '../fonts/scripts.js';
export type { CjkLang, FallbackScript } from '../fonts/scripts.js';
