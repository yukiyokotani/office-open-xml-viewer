// ECMA-376 §17.15.1.58–.60 Japanese line-breaking (kinsoku) engine.
// Package-agnostic: operates on code points and split indices only.
export type { KinsokuRules, WordKinsokuLanguage, WordKinsokuTable, WordKinsokuCustomTable } from './rules.js';
export {
  resolveKinsokuRules, DEFAULT_KINSOKU_RULES, WORD_KINSOKU_TABLES, wordKinsokuLanguage, resolveWordKinsokuRules,
} from './rules.js';
export { kinsokuAdjustedSplit, crossRunKinsokuRetract } from './split.js';
