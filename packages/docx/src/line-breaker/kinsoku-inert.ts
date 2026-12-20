import { containsSeaScript, isCjkBreakChar, type KinsokuRules } from '@silurus/ooxml-core';
import { WORD_TOP_LINE_COMPRESSED_PUNCTUATION, wordMayBeOverflowPunctuation } from '../layout/line-compatibility.js';
import type { LayoutSeg } from './model.js';

/** Letters, marks, digits and U+0020: no other character is read alike by
 * both rule sets (punctuation and symbols are left to the layout). */
const INERT_CANDIDATE_RE = /^[\p{L}\p{M}\p{N} ]$/u;

/** Every code point one rule set names in any of its tables. */
const ruleMembers = new WeakMap<KinsokuRules, ReadonlySet<number>>();

function membersOf(rules: KinsokuRules): ReadonlySet<number> {
  let members = ruleMembers.get(rules);
  if (members === undefined) {
    members = new Set([
      ...rules.lineStartForbidden, ...rules.lineEndForbidden,
      ...(rules.spacedLineStartForbidden ?? []), ...(rules.spacedLineEndForbidden ?? []),
    ]);
    ruleMembers.set(rules, members);
  }
  return members;
}

/** Characters already judged inert, by code point (bounded by the scalars a
 * document uses). */
const inertScalars = new Map<number, boolean>();

/** A character no layout rule outside the kinsoku tables reads: a letter,
 * mark or digit that has no per-character break opportunity, no
 * WORD_OVERFLOW_PUNCTUATION hang and no WORD_TOP_LINE_PUNCTUATION_COMPRESSION
 * in any language. */
function inertScalar(character: string): boolean {
  const cp = character.codePointAt(0)!;
  let inert = inertScalars.get(cp);
  if (inert === undefined) {
    inert = INERT_CANDIDATE_RE.test(character) && !isCjkBreakChar(cp)
      && !wordMayBeOverflowPunctuation(character) && !WORD_TOP_LINE_COMPRESSED_PUNCTUATION.has(character);
    inertScalars.set(cp, inert);
  }
  return inert;
}

/** WORD_KINSOKU_TABLES library policy: whether the per-language tables lay
 * `segments` out as the established rules do, so that no line of them
 * needs the established rules' second layout. `rules` are every rule set
 * in force for the paragraph under either (the tables, the established
 * table, custom §17.15.1.58/59 sets and the document's rules alike). The
 * text holds no member of any of them, and only characters no other
 * kinsoku-dependent rule reads (inertScalar); no dictionary-broken South
 * East Asian text; and where a word glued across runs could move down to an
 * earlier break opportunity (retractLeadingKinsoku, under the tables only)
 * there is none: no U+0020 and no item that is not text. */
export function kinsokuTablesInert(
  segments: readonly LayoutSeg[],
  rules: readonly (KinsokuRules | undefined)[],
): boolean {
  const members = [...new Set(rules.filter((rule): rule is KinsokuRules => rule !== undefined))].map(membersOf);
  let glued = false;
  let opportunity = false;
  for (const segment of segments) {
    if (!('text' in segment)) {
      opportunity = true;
    } else {
      for (const character of segment.text) {
        if (!inertScalar(character)) return false;
        const cp = character.codePointAt(0)!;
        if (members.some((set) => set.has(cp))) return false;
      }
      if (containsSeaScript(segment.text)) return false;
      glued ||= segment.joinPrev === true && segment.hardJoinPrev !== true;
      opportunity ||= segment.text.includes(' ');
    }
    if (glued && opportunity) return false;
  }
  return true;
}
