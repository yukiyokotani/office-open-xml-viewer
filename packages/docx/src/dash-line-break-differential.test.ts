import { describe, expect, it } from 'vitest';
import {
  DEFAULT_KINSOKU_RULES, graphemeClusterOffsets, lineBreakClass, resolveKinsokuRules, resolveWordKinsokuRules,
  type KinsokuRules,
} from '@silurus/ooxml-core';
import { buildSegments, uax14SeamJoins } from './line-breaker/segment-builder.js';
import { seamLeadForbidden } from './line-breaker/kinsoku.js';
import type { LayoutSeg } from './line-breaker/model.js';
import type { DocRun } from './types.js';

// WORD_DASH_LINE_BREAKS only adds break opportunities. Over seeded random
// dash texts, run partitions and kinsoku rules (per-language tables, custom
// tables naming dashes, established and concatenated custom tables, kinsoku
// off) the built segments must keep every opportunity of the established
// U+002D classification (ECMA-376 §17.3.3.18: after U+002D between word
// characters, LB21a kept, never at an authored joiner) and must glue no seam
// beside a dash that the established classification or a rule independent of
// dashes (UAX #14 seam pairs, LB13 and kinsoku seam glue) leaves breakable.

const ALPHABET = ['a', 'b', '1', '-', '-', '-', '\u2013', '\u2014', ' ', ')', '(', '/', '>', '_', ',', '"',
  '\u05d0', '\u6f22', '\u{20BB7}', '\u200d', '\u0301', '\u00a0'];
const DASHES = new Set(['-', '\u2013', '\u2014']);

const RULES: readonly (readonly [string, KinsokuRules | undefined])[] = [
  ['ja-JP', resolveWordKinsokuRules({ eastAsiaLanguage: 'ja-JP' })],
  ['zh-CN', resolveWordKinsokuRules({ eastAsiaLanguage: 'zh-CN' })],
  ['ko-KR', resolveWordKinsokuRules({ eastAsiaLanguage: 'ko-KR' })],
  ['kinsoku off', resolveWordKinsokuRules({ eastAsiaLanguage: 'ja-JP', kinsoku: false })],
  ['custom end', resolveWordKinsokuRules({ eastAsiaLanguage: 'ja-JP',
    noLineBreaksAfter: [{ lang: 'ja-JP', val: '\u2013\u2014-' }] })],
  ['custom start', resolveWordKinsokuRules({ eastAsiaLanguage: 'zh-CN',
    noLineBreaksBefore: [{ lang: 'zh-CN', val: '\u2013\u2014-ab1' }] })],
  ['established', resolveKinsokuRules()],
  ['established custom', resolveKinsokuRules({ noLineBreaksAfter: '\u2013\u2014-', noLineBreaksBefore: '-\u2013ab' })],
  ['none', undefined],
];

function random(seed: number): () => number {
  let state = seed;
  return () => (state = (Math.imul(state, 1664525) + 1013904223) >>> 0) / 2 ** 32;
}

const textRun = (text: string, bold: boolean) => ({
  type: 'text', text, bold, italic: false, underline: false, strikethrough: false, fontSize: 12,
  color: null, fontFamily: 'serif', isLink: false, background: null, vertAlign: null,
}) as unknown as DocRun;

/** Paragraph offsets at which the segments allow a break, and those they glue. */
function boundaries(segments: readonly LayoutSeg[]) {
  const opportunities = new Set<number>();
  const glued = new Set<number>();
  const seams: { offset: number; previous: string; current: string }[] = [];
  let offset = 0;
  let previous: string | undefined;
  for (const segment of segments) {
    if (!('text' in segment)) throw new Error('text only');
    if (offset > 0) {
      if (segment.joinPrev || segment.hardJoinPrev) glued.add(offset); else opportunities.add(offset);
      seams.push({ offset, previous: previous!, current: segment.text });
    }
    const window = segment.explicitBreaks;
    if (window) for (let i = window.start; i < window.end; i++) opportunities.add(offset + window.offsets[i]! - window.origin);
    offset += segment.text.length;
    previous = segment.text;
  }
  return { opportunities, glued, seams };
}

/** The established U+002D classification of `text`: its opportunities and
 * the ends of the other U+002D clusters. */
function establishedHyphens(text: string) {
  const ends = [...graphemeClusterOffsets(text), text.length];
  const opportunities = new Set<number>();
  const refused = new Set<number>();
  const word = (cp: number | undefined) => cp !== undefined && ['AL', 'HL', 'NU'].includes(lineBreakClass(cp));
  let base: number | undefined;
  let cursor = 0;
  for (const scalar of text) {
    const cp = scalar.codePointAt(0)!;
    const end = ends.find(offset => offset > cursor)!;
    if (scalar === '-' && end < text.length) {
      const after = text.codePointAt(end)!;
      const accepted = word(base) && word(after) && text.codePointAt(end - 1) !== 0x200d
        && !(lineBreakClass(base!) === 'HL' && lineBreakClass(after) !== 'HL')
        && text[end - 1] !== '\u00a0' && text[end] !== '\u00a0';
      (accepted ? opportunities : refused).add(end);
    }
    if (!['CM', 'ZWJ'].includes(lineBreakClass(cp))) base = cp;
    cursor += scalar.length;
  }
  return { opportunities, refused };
}

describe('WORD_DASH_LINE_BREAKS adds opportunities only', () => {
  it('keeps the established U+002D opportunities and adds no glue beside a dash', () => {
    const next = random(2545);
    let checked = 0;
    for (let sample = 0; sample < 600; sample++) {
      const length = 2 + Math.floor(next() * 12);
      let text = '';
      for (let i = 0; i < length; i++) text += ALPHABET[Math.floor(next() * ALPHABET.length)];
      if (![...text].some(ch => DASHES.has(ch))) continue;
      const parts: string[] = [];
      let current = '';
      for (const ch of text) {
        if (current && next() < 0.35) { parts.push(current); current = ''; }
        current += ch;
      }
      parts.push(current);
      const established = establishedHyphens(text);
      for (const split of [[text], parts]) for (const [name, kinsoku] of RULES) {
        const label = `${name} ${JSON.stringify(split)}`;
        const segments = buildSegments(split.map((part, index) => textRun(part, index % 2 === 1)),
          { pageIndex: 0, totalPages: 1, ...(kinsoku ? { kinsoku } : {}) });
        const { opportunities, glued, seams } = boundaries(segments);
        const seamRules = kinsoku?.enabled && kinsoku.spacedLineStartForbidden !== undefined ? kinsoku : DEFAULT_KINSOKU_RULES;
        // The LB13 and kinsoku seam glue decides a seam after any hyphen.
        const seamGlue = (offset: number) => seams.some(seam => seam.offset === offset
          && seamLeadForbidden(seam.current.codePointAt(0)!, seamRules));
        for (const offset of established.opportunities) {
          expect(opportunities.has(offset) || seamGlue(offset), `${label} @${offset}`).toBe(true);
        }
        for (const { offset, previous, current } of seams) {
          if (!glued.has(offset)) continue;
          const before = text[offset - 1]!;
          const lead = current.codePointAt(0)!;
          if (!DASHES.has(before) && !DASHES.has(current[0]!)) continue;
          const independent = /\s$/u.test(previous) || /^\s/u.test(current)
            || seamLeadForbidden(lead, seamRules)
            || uax14SeamJoins(previous, current, [...previous].at(-1)?.codePointAt(0))
            || established.refused.has(offset)
            || before === '\u00a0' || current[0] === '\u00a0' || lineBreakClass(lead) === 'CM' || lead === 0x200d;
          expect(independent, `${label} glues @${offset}`).toBe(true);
        }
        checked++;
      }
    }
    expect(checked).toBeGreaterThan(5000);
  });
});
