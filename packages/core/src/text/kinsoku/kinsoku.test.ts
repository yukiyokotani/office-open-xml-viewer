import { describe, it, expect } from 'vitest';
import {
  kinsokuAdjustedSplit,
  crossRunKinsokuRetract,
  resolveKinsokuRules,
  DEFAULT_KINSOKU_RULES,
  WORD_KINSOKU_TABLES,
  wordKinsokuLanguage,
  resolveWordKinsokuRules,
} from './index.js';

// ECMA-376 §17.15.1.58–.60 Japanese line-breaking (kinsoku) tests.
//
// kinsokuAdjustedSplit operates on an array of single code points and a
// proposed split index `splitAt`: chars[0..splitAt) stay on the current line
// (head), chars[splitAt..] overflow to the next line (tail). It retracts the
// split leftwards so the tail never begins with a 行頭禁則 char and the head
// never ends with a 行末禁則 char.

const cp = (s: string): string[] => [...s];

describe('kinsokuAdjustedSplit — line-start-forbidden (行頭禁則 / 追い出し)', () => {
  it('pulls the preceding char down so a line never begins with 、', () => {
    // "あいの、うえ" with a natural break that would put 、 at the tail start.
    // chars: あ(0) い(1) の(2) 、(3) う(4) え(5)
    // raw break after の (splitAt=3) → tail = "、うえ" begins with 、(forbidden).
    const chars = cp('あいの、うえ');
    const adjusted = kinsokuAdjustedSplit(chars, 3, DEFAULT_KINSOKU_RULES);
    // Retract one: split=2 → head="あい", tail="の、うえ" begins with の (legal).
    expect(adjusted).toBe(2);
    expect(chars.slice(0, adjusted).join('')).toBe('あい');
    expect(chars.slice(adjusted).join('')).toBe('の、うえ');
  });

  it('never begins a line with 。', () => {
    // raw break before 。 ⇒ retract.
    const chars = cp('簡潔に。説明');
    // chars: 簡(0)潔(1)に(2)。(3)説(4)明(5); break at 3 → tail begins 。
    const adjusted = kinsokuAdjustedSplit(chars, 3, DEFAULT_KINSOKU_RULES);
    expect(adjusted).toBe(2);
    expect(chars.slice(adjusted).join('').startsWith('。')).toBe(false);
  });

  it('retracts past consecutive forbidden chars', () => {
    // "あ、。い" break at 1 → tail "、。い" forbidden; but break is already 1.
    // Use break at 3: あ(0)、(1)。(2)い(3) — tail "い" legal already.
    // Construct a case where two forbidden chars are at the tail head:
    // break at 2 → tail "。い" forbidden → retract to 1 → tail "、。い" forbidden
    // → retract to 0... but minSplit default 1 floors at 1; still forbidden →
    // fall back to original split (2).
    const chars = cp('あ、。い');
    const adjusted = kinsokuAdjustedSplit(chars, 2, DEFAULT_KINSOKU_RULES);
    // floor reached while still illegal → unrestricted fallback.
    expect(adjusted).toBe(2);
  });
});

describe('kinsokuAdjustedSplit — line-end-forbidden (行末禁則)', () => {
  it('does not leave an opening bracket 「 as the last char of a line', () => {
    // あい「うえ: break at 3 → head "あい「" ends with 「 (forbidden at line end).
    const chars = cp('あい「うえ');
    const adjusted = kinsokuAdjustedSplit(chars, 3, DEFAULT_KINSOKU_RULES);
    // retract to 2 → head "あい", tail "「うえ" (legal: 「 may begin a line).
    expect(adjusted).toBe(2);
    expect(chars.slice(0, adjusted).join('').endsWith('「')).toBe(false);
  });

  it('does not leave （ as the last char of a line', () => {
    const chars = cp('テスト（内容');
    // テ(0)ス(1)ト(2)（(3)内(4)容(5); break at 4 → head ends with （.
    const adjusted = kinsokuAdjustedSplit(chars, 4, DEFAULT_KINSOKU_RULES);
    expect(adjusted).toBe(3);
    expect(chars.slice(0, adjusted).join('').endsWith('（')).toBe(false);
  });
});

describe('kinsokuAdjustedSplit — bounds & no-op cases', () => {
  it('returns splitAt unchanged at the head edge (splitAt<=0)', () => {
    expect(kinsokuAdjustedSplit(cp('、あい'), 0, DEFAULT_KINSOKU_RULES)).toBe(0);
  });

  it('returns splitAt unchanged at the tail edge (splitAt>=len)', () => {
    const chars = cp('あいう');
    expect(kinsokuAdjustedSplit(chars, 3, DEFAULT_KINSOKU_RULES)).toBe(3);
  });

  it('leaves a legal split untouched', () => {
    const chars = cp('あいうえお');
    expect(kinsokuAdjustedSplit(chars, 2, DEFAULT_KINSOKU_RULES)).toBe(2);
  });

  it('pathological all-forbidden run falls back without hanging', () => {
    // Every tail-start is forbidden; must terminate and return the input split.
    const chars = cp('、。、。、。');
    const adjusted = kinsokuAdjustedSplit(chars, 3, DEFAULT_KINSOKU_RULES);
    expect(adjusted).toBe(3); // unrestricted fallback, no infinite loop
  });

  it('allows retraction to an empty head when minSplit=0 (line already has content)', () => {
    // chars: の(0)、(1)あ(2); break at 1 → tail "、あ" forbidden → retract to 0.
    const chars = cp('の、あ');
    const adjusted = kinsokuAdjustedSplit(chars, 1, DEFAULT_KINSOKU_RULES, 0);
    expect(adjusted).toBe(0); // whole run pushed to next line (追い出し)
  });
});

describe('resolveKinsokuRules — §17.15.1.58 toggle', () => {
  it('defaults kinsoku to ON when settings absent', () => {
    expect(resolveKinsokuRules().enabled).toBe(true);
    expect(resolveKinsokuRules(undefined).enabled).toBe(true);
    expect(resolveKinsokuRules({}).enabled).toBe(true);
  });

  it('kinsoku=false (w:val="0") disables', () => {
    const rules = resolveKinsokuRules({ kinsoku: false });
    expect(rules.enabled).toBe(false);
    // When disabled, the split is never adjusted.
    expect(kinsokuAdjustedSplit(cp('あいの、うえ'), 3, rules)).toBe(3);
  });

  it('default sets include the reported start-forbidden chars', () => {
    const rules = resolveKinsokuRules();
    for (const ch of '、。」）') {
      expect(rules.lineStartForbidden.has(ch.codePointAt(0)!)).toBe(true);
    }
  });

  it('default sets include the reported end-forbidden chars', () => {
    const rules = resolveKinsokuRules();
    for (const ch of '「（《') {
      expect(rules.lineEndForbidden.has(ch.codePointAt(0)!)).toBe(true);
    }
  });
});

describe('resolveKinsokuRules — §17.15.1.59/.60 custom sets REPLACE defaults', () => {
  it('custom noLineBreaksBefore replaces the default start set', () => {
    const rules = resolveKinsokuRules({ noLineBreaksBefore: '〇' });
    // The custom char is now start-forbidden...
    expect(rules.lineStartForbidden.has('〇'.codePointAt(0)!)).toBe(true);
    // ...and the default 、 is NO LONGER forbidden (replaced, not extended).
    expect(rules.lineStartForbidden.has('、'.codePointAt(0)!)).toBe(false);
    // So a break leaving 、 at line start is now legal (not retracted).
    expect(kinsokuAdjustedSplit(cp('あいの、うえ'), 3, rules)).toBe(3);
    // But a break leaving 〇 at line start IS retracted.
    expect(kinsokuAdjustedSplit(cp('あい〇うえ'), 2, rules)).toBe(1);
  });

  it('custom noLineBreaksAfter replaces the default end set', () => {
    const rules = resolveKinsokuRules({ noLineBreaksAfter: '＠' });
    expect(rules.lineEndForbidden.has('＠'.codePointAt(0)!)).toBe(true);
    expect(rules.lineEndForbidden.has('「'.codePointAt(0)!)).toBe(false);
  });

  it('empty custom set is a legitimate replacement (disables that direction)', () => {
    const rules = resolveKinsokuRules({ noLineBreaksBefore: '' });
    expect(rules.lineStartForbidden.size).toBe(0);
    expect(kinsokuAdjustedSplit(cp('あいの、うえ'), 3, rules)).toBe(3);
  });
});

describe('crossRunKinsokuRetract — cross-run 行頭禁則 (追い出し across segments)', () => {
  const R = DEFAULT_KINSOKU_RULES;

  it('pulls the last grapheme down so the next line does not begin with 、', () => {
    // current line last segment "…を表", overflowing run begins "、". Pull 表.
    expect(crossRunKinsokuRetract(cp('を表'), R, 0)).toBe(1);
  });

  it('does not retract below minKeep (single-char-only segment stays put)', () => {
    // last segment is "5" alone and is the line's only segment → minKeep 1.
    expect(crossRunKinsokuRetract(cp('5'), R, 1)).toBe(0);
  });

  it('may empty a non-final segment (minKeep 0) — pulls its single char', () => {
    expect(crossRunKinsokuRetract(cp('5'), R, 0)).toBe(1);
  });

  it('never orphans a whitespace at the next line start — pulls more', () => {
    // last chars "A " → k=1 would put a space at line start; pull "A " (k=2).
    expect(crossRunKinsokuRetract(cp('A '), R, 0)).toBe(2);
  });

  it('keeps pulling past a char that is itself line-start-forbidden', () => {
    // last char 。 is start-forbidden → leading with it just moves the problem;
    // pull "あ。" so あ leads the next line.
    expect(crossRunKinsokuRetract(cp('あ。'), R, 0)).toBe(2);
  });

  it('does not leave the current line ending on a line-end-forbidden opener', () => {
    // retracting just "x" would dangle 「 at the current line end → pull "「x".
    expect(crossRunKinsokuRetract(cp('「x'), R, 0)).toBe(2);
  });

  it('returns 0 when kinsoku is disabled', () => {
    expect(crossRunKinsokuRetract(cp('を表'), resolveKinsokuRules({ kinsoku: false }), 0)).toBe(0);
  });

  it('returns 0 when no legal non-whitespace retraction exists within minKeep', () => {
    // only a trailing space available and minKeep forbids pulling the rest.
    expect(crossRunKinsokuRetract(cp('X '), R, 1)).toBe(0);
  });
});

describe('WORD_KINSOKU_TABLES / resolveWordKinsokuRules', () => {
  const has = (set: ReadonlySet<number> | undefined, text: string) =>
    [...text].every((ch) => set?.has(ch.codePointAt(0)!) === true);
  const lacks = (set: ReadonlySet<number> | undefined, text: string) =>
    [...text].every((ch) => set?.has(ch.codePointAt(0)!) !== true);

  it('carries each language table', () => {
    const sizes = Object.fromEntries(Object.entries(WORD_KINSOKU_TABLES)
      .map(([lang, table]) => [lang, [[...table.start].length, [...table.end].length]]));
    expect(sizes).toEqual({
      'ja-JP': [53, 22], 'zh-CN': [64, 25], 'zh-TW': [64, 28], 'ko-KR': [36, 22],
    });
    expect(WORD_KINSOKU_TABLES['ja-JP'].start).toContain('◽◾');
    // Small kana and the long-vowel mark may begin a line in every table.
    for (const table of Object.values(WORD_KINSOKU_TABLES)) {
      expect(lacks(new Set([...table.start].map((ch) => ch.codePointAt(0)!)), 'ぁぃゃゅょっァャッー')).toBe(true);
    }
  });

  it('selects the language case-insensitively and falls back to ja-JP', () => {
    expect(wordKinsokuLanguage('zh-tw')).toBe('zh-TW');
    expect(wordKinsokuLanguage('ZH-CN')).toBe('zh-CN');
    expect(wordKinsokuLanguage('ko-kr')).toBe('ko-KR');
    for (const tag of [undefined, '', 'en-US', 'de-DE', 'zh-HK', 'ja']) expect(wordKinsokuLanguage(tag)).toBe('ja-JP');
  });

  it('resolves the per-character and spaced sets', () => {
    const ja = resolveWordKinsokuRules({});
    expect(ja.enabled).toBe(true);
    expect(has(ja.lineStartForbidden, '、。)%¢')).toBe(true);
    expect(lacks(ja.lineStartForbidden, 'ゃー•')).toBe(true);
    expect(has(ja.spacedLineStartForbidden, ')%')).toBe(true);
    expect(has(ja.spacedLineEndForbidden, '($「')).toBe(true);
    // Shared per language and switch.
    expect(resolveWordKinsokuRules({ eastAsiaLanguage: 'ja-jp' })).toBe(ja);
    expect(resolveWordKinsokuRules({ kinsoku: false }).enabled).toBe(false);
  });

  it('applies the Korean table between characters and across spaces', () => {
    const ko = resolveWordKinsokuRules({ eastAsiaLanguage: 'ko-kr' });
    expect(has(ko.lineStartForbidden, ')）')).toBe(true);
    expect(lacks(ko.lineStartForbidden, '、。')).toBe(true);
    expect(has(ko.lineEndForbidden, '(（')).toBe(true);
    expect(has(ko.spacedLineStartForbidden, ')')).toBe(true);
  });

  it('replaces a direction with the custom table of the selected language only', () => {
    const custom = resolveWordKinsokuRules({ noLineBreaksBefore: [{ lang: 'ja-JP', val: '」' }] });
    expect([...custom.spacedLineStartForbidden!]).toEqual(['」'.codePointAt(0)]);
    expect([...custom.lineStartForbidden]).toEqual(['」'.codePointAt(0)]);
    expect(has(custom.spacedLineEndForbidden, '(「')).toBe(true);
    expect(resolveWordKinsokuRules({ noLineBreaksBefore: [{ lang: 'en-US', val: '」' }] }))
      .toBe(resolveWordKinsokuRules({}));
    expect(resolveWordKinsokuRules({ noLineBreaksBefore: [{ val: '」' }] })).toBe(resolveWordKinsokuRules({}));
    const empty = resolveWordKinsokuRules({ noLineBreaksAfter: [{ lang: 'ja-jp', val: '' }] });
    expect(empty.lineEndForbidden.size).toBe(0);
    const korean = resolveWordKinsokuRules({ eastAsiaLanguage: 'ko-KR', noLineBreaksBefore: [{ lang: 'ko-KR', val: '」' }] });
    expect([...korean.lineStartForbidden]).toEqual(['」'.codePointAt(0)]);
    expect([...korean.spacedLineStartForbidden!]).toEqual(['」'.codePointAt(0)]);
  });
});
