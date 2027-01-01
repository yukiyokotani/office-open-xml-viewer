import { describe, it, expect } from 'vitest';
import {
  fallbackScriptsOf,
  fallbackFamilyList,
  LATIN_GENERIC_FACES,
  isComplexScriptCodePoint,
  cjkFallbackChain,
  cjkPaintFaceNames,
  NON_CJK_SANS_FALLBACKS,
  NON_CJK_SERIF_FALLBACKS,
  ScriptPreloadAccumulator,
  scriptPreloadNamesForText,
} from './scripts.js';

/** The library fallback vocabulary: every family a renderer stack may append
 *  for a script (CJK chains, non-CJK Notos, Arabic Notos). */
const LIBRARY_FALLBACK_FAMILIES = new Set([
  ...(['kr', 'sc', 'tc', 'hk', 'jp'] as const).flatMap((lang) =>
    [...cjkFallbackChain(lang, 'sans'), ...cjkFallbackChain(lang, 'serif')]),
  ...NON_CJK_SANS_FALLBACKS, ...NON_CJK_SERIF_FALLBACKS,
  'Noto Naskh Arabic', 'Noto Sans Arabic',
]);

/** Assert every demanded fallback name belongs to the library vocabulary. */
function assertResolvable(names: string[]): void {
  for (const n of names) {
    expect(LIBRARY_FALLBACK_FAMILIES.has(n), `${n} is not a library fallback family`).toBe(true);
  }
}

describe('cjkFallbackChain — language-specific Noto CJK ordering', () => {
  it('places the matching Noto CJK first (sans)', () => {
    expect(cjkFallbackChain('kr', 'sans')[0]).toBe('Noto Sans KR');
    expect(cjkFallbackChain('sc', 'sans')[0]).toBe('Noto Sans SC');
    expect(cjkFallbackChain('tc', 'sans')[0]).toBe('Noto Sans TC');
    expect(cjkFallbackChain('jp', 'sans')[0]).toBe('Noto Sans JP');
    expect(cjkFallbackChain('hk', 'sans')[0]).toBe('Noto Sans HK');
  });

  it('does not add HK to non-HK fallback chains', () => {
    for (const lang of ['kr', 'sc', 'tc', 'jp'] as const) {
      expect(cjkFallbackChain(lang, 'sans')).not.toContain('Noto Sans HK');
      expect(cjkFallbackChain(lang, 'serif')).not.toContain('Noto Serif HK');
    }
  });

  it('places the matching Noto CJK first (serif)', () => {
    expect(cjkFallbackChain('kr', 'serif')[0]).toBe('Noto Serif KR');
    expect(cjkFallbackChain('sc', 'serif')[0]).toBe('Noto Serif SC');
    expect(cjkFallbackChain('tc', 'serif')[0]).toBe('Noto Serif TC');
    expect(cjkFallbackChain('jp', 'serif')[0]).toBe('Noto Serif JP');
  });

  it('does not invent or substitute a Google Fonts serif family for HK', () => {
    expect(cjkFallbackChain('hk', 'serif')).toEqual([]);
  });

  it('includes the other CJK languages after the matching one (so shared Han still resolves)', () => {
    const kr = cjkFallbackChain('kr', 'sans');
    expect(kr).toContain('Noto Sans JP');
    expect(kr).toContain('Noto Sans SC');
    expect(kr.indexOf('Noto Sans KR')).toBeLessThan(kr.indexOf('Noto Sans JP'));
  });
});

describe('non-CJK fallback constants', () => {
  it('sans chain covers Cyrillic (Noto Sans), Thai, Devanagari, Hebrew', () => {
    expect(NON_CJK_SANS_FALLBACKS).toContain('Noto Sans');
    expect(NON_CJK_SANS_FALLBACKS).toContain('Noto Sans Thai');
    expect(NON_CJK_SANS_FALLBACKS).toContain('Noto Sans Devanagari');
    expect(NON_CJK_SANS_FALLBACKS).toContain('Noto Sans Hebrew');
  });

  it('serif chain covers Cyrillic (Noto Serif) and Hebrew', () => {
    expect(NON_CJK_SERIF_FALLBACKS).toContain('Noto Serif');
    expect(NON_CJK_SERIF_FALLBACKS).toContain('Noto Serif Hebrew');
  });
});

describe('library fallback families', () => {
  it('has no HK serif fallback family', () => {
    expect(LIBRARY_FALLBACK_FAMILIES.has('Noto Serif HK')).toBe(false);
    expect(cjkFallbackChain('hk', 'serif')).toEqual([]);
  });

  it('preloads only the available HK sans family for shared Han text', () => {
    expect(scriptPreloadNamesForText(['香港'], 'hk')).toEqual(['Noto Sans HK']);
  });
});

describe('scriptPreloadNamesForText — script-aware preload set from document text', () => {
  it('returns nothing for empty / no text', () => {
    expect(scriptPreloadNamesForText([], null)).toEqual([]);
    expect(scriptPreloadNamesForText([''], null)).toEqual([]);
  });

  it('returns ZERO CJK/script names for pure Latin (ASCII + Latin-1)', () => {
    const out = scriptPreloadNamesForText(['Hello, World!', 'café résumé'], null);
    expect(out).toEqual([]);
  });

  it('detects Japanese (Hiragana/Katakana) → Noto Sans/Serif JP', () => {
    const out = scriptPreloadNamesForText(['こんにちは カタカナ'], null);
    expect(out).toEqual(['Noto Sans JP', 'Noto Serif JP']);
    assertResolvable(out);
  });

  it('detects Korean (Hangul) → Noto Sans/Serif KR', () => {
    const out = scriptPreloadNamesForText(['안녕하세요'], null);
    expect(out).toEqual(['Noto Sans KR', 'Noto Serif KR']);
    assertResolvable(out);
  });

  it('Han only with cjkLang hint sc → uses the hint', () => {
    const out = scriptPreloadNamesForText(['汉字测试'], 'sc');
    expect(out).toEqual(['Noto Sans SC', 'Noto Serif SC']);
  });

  it('Han only with no hint → defaults to jp', () => {
    const out = scriptPreloadNamesForText(['漢字'], null);
    expect(out).toEqual(['Noto Sans JP', 'Noto Serif JP']);
  });

  it('Han + Hangul → Hangul sets kr; Han resolves to the kr face (no JP emitted)', () => {
    const out = scriptPreloadNamesForText(['한국어 漢字'], 'jp');
    expect(out).toEqual(['Noto Sans KR', 'Noto Serif KR']);
  });

  it('Han + Kana → Kana sets jp even with sc hint', () => {
    const out = scriptPreloadNamesForText(['ひらがな 漢字'], 'sc');
    expect(out).toEqual(['Noto Sans JP', 'Noto Serif JP']);
  });

  it('Hangul + Kana → both KR and JP faces', () => {
    const out = scriptPreloadNamesForText(['한국 ひらがな'], null);
    expect(out).toContain('Noto Sans KR');
    expect(out).toContain('Noto Serif KR');
    expect(out).toContain('Noto Sans JP');
    expect(out).toContain('Noto Serif JP');
    assertResolvable(out);
  });

  it('detects Arabic → Noto Naskh Arabic + Noto Sans Arabic', () => {
    const out = scriptPreloadNamesForText(['مرحبا بالعالم'], null);
    expect(out).toContain('Noto Naskh Arabic');
    expect(out).toContain('Noto Sans Arabic');
  });

  it('detects Thai → Noto Sans Thai', () => {
    const out = scriptPreloadNamesForText(['สวัสดี'], null);
    expect(out).toEqual(['Noto Sans Thai']);
    assertResolvable(out);
  });

  it('detects Hebrew → Noto Sans/Serif Hebrew', () => {
    const out = scriptPreloadNamesForText(['שלום עולם'], null);
    expect(out).toContain('Noto Sans Hebrew');
    expect(out).toContain('Noto Serif Hebrew');
    assertResolvable(out);
  });

  it('detects Devanagari → Noto Sans Devanagari', () => {
    const out = scriptPreloadNamesForText(['नमस्ते'], null);
    expect(out).toEqual(['Noto Sans Devanagari']);
    assertResolvable(out);
  });

  it('detects Cyrillic → Noto Sans/Serif (which cover Cyrillic)', () => {
    const out = scriptPreloadNamesForText(['Привет мир'], null);
    expect(out).toEqual(['Noto Sans', 'Noto Serif']);
    assertResolvable(out);
  });

  it('detects Greek → Noto Sans/Serif', () => {
    const out = scriptPreloadNamesForText(['Γειά σου'], null);
    expect(out).toEqual(['Noto Sans', 'Noto Serif']);
  });

  it('mixed CJK (Japanese) + Arabic + Cyrillic', () => {
    const out = scriptPreloadNamesForText(['日本語 العربية Кириллица'], null);
    expect(out).toContain('Noto Sans JP');
    expect(out).toContain('Noto Serif JP');
    expect(out).toContain('Noto Naskh Arabic');
    expect(out).toContain('Noto Sans Arabic');
    expect(out).toContain('Noto Sans');
    expect(out).toContain('Noto Serif');
  });

  it('handles astral Han (U+20000+) via codePointAt', () => {
    const out = scriptPreloadNamesForText(['\u{20089}'], null);
    expect(out).toEqual(['Noto Sans JP', 'Noto Serif JP']);
  });

  it('is deterministic: same text yields the same set regardless of chunking', () => {
    const a = scriptPreloadNamesForText(['日本語 العربية'], null);
    const b = scriptPreloadNamesForText(['日本', '語 ', 'العربية'], null);
    expect([...a].sort()).toEqual([...b].sort());
  });

  it('every returned name is a library fallback family (CJK + Cyrillic + scripts)', () => {
    const out = scriptPreloadNamesForText(['漢字 Привет สวัสดी नमस्ते שלום'], null);
    assertResolvable(out);
  });
});

describe('ScriptPreloadAccumulator — incremental script facts', () => {
  it('is exactly equivalent to one-shot collection across incremental feeds', () => {
    const chunks = ['漢字', '한국어', 'ひらがな', ' العربية', ' Привет'];
    const accumulator = new ScriptPreloadAccumulator('sc');
    for (const chunk of chunks) accumulator.addText([chunk]);
    expect(accumulator.names()).toEqual(scriptPreloadNamesForText(chunks, 'sc'));
  });

  it('preserves document-wide Han/Kana/Hangul interaction', () => {
    const accumulator = new ScriptPreloadAccumulator('sc');
    accumulator.addText(['漢']);
    expect(accumulator.names()).toEqual(['Noto Sans SC', 'Noto Serif SC']);
    accumulator.addText(['한']);
    expect(accumulator.names()).toEqual(['Noto Sans KR', 'Noto Serif KR']);
    accumulator.addText(['か']);
    expect(accumulator.names()).toEqual([
      'Noto Sans KR', 'Noto Serif KR', 'Noto Sans JP', 'Noto Serif JP',
    ]);
  });

  it('handles empty feeds and split chunks deterministically', () => {
    const accumulator = new ScriptPreloadAccumulator(null);
    accumulator.addText([]);
    accumulator.addText(['']);
    accumulator.addText(['\uD840']);
    accumulator.addText(['\uDC89']);
    // A surrogate pair split across chunks is not a code point in either chunk;
    // callers feed rendered strings, so chunk boundaries are semantically real.
    expect(accumulator.names()).toEqual([]);
    accumulator.addText(['\uD840\uDC89']);
    expect(accumulator.names()).toEqual(['Noto Sans JP', 'Noto Serif JP']);
    expect(accumulator.names()).toEqual(accumulator.names());
  });

  it('clones script state without coupling later incremental feeds', () => {
    const original = new ScriptPreloadAccumulator('sc');
    original.addText(['漢']);
    const candidate = original.clone();
    candidate.addText(['한']);
    expect(original.names()).toEqual(['Noto Sans SC', 'Noto Serif SC']);
    expect(candidate.names()).toEqual(['Noto Sans KR', 'Noto Serif KR']);
  });
});

describe('isComplexScriptCodePoint — §17.3.2.26 cs-axis blocks', () => {
  const cp = (s: string) => s.codePointAt(0) as number;
  it('classifies RTL/complex scripts as complex', () => {
    expect(isComplexScriptCodePoint(cp('א'))).toBe(true); // Hebrew U+05D0
    expect(isComplexScriptCodePoint(cp('ع'))).toBe(true); // Arabic U+0639
    expect(isComplexScriptCodePoint(cp('ܐ'))).toBe(true); // Syriac U+0710
    expect(isComplexScriptCodePoint(cp('ޱ'))).toBe(true); // Thaana U+07B1
    expect(isComplexScriptCodePoint(0xfdf2)).toBe(true); // Arabic Presentation Forms-A
    expect(isComplexScriptCodePoint(0xfe8e)).toBe(true); // Arabic Presentation Forms-B
    expect(isComplexScriptCodePoint(0x1ee00)).toBe(true); // Arabic Math (Plane-1)
  });
  it('classifies Latin / digits / punctuation / CJK as NOT complex', () => {
    expect(isComplexScriptCodePoint(cp('A'))).toBe(false);
    expect(isComplexScriptCodePoint(cp('5'))).toBe(false);
    expect(isComplexScriptCodePoint(cp('.'))).toBe(false);
    expect(isComplexScriptCodePoint(cp('あ'))).toBe(false); // Hiragana
    expect(isComplexScriptCodePoint(cp('漢'))).toBe(false); // Han
    expect(isComplexScriptCodePoint(cp('가'))).toBe(false); // Hangul
  });
});

describe('cjkPaintFaceNames', () => {
  it('names the chain heads the paint stack selects for CJK text', () => {
    expect(cjkPaintFaceNames('sc', '漢')).toEqual(['Noto Sans SC', 'Noto Serif SC']);
    // The faces of a script's own language follow the heads.
    expect(cjkPaintFaceNames('sc', 'かな')).toEqual(['Noto Sans SC', 'Noto Serif SC', 'Noto Sans JP', 'Noto Serif JP']);
    expect(cjkPaintFaceNames('jp', '한')).toEqual(['Noto Sans JP', 'Noto Serif JP', 'Noto Sans KR', 'Noto Serif KR']);
    expect(cjkPaintFaceNames('hk', '漢')).toEqual(['Noto Sans HK']);
    expect(cjkPaintFaceNames('kr', 'abc')).toEqual([]);
    expect(cjkPaintFaceNames(null, '漢')).toEqual([]);
  });
});

describe('fallbackFamilyList — order a stack by the text it paints', () => {
  const stack = {
    lead: ['Face', 'Noto Serif'],
    generic: 'serif',
    after: [
      { script: 'hebrew' as const, families: ['Noto Serif Hebrew'] },
      { script: 'cjk' as const, families: ['Noto Serif JP', 'Noto Serif KR'] },
      { script: 'arabic' as const, families: ['Noto Naskh Arabic', 'Noto Sans Arabic'] },
    ],
  };
  const latin = '"Face", "Noto Serif", serif, "Noto Serif Hebrew", "Noto Serif JP", "Noto Serif KR", "Noto Naskh Arabic", "Noto Sans Arabic"';

  it('reads fallback scripts by Script property, ignoring inherited marks', () => {
    expect(fallbackScriptsOf('Latin text')).toEqual([]);
    expect(fallbackScriptsOf('A一')).toEqual(['cjk']);
    expect(fallbackScriptsOf('あ한')).toEqual(['cjk']);
    expect(fallbackScriptsOf('مرحبا שלום')).toEqual(['arabic', 'hebrew']);
    expect(fallbackScriptsOf('ไทย हिन्दी')).toEqual(['thai', 'devanagari']);
    // U+064E FATHA is Script=Inherited: it belongs to its base.
    expect(fallbackScriptsOf('e\u064e')).toEqual([]);
  });

  it('keeps every script fallback after the generic for Latin text', () => {
    expect(fallbackFamilyList(stack)).toBe(latin);
  });

  it('moves only the present scripts\' groups ahead of the generic', () => {
    expect(fallbackFamilyList(stack, ['cjk'])).toBe(
      '"Face", "Noto Serif", "Noto Serif JP", "Noto Serif KR", serif, "Noto Serif Hebrew", "Noto Naskh Arabic", "Noto Sans Arabic"');
    expect(fallbackFamilyList(stack, ['arabic', 'hebrew'])).toBe(
      '"Face", "Noto Serif", "Noto Serif Hebrew", "Noto Naskh Arabic", "Noto Sans Arabic", serif, "Noto Serif JP", "Noto Serif KR"');
  });

  it('moves by the group tag alone: the family names play no part', () => {
    // Any family, whatever its name, follows its group's tag; an untagged
    // group never moves.
    const named = { lead: ['Noto Sans Arabic'], generic: 'sans-serif', after: [
      { script: null, families: ['Noto Sans Arabic'] },
      { script: 'arabic' as const, families: ['Any Face'] },
    ] };
    expect(fallbackFamilyList(named, ['arabic'])).toBe('"Noto Sans Arabic", "Any Face", sans-serif, "Noto Sans Arabic"');
  });

  it('names one Latin face per class ahead of the generic, whatever the authored face', () => {
    for (const [latinClass, face] of Object.entries(LATIN_GENERIC_FACES)) {
      for (const lead of ['Face', 'Any Other Face']) {
        expect(fallbackFamilyList({ lead: [lead], latin: latinClass as keyof typeof LATIN_GENERIC_FACES, generic: 'g', after: [] }))
          .toBe(`"${lead}", "${face}", g`);
      }
      // An authored face that is this face is named once.
      expect(fallbackFamilyList({ lead: [face], latin: latinClass as keyof typeof LATIN_GENERIC_FACES, generic: 'g', after: [] }))
        .toBe(`"${face}", g`);
    }
  });

  it('keeps the Latin face behind promoted scripts and ahead of the CJK chain', () => {
    const face = LATIN_GENERIC_FACES.serif;
    const latinStack = { ...stack, latin: 'serif' as const };
    // Mixed Latin and CJK text: the CJK faces have Latin glyphs of their own.
    expect(fallbackFamilyList(latinStack, ['cjk'])).toMatch(`"Noto Serif", "${face}", "Noto Serif JP", "Noto Serif KR", serif`);
    expect(fallbackFamilyList(latinStack, ['arabic'])).toMatch(`"Noto Sans Arabic", "${face}", serif`);
    // Text of an East Asian font slot, and a face recorded as East Asian (no
    // `latin`), name no Latin face.
    expect(fallbackFamilyList(latinStack, ['cjk'], true)).toBe(fallbackFamilyList(stack, ['cjk']));
    expect(fallbackFamilyList(latinStack, [], true)).toBe(latin);
  });
});
