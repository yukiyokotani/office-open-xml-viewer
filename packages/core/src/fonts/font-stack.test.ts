import { describe, expect, it } from 'vitest';
import * as fontStack from './font-stack';

describe('font-stack primitives', () => {
  it('has no built-in Office-face alias table: substitutes come only from caller font sources', () => {
    expect(Object.keys(fontStack).sort()).toEqual([
      'arabicFallbackFamilies', 'containsArabicFallbackText', 'quoteCssFontFamilies',
    ]);
  });

  it('chooses Arabic fallbacks by the run class and the text, never by the authored name', () => {
    expect(fontStack.containsArabicFallbackText('abc')).toBe(false);
    expect(fontStack.containsArabicFallbackText('مرحبا')).toBe(true);
    expect(fontStack.arabicFallbackFamilies(true)).toEqual(['Noto Naskh Arabic', 'Noto Sans Arabic']);
    expect(fontStack.arabicFallbackFamilies(false)).toEqual(['Noto Sans Arabic']);
  });
});
