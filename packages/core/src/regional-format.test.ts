import { afterEach, describe, expect, it, vi } from 'vitest';
import { resolveRegionalFormat } from './regional-format.js';

afterEach(() => vi.unstubAllGlobals());

describe('resolveRegionalFormat', () => {
  it('takes the first valid browser preference and ignores the page language', () => {
    const readDocumentElement = vi.fn();
    vi.stubGlobal('document', { get documentElement() { return readDocumentElement(); } });
    vi.stubGlobal('navigator', { languages: ['', 'de_DE', 'FR-fr', 'de-DE'], language: 'en-US' });
    expect(resolveRegionalFormat()).toBe('fr-FR');
    expect(resolveRegionalFormat('auto')).toBe('fr-FR');
    expect(readDocumentElement).not.toHaveBeenCalled();
  });

  it('falls back to navigator.language, then to Intl when the browser has no usable tag', () => {
    vi.stubGlobal('navigator', { languages: ['de_DE'], language: 'DE-de' });
    expect(resolveRegionalFormat()).toBe('de-DE');
    vi.stubGlobal('navigator', { language: 'de_DE' });
    expect(resolveRegionalFormat()).toBe(Intl.DateTimeFormat().resolvedOptions().locale);
    vi.stubGlobal('navigator', undefined);
    expect(resolveRegionalFormat()).toBe(Intl.DateTimeFormat().resolvedOptions().locale);
  });

  it('canonicalizes an explicit locale', () => {
    expect(resolveRegionalFormat('DE-de')).toBe('de-DE');
  });

  it.each(['', 'de_DE', null, 42, ['de-DE']])('rejects an invalid explicit option %j', option => {
    expect(() => resolveRegionalFormat(option as string)).toThrow(TypeError);
  });
});
