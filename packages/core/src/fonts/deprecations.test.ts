import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  USE_GOOGLE_FONTS_DEPRECATION_MESSAGE,
  normalizeFontOptions,
  resetFontDeprecationWarningsForTests,
} from './deprecations.js';
import { googleFonts } from './presets/google-fonts.js';
import { fontCssApi } from './source.js';

afterEach(() => {
  resetFontDeprecationWarningsForTests();
  vi.restoreAllMocks();
});

/** The removed option: absent from the types, still passed by untyped callers. */
const removed = (value: boolean | undefined): object => ({ useGoogleFonts: value });

describe('normalizeFontOptions (ignored useGoogleFonts, design §9.1)', () => {
  it('ignores useGoogleFonts (true or false): drops the key and adds no source', () => {
    vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    const input = { password: 'x', fonts: undefined, ...removed(true) };
    const normalized = normalizeFontOptions(input);
    expect(normalized).not.toHaveProperty('useGoogleFonts');
    expect(normalized).not.toHaveProperty('fonts');
    expect(normalized.password).toBe('x');
    expect(normalizeFontOptions({ ...removed(false) })).toEqual({});
  });

  it('warns with the exact message once per realm, also for false, never for an unset key', () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    expect(normalizeFontOptions({ ...removed(undefined) })).toEqual({});
    expect(warn).not.toHaveBeenCalled();
    expect(normalizeFontOptions({ ...removed(false) })).toEqual({});
    normalizeFontOptions({ ...removed(true) });
    normalizeFontOptions({ ...removed(true) });
    expect(warn.mock.calls).toEqual([[USE_GOOGLE_FONTS_DEPRECATION_MESSAGE]]);
    expect(USE_GOOGLE_FONTS_DEPRECATION_MESSAGE).toBe(
      '[ooxml] useGoogleFonts is deprecated and ignored (no web fonts are loaded). Replace it with fonts: [googleFonts()] — import { googleFonts } from \'@silurus/ooxml\' (also exported from the docx/xlsx/pptx entries). When fonts is also given, fonts wins and useGoogleFonts is ignored. A Google-compatible mirror is googleFonts({ baseUrl }); other sources are fontCssApi(), fontCss(), fontFiles() and fontResolver(). See https://github.com/yukiyokotani/office-open-xml-viewer/blob/main/docs/migration-0.90.md.',
    );
    resetFontDeprecationWarningsForTests();
    normalizeFontOptions({ ...removed(false) });
    expect(warn).toHaveBeenCalledTimes(2);
  });

  it('lets fonts win over useGoogleFonts (true or false), with the warning and without throwing', () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    const source = fontCssApi({ urlTemplate: 'https://fonts.example/css?family={family}' });
    // No googleFonts() is added: the application's list is the whole answer.
    expect(normalizeFontOptions({ ...removed(true), fonts: [source] }).fonts).toEqual([source]);
    expect(warn.mock.calls).toEqual([[USE_GOOGLE_FONTS_DEPRECATION_MESSAGE]]);
    // An explicit empty list is an explicit "offline", also against `true`.
    expect(normalizeFontOptions({ ...removed(true), fonts: [] })).toEqual({});
    expect(normalizeFontOptions({ ...removed(false), fonts: [source] }).fonts).toEqual([source]);
    // `fonts` is still checked.
    expect(() => normalizeFontOptions({ ...removed(true), fonts: [{}] as never })).toThrow(TypeError);
  });

  it('accepts only factory results in fonts and omits an empty list', () => {
    expect(normalizeFontOptions({ fonts: [] })).toEqual({});
    const source = googleFonts();
    expect(normalizeFontOptions({ fonts: [source] }).fonts?.[0]).toBe(source);
    expect(() => normalizeFontOptions({ fonts: [{ kind: 'font-css-api' }] as never })).toThrow(TypeError);
    expect(() => normalizeFontOptions({ fonts: [structuredClone(source)] })).toThrow(TypeError);
    expect(() => normalizeFontOptions({ fonts: 'google' as never })).toThrow(TypeError);
  });
});
