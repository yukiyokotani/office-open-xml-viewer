import { describe, expect, it } from 'vitest';
import {
  cjkLangFromCharset,
  cssGenericFamily,
  genericClassFromFamilyClass,
  genericClassFromFontData,
  genericClassFromPanose,
  genericClassFromPitchFamily,
  genericClassFromSpreadsheetFamily,
  isArabicCharset,
} from './font-class';

describe('font classification from document font data', () => {
  it('reads PANOSE-1 Latin Text serif style and proportion', () => {
    expect(genericClassFromPanose('02020603050405020304')).toBe('serif');
    expect(genericClassFromPanose('020B0604020202020204')).toBe('sans');
    // Serif style 15 (Rounded) and 14 (Flared) are sans styles.
    expect(genericClassFromPanose('020F0502020204030204')).toBe('sans');
    expect(genericClassFromPanose([2, 14, 5, 2, 2, 2, 4, 3, 2, 4])).toBe('sans');
    expect(genericClassFromPanose('02070309020205020404')).toBe('mono');
  });

  it('leaves non-Latin-Text kinds and malformed values unknown', () => {
    expect(genericClassFromPanose('03000000000000000000')).toBe(null);
    expect(genericClassFromPanose('00000000000000000000')).toBe(null);
    expect(genericClassFromPanose('02010000000000000000')).toBe(null);
    expect(genericClassFromPanose('not-a-panose')).toBe(null);
    expect(genericClassFromPanose(null)).toBe(null);
  });

  it('reads ST_PitchFamily: fixed pitch first, then the family nibble', () => {
    expect(genericClassFromPitchFamily(0x12)).toBe('serif');
    expect(genericClassFromPitchFamily(0x22)).toBe('sans');
    expect(genericClassFromPitchFamily(0x31)).toBe('mono');
    expect(genericClassFromPitchFamily(0x30)).toBe('mono');
    expect(genericClassFromPitchFamily(0x21)).toBe('mono');
    expect(genericClassFromPitchFamily(0x42)).toBe(null);
    // High nibble family, low nibble pitch: variable-pitch modern is not mono.
    expect(genericClassFromPitchFamily(0x32)).toBe(null);
    expect(genericClassFromPitchFamily(0x41)).toBe('mono');
    expect(genericClassFromPitchFamily(0x50)).toBe(null);
    expect(genericClassFromPitchFamily(0x13)).toBe('serif');
    expect(genericClassFromPitchFamily(0)).toBe(null);
    expect(genericClassFromPitchFamily(undefined)).toBe(null);
  });

  it('reads WordprocessingML family class with pitch and SpreadsheetML family', () => {
    expect(genericClassFromFamilyClass('roman')).toBe('serif');
    expect(genericClassFromFamilyClass('swiss')).toBe('sans');
    expect(genericClassFromFamilyClass('modern', 'variable')).toBe(null);
    expect(genericClassFromFamilyClass('modern', 'fixed')).toBe('mono');
    expect(genericClassFromFamilyClass('auto')).toBe(null);
    // An omitted pitch is `default`: §17.18.30 modern is monospace.
    expect(genericClassFromFamilyClass('modern')).toBe('mono');
    expect(genericClassFromFamilyClass('modern', 'default')).toBe('mono');
    expect(genericClassFromFamilyClass('script')).toBe(null);
    expect(genericClassFromFamilyClass('decorative', 'fixed')).toBe('mono');
    expect(genericClassFromFamilyClass('toString')).toBe(null);
    expect(genericClassFromSpreadsheetFamily(4)).toBe(null);
    expect(genericClassFromSpreadsheetFamily(5)).toBe(null);
    expect(genericClassFromSpreadsheetFamily(1)).toBe('serif');
    expect(genericClassFromSpreadsheetFamily(2)).toBe('sans');
    expect(genericClassFromSpreadsheetFamily(3)).toBe('mono');
    expect(genericClassFromSpreadsheetFamily(0)).toBe(null);
  });

  it('prefers explicit family/pitch records over PANOSE', () => {
    expect(genericClassFromFontData({ familyClass: 'swiss', panose: '02020603050405020304' })).toBe('sans');
    expect(genericClassFromFontData({ familyClass: 'auto', panose: '02020603050405020304' })).toBe('serif');
    expect(genericClassFromFontData({})).toBe(null);
    expect(genericClassFromFontData(undefined)).toBe(null);
    expect(cssGenericFamily(null)).toBe('sans-serif');
    expect(cssGenericFamily('serif')).toBe('serif');
    expect(cssGenericFamily('mono')).toBe('monospace');
  });

  it('maps CJK charsets (decimal or the transitional hex string) to a language', () => {
    expect(cjkLangFromCharset(128)).toBe('jp');
    expect(cjkLangFromCharset('80')).toBe('jp');
    expect(cjkLangFromCharset(129)).toBe('kr');
    expect(cjkLangFromCharset(130)).toBe('kr');
    expect(cjkLangFromCharset('86')).toBe('sc');
    expect(cjkLangFromCharset(136)).toBe('tc');
    expect(cjkLangFromCharset(0)).toBe(null);
    expect(cjkLangFromCharset('00')).toBe(null);
    expect(cjkLangFromCharset('GBK')).toBe(null);
    expect(cjkLangFromCharset(null)).toBe(null);
    expect(isArabicCharset(178)).toBe(true);
    expect(isArabicCharset('B2')).toBe(true);
    expect(isArabicCharset(177)).toBe(false);
  });

  it('reads the signed DrawingML xsd:byte charset as its unsigned byte', () => {
    expect(cjkLangFromCharset(-128)).toBe('jp');
    expect(cjkLangFromCharset(-127)).toBe('kr');
    expect(cjkLangFromCharset(-122)).toBe('sc');
    expect(cjkLangFromCharset(-120)).toBe('tc');
    expect(isArabicCharset(-78)).toBe(true);
    expect(cjkLangFromCharset(256)).toBe(null);
    expect(cjkLangFromCharset(1.5)).toBe(null);
  });
});
