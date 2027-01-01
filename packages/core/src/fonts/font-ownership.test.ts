import { afterEach, describe, expect, it, vi } from 'vitest';
import { createFontDrawsTextProbe, fontFamilyOwningAscii, fontFamilyOwningEach, fontFamilyOwningText, SENTINELS, SENTINEL_UPM } from './route-sentinels';
import { stackedFontDrawsVerticalForm } from '../drawingml-text/stacked-faces';
import { parseFamilyList } from '../internal/css-font-family';

/**
 * A realm whose faces cover the listed characters. Each character is drawn by
 * the first family of the list that covers it (CSS Fonts 4 §5.4); a character
 * no listed face covers is drawn by a system fallback face. The two route
 * sentinels cover every character with their own geometry. `painted` characters
 * are drawn by no face of any list: one em wide, with that much ink.
 */
function fakeRealm(coverage: Readonly<Record<string, string>>, painted: Readonly<Record<string, number>> = {}) {
  const context = {
    font: '',
    textBaseline: 'alphabetic' as CanvasTextBaseline,
    measureText(text: string) {
      const split = /^(.*?)(\d*\.?\d+)px\s+(.+)$/su.exec(context.font)!;
      const size = Number(split[2]);
      const families = parseFamilyList(split[3]!)!.map((entry) => entry.name);
      let width = 0;
      let up = 0;
      let down = 0;
      // The font box is that of the first available family.
      const first = parseFamilyList(split[3]!)!.find((entry) => entry.generic || entry.name in coverage
        || SENTINELS.some((s) => s.family === entry.name));
      const lead = SENTINELS.find((s) => s.family === first?.name);
      const boxAscent = lead ? lead.ascent * size / SENTINEL_UPM : 0.9 * size;
      const boxDescent = lead ? lead.descent * size / SENTINEL_UPM : 0.2 * size;
      for (const ch of text) {
        if (ch in painted) {
          width += size;
          up = Math.max(up, painted[ch]! * size);
          continue;
        }
        const family = families.find((name) => SENTINELS.some((s) => s.family === name) || coverage[name]?.includes(ch));
        const sentinel = SENTINELS.find((s) => s.family === family);
        const scale = size / SENTINEL_UPM;
        if (sentinel) {
          width += sentinel.advance * scale;
          up = Math.max(up, sentinel.inkUp * scale);
          down = Math.max(down, sentinel.inkDown * scale);
        } else if (family) {
          // A distinct advance per face, so the drawing face shows.
          width += (0.5 + families.indexOf(family) / 100) * size;
          up = Math.max(up, 0.7 * size);
        } else {
          width += 0.6 * size;
          up = Math.max(up, 0.65 * size);
        }
      }
      // The ink box is measured from the baseline the context selects.
      const shift = context.textBaseline === 'alphabetic' ? 0 : 0.3 * size;
      return {
        width, actualBoundingBoxAscent: up - shift, actualBoundingBoxDescent: down + shift,
        actualBoundingBoxLeft: 0, actualBoundingBoxRight: width,
        fontBoundingBoxAscent: boxAscent, fontBoundingBoxDescent: boxDescent,
      } as TextMetrics;
    },
  };
  return context;
}

describe('fontFamilyOwningText', () => {
  it('names the first family of the list that draws the text', () => {
    const realm = fakeRealm({ 'Latin Face': 'A(', 'Wide Face': 'A(︵一' });
    expect(fontFamilyOwningText(realm, '12px "Latin Face", "Wide Face", sans-serif', '一'))
      .toMatchObject({ family: 'Wide Face', font: '12px "Wide Face"', generic: false });
    expect(fontFamilyOwningText(realm, '12px "Latin Face", "Wide Face"', 'A'))
      .toMatchObject({ family: 'Latin Face' });
    expect(fontFamilyOwningText(realm, '12px "Latin Face"', '一')).toBeNull();
    // Whether a generic was asked on the way.
    expect(fontFamilyOwningText(realm, '12px "Latin Face", "Wide Face", serif', '一')?.pastGeneric).toBe(false);
    expect(fontFamilyOwningText(realm, '12px "Latin Face", serif, "Wide Face"', '一')?.pastGeneric).toBe(true);
  });
});

describe('fontFamilyOwningText for a character the engine paints without a glyph', () => {
  const paintingSpace = (inkEm: number) => fakeRealm({ 'Latin Face': 'A' }, { '\u3000': inkEm });

  it('names the first available family of the list for a blank', () => {
    expect(fontFamilyOwningText(paintingSpace(0), '12px "Absent Face", "Latin Face"', '\u3000'))
      .toMatchObject({ family: 'Latin Face' });
    expect(fontFamilyOwningText(paintingSpace(0), '12px "Absent Face"', '\u3000')).toBeNull();
  });

  it('does not judge a glyph chosen past the list', () => {
    expect(fontFamilyOwningText(paintingSpace(0.7), '12px "Latin Face"', '\u3000')).toBeUndefined();
  });
});

describe('fontFamilyOwningAscii', () => {
  const ascii = String.fromCharCode(...Array.from({ length: 95 }, (_, index) => 0x20 + index));

  it('answers for every printable-ASCII text what the text itself would', () => {
    const cases: [Record<string, string>, string][] = [
      [{ 'Latin Face': ascii }, '12px "Latin Face", "Wide Face"'],
      // The first face draws no ASCII at all; the second owns all of it.
      [{ 'Han Face': '一二', 'Latin Face': ascii }, 'bold 9px "Han Face", "Latin Face", serif'],
      [{ 'Han Face': '一二' }, '12px "Han Face", "Absent Face"'],
    ];
    for (const [coverage, font] of cases) {
      const realm = fakeRealm(coverage);
      const all = fontFamilyOwningAscii(realm, font);
      for (const text of [...ascii, 'Ab c', ascii]) {
        expect(fontFamilyOwningText(realm, font, text), `${font} ${text}`).toEqual(all);
      }
    }
  });

  it('declines when a face draws only some of the characters', () => {
    // One missing character is enough, whichever family has it.
    const partial = fakeRealm({ 'Latin Face': ascii.replace('~', ''), 'Wide Face': ascii });
    expect(fontFamilyOwningAscii(partial, '12px "Latin Face", "Wide Face"')).toBe('mixed');
    expect(fontFamilyOwningAscii(partial, '12px "Wide Face", "Latin Face"')).toMatchObject({ family: 'Wide Face' });
    const one = fakeRealm({ 'Symbol Face': 'A', 'Wide Face': ascii });
    expect(fontFamilyOwningAscii(one, '12px "Symbol Face", "Wide Face"')).toBe('mixed');
  });
});

describe('fontFamilyOwningEach', () => {
  const kanji = '\u4e00\u4e8c\u4e09\u56db';
  const font = '12px "Latin Face", "Han Face", "Wide Face", serif';

  it('answers for each character what the character itself would', () => {
    const realm = fakeRealm({ 'Latin Face': 'A', 'Han Face': kanji, 'Wide Face': `A${kanji}\u4e94` });
    const each = fontFamilyOwningEach(realm, font, kanji);
    expect(each).toMatchObject({ family: 'Han Face', pastGeneric: false });
    for (const character of kanji) expect(fontFamilyOwningText(realm, font, character)).toEqual(each);
    expect(fontFamilyOwningEach(realm, '12px "Latin Face", "Absent Face"', kanji)).toBeNull();
  });

  it('does not answer for characters that different families draw', () => {
    const realm = fakeRealm({ 'Han Face': kanji.slice(0, 3), 'Wide Face': kanji });
    expect(fontFamilyOwningEach(realm, font, kanji)).toBe('mixed');
    // As one text it is the first family's that draws the whole of it.
    expect(fontFamilyOwningText(realm, font, kanji)).toMatchObject({ family: 'Wide Face' });
  });

  it('takes the word of a caller that asked whether the realm can judge', () => {
    const realm = fakeRealm({ 'Han Face': kanji });
    const measure = vi.spyOn(realm, 'measureText');
    expect(fontFamilyOwningEach(realm, font, kanji, false)).toBeUndefined();
    expect(fontFamilyOwningText(realm, font, kanji, false)).toBeUndefined();
    expect(measure).not.toHaveBeenCalled();
    expect(fontFamilyOwningEach(realm, font, kanji, true)).toMatchObject({ family: 'Han Face' });
    expect(measure).not.toHaveBeenCalledWith('A');
  });

  it('measures the sentinels once for a text, however long the list is', () => {
    const count = (list: string) => {
      const realm = fakeRealm({ 'Han Face': kanji });
      const measure = vi.spyOn(realm, 'measureText');
      expect(fontFamilyOwningText(realm, `12px ${list}`, kanji, true)).toMatchObject({ family: 'Han Face' });
      return measure.mock.calls.length;
    };
    // Two sentinels alone and the owner before each; one more measurement for
    // each family that lacks the text.
    expect(count('"Han Face"')).toBe(4);
    expect(count('"Absent A", "Absent B", "Han Face"')).toBe(6);
  });
});

describe('createFontDrawsTextProbe', () => {
  it('does not take a glyph as wide as a sentinel for a missing one', () => {
    // The first family of this realm draws at 0.5 em, as sentinel A does.
    const realm = fakeRealm({ 'Latin Face': 'AB' });
    const draws = createFontDrawsTextProbe(realm, '12px "Latin Face"');
    expect(draws('AB')).toBe(true);
    expect(draws('A\u4e00')).toBe(false);
    expect(draws('\u4e00')).toBe(false);
  });
});

describe('probe text state', () => {
  it('judges ownership on a canvas whose baseline is middle, and restores it', () => {
    const realm = fakeRealm({ 'Latin Face': 'A(', 'Wide Face': 'A(︵一' });
    realm.textBaseline = 'middle';
    realm.font = '9px serif';
    expect(fontFamilyOwningText(realm, '12px "Latin Face", "Wide Face"', '一'))
      .toMatchObject({ family: 'Wide Face' });
    expect(realm.textBaseline).toBe('middle');
    expect(realm.font).toBe('9px serif');
  });
});

describe('stackedFontDrawsVerticalForm', () => {
  it('uses a vertical form only when the face that owns the character draws it', () => {
    const realm = fakeRealm({ 'Latin Face': 'A(', 'Wide Face': 'A(︵一' });
    // The Latin face owns "(" but lacks its vertical form: another face of the
    // list would draw the form, so the character rotates.
    expect(stackedFontDrawsVerticalForm(realm, '12px "Latin Face", "Wide Face"', '︵', '(')).toBe(false);
    // The face that owns "(" also draws "︵".
    expect(stackedFontDrawsVerticalForm(realm, '12px "Wide Face", "Latin Face"', '︵', '(')).toBe(true);
    // No listed face owns the character: it rotates.
    expect(stackedFontDrawsVerticalForm(realm, '12px "Other Face"', '︵', '(')).toBe(false);
  });

  describe('a family registered as several faces', () => {
    afterEach(() => vi.unstubAllGlobals());
    const faces = (...ranges: string[]) => {
      const list = ranges.map((unicodeRange) => ({ family: 'Wide Face', style: 'normal', weight: '400', unicodeRange }));
      vi.stubGlobal('document', { fonts: { forEach: (fn: (face: unknown) => void) => list.forEach(fn) } });
    };
    const font = '12px "Wide Face", "Latin Face"';

    it('rotates when different subsets of the family supply the character and its form', () => {
      faces('U+0-FF', 'U+FE00-FEFF, U+4E00-9FFF');
      expect(stackedFontDrawsVerticalForm(fakeRealm({ 'Wide Face': 'A(︵一' }), font, '︵', '(')).toBe(false);
    });

    it('keeps the form when one subset supplies both', () => {
      faces('U+0-FF, U+FE00-FEFF', 'U+4E00-9FFF');
      expect(stackedFontDrawsVerticalForm(fakeRealm({ 'Wide Face': 'A(︵一' }), font, '︵', '(')).toBe(true);
    });

    it('rotates when overlapping subsets leave the drawing face unproven', () => {
      faces('U+0-FFFF', 'U+0-FFFF');
      expect(stackedFontDrawsVerticalForm(fakeRealm({ 'Wide Face': 'A(︵一' }), font, '︵', '(')).toBe(false);
    });
  });
});
