import { describe, it, expect } from 'vitest';
import { buildFont, cssFontStack, renderTextBody } from './renderer.js';
import type { TextBody } from './types.js';
import { GOOGLE_NOTO_CJK_NAMING, OFFICE_FONT_SUBSTITUTIONS, fontFamilyKey } from '@silurus/ooxml-core/internal/font-sources';

/** Every Office substitution as if its served face had loaded (the shape the
 * font-source session reports in `LoadedFontSources.substitutions`). */
const LOADED_OFFICE_SUBSTITUTIONS = new Map(OFFICE_FONT_SUBSTITUTIONS.map((entry) =>
  [fontFamilyKey(entry.for), { family: entry.use, ...(entry.script ? { script: entry.script } : {}) }]));

/** DrawingML `a:latin`/`a:ea`/`a:cs` data as the parser keeps it: `charset` is
 * the signed decimal xsd:byte, `pitchFamily` the WMF PitchAndFamily byte. */
const ARABIC = { charset: '-78' } as const;
const JIS = { charset: '-128' } as const;
const HANGUL = { charset: '-127' } as const;
const GB2312 = { charset: '-122' } as const;
const BIG5 = { charset: '-120' } as const;
/** FF_ROMAN | VARIABLE_PITCH (0x12): a serif face. */
const ROMAN = { pitchFamily: '18' } as const;


describe('cssFontStack — Arabic faces keep the Arabic chain (regression)', () => {
  it('uses Arabic fallbacks only for Arabic text in an Arabic-charset face', () => {
    const stack = cssFontStack('Sakkal Majalla', 'Sakkal Majalla', undefined, 'العربية', undefined, ARABIC);
    expect(stack.startsWith('"Sakkal Majalla", "Noto Sans Arabic"')).toBe(true);
    expect(stack).not.toContain('"Noto Naskh Arabic"');
    expect(stack).toContain('"Noto Sans Arabic"');
    // No CJK / non-CJK script tail injected before the generic for Arabic.
    expect(stack).not.toContain('Noto Sans KR');
    expect(stack).not.toContain('Noto Sans Thai');
    expect(cssFontStack('Sakkal Majalla')).not.toContain('Noto Naskh Arabic');
    expect(cssFontStack('Sakkal Majalla', 'Sakkal Majalla', undefined, 'Latin', LOADED_OFFICE_SUBSTITUTIONS))
      .not.toContain('Noto Naskh Arabic');
    expect(cssFontStack('Sakkal Majalla', 'Sakkal Majalla', undefined, 'العربية', LOADED_OFFICE_SUBSTITUTIONS))
      .toContain('"Noto Naskh Arabic"');
    // Without a charset the name decides nothing: identical absent data
    // routes identically. Arabic text still reaches the Arabic Notos before
    // the generic; Latin text keeps them after it.
    for (const text of ['العربية', 'Latin']) {
      expect(cssFontStack('Sakkal Majalla', 'Sakkal Majalla', undefined, text))
        .toBe(cssFontStack('Other Face', 'Other Face', undefined, text).replace('"Other Face"', '"Sakkal Majalla"'));
    }
    const arabicText = cssFontStack('Other Face', 'Other Face', undefined, 'العربية');
    expect(arabicText.startsWith('"Other Face", "Noto Sans Arabic"')).toBe(false);
    expect(arabicText.indexOf('"Noto Sans Arabic"')).toBeLessThan(arabicText.indexOf(', sans-serif'));
    // docx-034 regression: Latin text keeps every script fallback after the
    // generic, so none of them draws or sizes it; Han, Kana and Hangul text
    // reaches the CJK chain before the generic.
    const latin = cssFontStack('Cambria', 'Cambria', 'jp', 'Latin', undefined, ROMAN);
    expect(latin.startsWith('"Cambria", "Noto Serif", "Times New Roman", serif, ')).toBe(true);
    for (const text of ['A一', 'Aあ', 'A한']) {
      const cjk = cssFontStack('Cambria', 'Cambria', 'jp', text, undefined, ROMAN);
      expect(cjk.indexOf('"Noto Serif JP"'), text).toBeLessThan(cjk.indexOf(', serif'));
    }
  });
});

describe('cssFontStack — CJK language-specific Noto ordering', () => {
  it('places a loaded native-to-distribution Noto CJK substitute right after the authored face', () => {
    for (const { for: authored, use } of GOOGLE_NOTO_CJK_NAMING) {
      const loaded = cssFontStack(authored, authored, undefined, '', new Map([[fontFamilyKey(authored), { family: use }]]));
      expect(loaded.startsWith(`"${authored}", "${use}", `), authored).toBe(true);
      expect(loaded.split(`"${use}"`)).toHaveLength(2);
    }
  });

  it('orders the CJK chain from the recorded charset, not the face name', () => {
    const sans = cssFontStack('Noto Sans CJK SC', 'Noto Sans CJK SC', undefined, '', undefined, GB2312);
    expect(sans.startsWith('"Noto Sans CJK SC", "Noto Sans SC", ')).toBe(true);
    const serif = cssFontStack('Noto Serif CJK TC', 'Noto Serif CJK TC', undefined, '', undefined, { ...BIG5, ...ROMAN });
    expect(serif.startsWith('"Noto Serif CJK TC", "Noto Serif TC", ')).toBe(true);
    expect(serif).toMatch(/, (sans-)?serif(,|$)/u);
    // No data and no presentation fallback: the name chooses no CJK chain.
    expect(cssFontStack('Noto Sans CJK SC')).not.toContain('"Noto Sans SC"');
  });

  it('Korean sans (Malgun Gothic) → Noto Sans KR leads the CJK tail', () => {
    const stack = cssFontStack('Malgun Gothic', 'Malgun Gothic', undefined, '', undefined, HANGUL);
    expect(stack).toContain('"Noto Sans KR"');
    expect(stack.indexOf('Noto Sans KR')).toBeLessThan(stack.indexOf('Noto Sans JP'));
    expect(stack).toMatch(/, sans-serif(,|$)/u);
  });

  it('Simplified Chinese serif (SimSun) → Noto Serif SC leads', () => {
    const stack = cssFontStack('SimSun', 'SimSun', undefined, '', undefined, { ...GB2312, ...ROMAN });
    expect(stack).toContain('"Noto Serif SC"');
    expect(stack.indexOf('Noto Serif SC')).toBeLessThan(stack.indexOf('Noto Serif JP'));
    expect(stack).toMatch(/, (sans-)?serif(,|$)/u);
  });

  it('Simplified Chinese sans (Microsoft YaHei) → Noto Sans SC leads', () => {
    const stack = cssFontStack('Microsoft YaHei', 'Microsoft YaHei', undefined, '', undefined, GB2312);
    expect(stack).toContain('"Noto Sans SC"');
    expect(stack.indexOf('Noto Sans SC')).toBeLessThan(stack.indexOf('Noto Sans JP'));
  });

  it('Traditional Chinese (Microsoft JhengHei) → Noto Sans TC leads', () => {
    const stack = cssFontStack('Microsoft JhengHei', 'Microsoft JhengHei', undefined, '', undefined, BIG5);
    expect(stack).toContain('"Noto Sans TC"');
    expect(stack.indexOf('Noto Sans TC')).toBeLessThan(stack.indexOf('Noto Sans SC'));
  });

  it('Japanese faces stay on Noto JP (regression — Yu Gothic, Meiryo)', () => {
    expect(cssFontStack('Yu Gothic', 'Yu Gothic', 'sc', '', undefined, JIS).indexOf('"Noto Sans JP"'))
      .toBeLessThan(cssFontStack('Yu Gothic', 'Yu Gothic', 'sc', '', undefined, JIS).indexOf('"Noto Sans SC"'));
    expect(cssFontStack('Meiryo', 'Meiryo', undefined, '', undefined, JIS)).toContain('"Noto Sans JP"');
  });
});

describe('cssFontStack — non-CJK scripts appended to Latin faces', () => {
  it('adds Hebrew / Thai / Devanagari Notos to a plain Latin sans face', () => {
    const stack = cssFontStack('Arial');
    expect(stack).toContain('"Noto Sans Hebrew"');
    expect(stack).toContain('"Noto Sans Thai"');
    expect(stack).toContain('"Noto Sans Devanagari"');
    expect(stack).toContain('"Noto Sans"'); // Cyrillic coverage
    expect(stack).toMatch(/, sans-serif(,|$)/u);
  });

  it('adds Hebrew serif Noto to a serif face', () => {
    const stack = cssFontStack('Times New Roman', 'Times New Roman', undefined, '', undefined, ROMAN);
    expect(stack).toContain('"Noto Serif Hebrew"');
    expect(stack).toContain('"Noto Serif"');
    expect(stack).toMatch(/, (sans-)?serif(,|$)/u);
  });
});

describe('cssFontStack — serif/sans generic classification (core classifier)', () => {
  it('a roman pitchFamily degrades to serif; the name alone stays on the default', () => {
    const stack = cssFontStack('Cambria', 'Cambria', undefined, '', undefined, ROMAN);
    expect(cssFontStack('Cambria')).toMatch(/, sans-serif(,|$)/u);
    expect(cssFontStack('Cambria', 'Cambria', undefined, '', undefined, { panose: '02040503050406030204' })
      ).not.toMatch(/, sans-serif(,|$)/u);
    expect(stack).toMatch(/, (sans-)?serif(,|$)/u);
    expect(stack).not.toMatch(/, sans-serif(,|$)/u);
    expect(stack).not.toContain('"Caladea"');
    expect(cssFontStack('Cambria', 'Cambria', undefined, '', LOADED_OFFICE_SUBSTITUTIONS)).toContain('"Caladea"');
  });

  it('does not substitute distinct light and mathematical faces', () => {
    expect(cssFontStack('Calibri Light')).not.toContain('"Carlito"');
    expect(cssFontStack('Cambria Math')).not.toContain('"Caladea"');
  });

  it('regression: a swiss face stays sans, a roman face stays serif', () => {
    expect(cssFontStack('Calibri')).toMatch(/, sans-serif(,|$)/u);
    expect(cssFontStack('Calibri')).not.toContain('"Carlito"');
    expect(cssFontStack('Calibri', 'Calibri', undefined, '', LOADED_OFFICE_SUBSTITUTIONS)).toContain('"Carlito"');
    expect(cssFontStack('Times New Roman', 'Times New Roman', undefined, '', undefined, ROMAN)).not.toMatch(/, sans-serif(,|$)/u);
  });
});

describe('cssFontStack — a face recorded as monospaced', () => {
  const MONO_PANOSE = '020B0609020204030204';
  const stack = (data?: Parameters<typeof cssFontStack>[5], text = 'Hi 1', fallback?: 'jp') =>
    cssFontStack('Foo Mono', 'Foo Mono', fallback, text, undefined, data);
  const AFTER = '"Noto Sans", "Noto Sans Hebrew", "Noto Sans Thai", "Noto Sans Devanagari"';

  it('names no proportional face before the monospace generic', () => {
    // pitchFamily (fixed in any family, modern of default pitch), or a
    // monospaced panose where pitchFamily names no class.
    for (const data of [
      { pitchFamily: '49', panose: MONO_PANOSE }, { pitchFamily: '49' }, { pitchFamily: '1' },
      { pitchFamily: '17' }, { pitchFamily: '33' }, { pitchFamily: '48' },
      { panose: MONO_PANOSE }, { pitchFamily: '50', panose: MONO_PANOSE },
      { pitchFamily: '49', panose: '020B0604020202020204' },
    ]) {
      for (const text of ['Hi 1', 'Привет', 'αβγ']) {
        expect(stack(data, text), JSON.stringify(data)).toBe(`"Foo Mono", "Courier New", monospace, ${AFTER}`);
      }
    }
  });

  it('still reaches the library faces of another script before the generic', () => {
    const mono = { pitchFamily: '49' };
    expect(stack(mono, 'ש')).toMatch(/^"Foo Mono", "Noto Sans Hebrew", "Courier New", monospace, "Noto Sans", /u);
    expect(stack(mono, 'العربية')).toMatch(/^"Foo Mono", "Noto Sans Arabic", "Courier New", monospace, "Noto Sans", /u);
    expect(stack(mono, 'A漢', 'jp')).toMatch(/^"Foo Mono", "Courier New", "Noto Sans JP", .*, monospace, "Noto Sans", /u);
  });

  it('keeps a served substitute first', () => {
    const served = new Map([[fontFamilyKey('Foo Mono'), { family: 'Bar Mono' }]]);
    expect(cssFontStack('Foo Mono', 'Foo Mono', undefined, 'Hi', served, { pitchFamily: '49' }))
      .toMatch(/^"Foo Mono", "Bar Mono", "Courier New", monospace, /u);
  });

  it('leaves every other face as it was', () => {
    // No data, variable-pitch modern, and swiss, which wins over panose.
    for (const data of [undefined, { pitchFamily: '50' }, { pitchFamily: '34', panose: MONO_PANOSE }]) {
      expect(stack(data), JSON.stringify(data)).toMatch(/^"Foo Mono", "Noto Sans", "Arial", sans-serif, /u);
    }
    expect(stack(ROMAN)).toMatch(/^"Foo Mono", "Noto Serif", "Times New Roman", serif, /u);
    // A CJK charset keeps its own chain before the generic.
    expect(stack({ pitchFamily: '49', ...JIS })).toMatch(/^"Foo Mono", "Noto Sans JP", .*, monospace, "Noto Sans", /u);
  });
});

describe('buildFont — style encoded in a face name', () => {
  it('paints a deck-embedded face for every style, CSS synthesizing a missing one', () => {
    const rc = {
      themeMajorFont: null, themeMinorFont: 'Calibri', dpr: 1,
      embeddedFontAliases: new Map([['calibri', '__deck_calibri']]),
      embeddedFontAuthoredFamilies: new Map([['__deck_calibri', 'calibri']]),
    };
    expect(buildFont(false, false, 24, '+mn-lt', rc)).toContain('"__deck_calibri"');
    expect(buildFont(true, false, 24, '+mn-lt', rc)).toContain('"__deck_calibri"');
  });
  it('builds the aliased family stack from a trimmed native name', () => {
    const font = buildFont(false, false, 24, ' Noto Sans CJK SC ', {
      themeMajorFont: null,
      themeMinorFont: null,
      dpr: 1,
    }, '', GB2312);
    expect(font).toMatch(/^24px "Noto Sans CJK SC", "Noto Sans SC", /);
  });

  it('uses the same resolved alias stack for measurement and paint', () => {
    let font = '';
    let fillStyle = '';
    let direction: CanvasDirection = 'ltr';
    const measuredFonts: string[] = [];
    const paintedFonts: string[] = [];
    const ctx = {
      get font() { return font; },
      set font(value: string) { font = value; },
      get fillStyle() { return fillStyle; },
      set fillStyle(value: string) { fillStyle = value; },
      get direction() { return direction; },
      set direction(value: CanvasDirection) { direction = value; },
      measureText: () => {
        measuredFonts.push(font);
        return {
          width: 40,
          actualBoundingBoxAscent: 16,
          actualBoundingBoxDescent: 4,
          fontBoundingBoxAscent: 16,
          fontBoundingBoxDescent: 4,
        };
      },
      fillText: () => { paintedFonts.push(font); },
      fillRect: () => {},
      drawImage: () => {},
      save: () => {},
      restore: () => {},
      translate: () => {},
      rotate: () => {},
      scale: () => {},
      beginPath: () => {},
      moveTo: () => {},
      lineTo: () => {},
      stroke: () => {},
      clip: () => {},
      rect: () => {},
    } as unknown as CanvasRenderingContext2D;
    const body = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0, lvl: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        bullet: { type: 'none' },
        defFontSize: null, defColor: null, defBold: null, defItalic: null,
        defFontFamily: null, tabStops: [], eaLnBrk: true,
        runs: [{
          type: 'text', text: '中文', bold: null, italic: null,
          underline: false, strikethrough: false, fontSize: 20,
          color: '000000', fontFamily: 'Noto Sans CJK SC',
          fontFamilyEa: 'Noto Sans CJK SC',
          characterChildAttributes: { ea: { typeface: 'Noto Sans CJK SC', charset: '-122' } },
        }],
      }],
      defaultFontSize: 20, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'none', vert: 'horz', autoFit: 'none',
    } as TextBody;

    renderTextBody(ctx, body, 0, 0, 400, 100, 1 / 12700);

    const resolved = paintedFonts.find((value) => value.includes('"Noto Sans SC"'));
    expect(resolved).toBeDefined();
    expect(measuredFonts).toContain(resolved);
  });

  it('selects a presentation-scoped embedded alias instead of the global authored family', () => {
    const font = buildFont(false, false, 24, 'Deck Sans', {
      themeMajorFont: null,
      themeMinorFont: null,
      embeddedFontAliases: new Map([['deck sans', '__ooxml_pptx_1_1']]),
      embeddedFontAuthoredFamilies: new Map([['__ooxml_pptx_1_1', 'deck sans']]),
      dpr: 1,
    });
    expect(font).toContain('"__ooxml_pptx_1_1"');
    expect(font).not.toContain('"Deck Sans"');
  });

  it('selects the embedded alias after resolving a theme font reference', () => {
    const font = buildFont(false, false, 24, '+mn-lt', {
      themeMajorFont: null,
      themeMinorFont: 'Deck Sans',
      embeddedFontAliases: new Map([['deck sans', '__ooxml_pptx_2_1']]),
      embeddedFontAuthoredFamilies: new Map([['__ooxml_pptx_2_1', 'deck sans']]),
      dpr: 1,
    });
    expect(font).toContain('"__ooxml_pptx_2_1"');
    expect(font).not.toContain('"Deck Sans"');
  });

  it('keeps the authored serif class behind an embedded alias', () => {
    const font = buildFont(false, false, 24, 'Cambria', {
      themeMajorFont: null,
      themeMinorFont: null,
      embeddedFontAliases: new Map([['cambria', '__ooxml_pptx_3_1']]),
      embeddedFontAuthoredFamilies: new Map([['__ooxml_pptx_3_1', 'cambria']]),
      dpr: 1,
    });
    expect(font).toContain('"__ooxml_pptx_3_1"');
    expect(font).not.toContain('"Caladea"');
    expect(font).toMatch(/, (sans-)?serif(,|$)/u);
  });

  it('preserves a family-named Medium weight when the browser falls back', () => {
    const font = buildFont(false, false, 48, 'Franklin Gothic Medium', {
      themeMajorFont: null,
      themeMinorFont: null,
      dpr: 1,
    });
    expect(font).toMatch(/^500 48px "Franklin Gothic Medium"/);
    expect(font).not.toContain('"Libre Franklin"');
    const substituted = buildFont(false, false, 48, 'Franklin Gothic Medium', {
      themeMajorFont: null, themeMinorFont: null, dpr: 1,
      fontSources: { substitutions: LOADED_OFFICE_SUBSTITUTIONS, families: new Map([['libre franklin', 'ooxml-font-source-1-0']]) },
    });
    expect(substituted).toMatch(/^500 48px "Franklin Gothic Medium"/);
    // The served substitute paints through this presentation's private family.
    expect(substituted).toContain('"ooxml-font-source-1-0", "Libre Franklin"');
  });

  it.each([
    ['Thin', 100],
    ['ExtraLight', 200],
    ['Light', 300],
    ['Regular', 400],
    ['Medium', 500],
    ['SemiBold', 600],
    ['Bold', 700],
    ['ExtraBold', 800],
    ['Black', 900],
  ])('maps the OpenType weight name %s to %i', (name, weight) => {
    const rc = { themeMajorFont: null, themeMinorFont: null, dpr: 1 };
    expect(buildFont(false, false, 24, `Example ${name}`, rc)).toMatch(new RegExp(`^${weight} 24px `));
  });

  it('keeps unnamed families regular and recognizes hyphenated bold names', () => {
    const rc = { themeMajorFont: null, themeMinorFont: null, dpr: 1 };
    expect(buildFont(false, false, 24, 'Yu Gothic', rc)).toMatch(/^24px /);
    expect(buildFont(false, false, 24, 'Courier-Bold', rc)).toMatch(/^700 24px /);
  });

  it('names the Latin face for Latin text and not for the East Asian slot', () => {
    const rc = { themeMajorFont: null, themeMinorFont: null, dpr: 1, cjkFallback: 'jp' as const };
    expect(buildFont(false, false, 20, 'Aptos', rc, 'Latin')).toMatch(/^20px "Aptos", "Noto Sans", "Arial", sans-serif, /);
    expect(buildFont(false, false, 20, 'Aptos', rc, '漢', undefined, true)).toMatch(/^20px "Aptos", "Noto Sans", "Noto Sans JP", /);
    expect(buildFont(false, false, 20, 'Aptos', rc, '漢', undefined, true)).not.toContain('"Arial"');
    // A face recorded as Japanese (charset 0x80) keeps its own generic.
    expect(buildFont(false, false, 20, '游ゴシック', rc, 'Latin', { charset: '-128' })).not.toContain('"Arial"');
  });

  it('gives the generic hard default the library fallback groups of its class', () => {
    // Every font slot empty: the parser's hard default is the CSS generic
    // (text.rs HARD_DEFAULT_LATIN_FACE), which draws Latin text. Script text
    // still reaches its library fallback ahead of the generic.
    const rc = { themeMajorFont: null, themeMinorFont: null, dpr: 1 };
    expect(buildFont(false, false, 20, 'sans-serif', rc, 'Latin'))
      .toBe('20px "Arial", sans-serif, "Noto Sans", "Noto Sans Hebrew", "Noto Sans Thai", "Noto Sans Devanagari"');
    expect(buildFont(false, false, 20, 'sans-serif', rc, '\u05e9\u05dc\u05d5\u05dd'))
      .toBe('20px "Noto Sans Hebrew", "Arial", sans-serif, "Noto Sans", "Noto Sans Thai", "Noto Sans Devanagari"');
    expect(buildFont(false, false, 20, 'sans-serif', rc, '\u0645\u0631\u062d\u0628\u0627'))
      .toContain('"Noto Sans Arabic", "Arial", sans-serif');
    expect(buildFont(false, false, 20, 'serif', rc, '\u05e9'))
      .toBe('20px "Noto Serif Hebrew", "Times New Roman", serif, "Noto Serif"');
    // An empty regional chain (Hong Kong serif) adds nothing and leads nothing.
    expect(buildFont(false, false, 20, 'serif', { ...rc, cjkFallback: 'hk' as const }, 'A\u6f22'))
      .toBe('20px "Times New Roman", serif, "Noto Serif", "Noto Serif Hebrew"');
    // Han keeps the Latin face ahead of the generic, as before.
    expect(buildFont(false, false, 20, 'sans-serif', { ...rc, cjkFallback: 'jp' as const }, '\u6f22'))
      .toMatch(/^20px "Noto Sans", "Arial", "Noto Sans JP", .*sans-serif/);
    expect(buildFont(false, false, 20, 'monospace', rc, '\u05e9')).toBe('20px "Courier New", monospace');
    // A monospace generic keeps the regional CJK chain ahead of it for Han.
    expect(buildFont(false, false, 20, 'monospace', { ...rc, cjkFallback: 'jp' as const }, '\u6f22'))
      .toMatch(/^20px "Courier New", "Noto Sans JP", .*monospace$/);
  });

  it('lets an explicit bold run override a named Medium face', () => {
    const font = buildFont(true, false, 48, 'Franklin Gothic Medium', {
      themeMajorFont: null,
      themeMinorFont: null,
      dpr: 1,
    });
    expect(font).toMatch(/^bold 48px "Franklin Gothic Medium"/);
  });
});


it('uses per-presentation fallback for neutral fonts while preserving named regions', () => {
  const sc = cssFontStack('Calibri', 'Calibri', 'sc');
  expect(sc).not.toContain('"Carlito"');
  const optedIn = cssFontStack('Calibri', 'Calibri', 'sc', '', LOADED_OFFICE_SUBSTITUTIONS);
  expect(optedIn.indexOf('"Carlito"')).toBeLessThan(optedIn.indexOf('"Noto Sans SC"'));
  expect(sc.indexOf('"Noto Sans SC"')).toBeLessThan(sc.indexOf('"Noto Sans JP"'));
  const tc = cssFontStack('Calibri', 'Calibri', 'tc');
  expect(tc.indexOf('"Noto Sans TC"')).toBeLessThan(tc.indexOf('"Noto Sans SC"'));
  // A JIS-charset face leads with JP even when the deck fallback is SC.
  const jp = cssFontStack('Meiryo', 'Meiryo', 'sc', '', undefined, JIS);
  expect(jp.indexOf('"Noto Sans JP"')).toBeLessThan(jp.indexOf('"Noto Sans SC"'));
  expect(buildFont(false, false, 12, 'Arial', {
    themeMajorFont: 'Meiryo', themeMinorFont: 'Calibri', dpr: 1, cjkFallback: 'jp',
  }, '漢')).toContain('"Noto Sans JP", "Noto Sans SC"');
  expect(buildFont(false, false, 12, 'Arial', {
    themeMajorFont: 'Meiryo', themeMinorFont: 'Calibri', dpr: 1, cjkFallback: 'jp',
  }, '→')).not.toContain('Noto Sans JP');
});


it('keeps Arabic substitutes ahead of the configured CJK fallback', () => {
  const stack = cssFontStack('Amiri', 'Amiri', 'sc', 'العربية', undefined, { ...ARABIC, ...ROMAN });
  expect(stack).toContain('Noto Naskh Arabic');
  expect(stack.indexOf('Noto Naskh Arabic')).toBeLessThan(stack.indexOf('Noto Sans SC'));
  expect(stack).toContain('"Noto Sans SC", "Noto Sans TC"');
});

describe('buildFont — fonts kept for one render', () => {
  it('builds the same font as a fresh render for every text, script and derived context', () => {
    const base = { themeMajorFont: 'Meiryo', themeMinorFont: 'Calibri', dpr: 1, cjkFallback: 'jp' as const,
      fontSources: { substitutions: LOADED_OFFICE_SUBSTITUTIONS, families: new Map<string, string>() } };
    const shared = { ...base };
    const cases: [boolean, string, string, ({ charset?: string; pitchFamily?: string } | undefined)][] = [
      [false, '+mn-lt', 'abc', undefined],
      [false, '+mn-lt', '漢字', undefined],
      [true, '+mn-lt', 'abc', undefined],
      [false, 'Calibri', 'ال', ARABIC],
      [false, 'Calibri', 'abc', ROMAN],
      [false, 'Cambria Math', 'А', undefined],
      [false, 'sans-serif', '漢', undefined],
    ];
    for (const [bold, family, text, data] of cases) {
      const fresh = buildFont(bold, false, 20, family, { ...base }, text, data);
      expect(buildFont(bold, false, 20, family, shared, text, data)).toBe(fresh);
      expect(buildFont(bold, false, 20, family, shared, text, data)).toBe(fresh);
    }
    // A derived context shares the map of its parent (renderer `{ ...rc, cjkFallback }`).
    const derived = { ...shared, cjkFallback: 'kr' as const };
    expect(buildFont(false, false, 20, '+mn-lt', derived, '漢字'))
      .toBe(buildFont(false, false, 20, '+mn-lt', { ...base, cjkFallback: 'kr' as const }, '漢字'));
    expect(buildFont(false, false, 20, '+mn-lt', derived, '漢字'))
      .not.toBe(buildFont(false, false, 20, '+mn-lt', shared, '漢字'));
  });

  it('starts over when the font sources or aliases change, and keeps distinct inputs apart', () => {
    const fresh = () => ({ themeMajorFont: null, themeMinorFont: null as string | null, dpr: 1 });
    const rc: Parameters<typeof buildFont>[4] = { ...fresh(),
      fontSources: { substitutions: new Map([['calibri', { family: 'Carlito' }]]), families: new Map<string, string>() } };
    expect(buildFont(false, false, 20, 'Calibri', rc, 'abc')).toContain('Carlito');
    rc.fontSources = { substitutions: new Map([['calibri', { family: 'Other Sans' }]]), families: new Map<string, string>() };
    expect(buildFont(false, false, 20, 'Calibri', rc, 'abc')).toContain('Other Sans');
    rc.embeddedFontAliases = new Map([['calibri', '__deck_calibri']]);
    expect(buildFont(false, false, 20, 'Calibri', rc, 'abc')).toContain('__deck_calibri');
    const spread = { ...rc, fontSources: { substitutions: new Map(), families: new Map<string, string>() } };
    expect(buildFont(false, false, 20, 'Calibri', spread, 'abc')).not.toContain('Other Sans');

    const theme = fresh();
    expect(buildFont(false, false, 20, '+mn-lt', theme, 'abc')).toBe(buildFont(false, false, 20, '+mn-lt', fresh(), 'abc'));
    theme.themeMinorFont = '';
    expect(buildFont(false, false, 20, '+mn-lt', theme, 'abc'))
      .toBe(buildFont(false, false, 20, '+mn-lt', { ...fresh(), themeMinorFont: '' }, 'abc'));

    const split = fresh();
    expect(buildFont(false, false, 20, 'A\0-128', split, 'abc')).toBe(buildFont(false, false, 20, 'A\0-128', fresh(), 'abc'));
    expect(buildFont(false, false, 20, 'A', split, 'abc', { charset: '-128\0' }))
      .toBe(buildFont(false, false, 20, 'A', fresh(), 'abc', { charset: '-128\0' }));

    const sizes = fresh();
    for (const size of [Infinity, -Infinity, NaN, 0, -0]) {
      expect(buildFont(false, false, size, 'Arial', sizes, 'abc')).toBe(buildFont(false, false, size, 'Arial', fresh(), 'abc'));
    }
  });
});
