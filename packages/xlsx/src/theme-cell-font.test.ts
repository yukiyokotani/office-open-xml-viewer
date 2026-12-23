import { afterEach, describe, expect, it, vi } from 'vitest';
import { MDW_FALLBACK } from './internal/grid-metrics.js';
import { bindXlsxWorksheetFonts, getMdwForWorksheet, renderViewport, resolvedThemeCellFont } from './renderer.js';
import type { CellFont, Styles, Worksheet } from './types.js';

afterEach(() => vi.unstubAllGlobals());

function paintedFonts(platform: string, language = 'ja-JP', withJpan = true, minorFace = 'メイリオ'): Map<string, string> {
  vi.stubGlobal('navigator', { platform, language, maxTouchPoints: 0 });
  const base: CellFont = { name: null, size: 11, bold: false, italic: false,
    underline: false, strike: false, color: null };
  const fonts: CellFont[] = [
    { ...base, name: 'Calibri', scheme: 'minor', bold: true, italic: false },
    { ...base, name: 'Arial', scheme: 'major', bold: false, italic: true },
    { ...base, name: '游ゴシック', bold: false, italic: false },
    { ...base, name: null, scheme: 'minor', bold: false, italic: false },
  ];
  const styles: Styles = {
    fonts, fills: [], borders: [], numFmts: [], dxfs: [],
    cellXfs: fonts.map((_, fontId) => ({ fontId, fillId: 0, borderId: 0, numFmtId: 0,
      alignH: null, alignV: null, wrapText: false })),
  };
  const ws = {
    name: 'Authored fonts', defaultColWidth: 20, defaultRowHeight: 15,
    colWidths: {}, rowHeights: {}, mergeCells: [], freezeRows: 0, freezeCols: 0,
    themeJapaneseMajorFont: withJpan ? '游ゴシック Light' : undefined,
    themeJapaneseMinorFont: withJpan ? minorFace : undefined,
    conditionalFormats: [], images: [], charts: [],
    rows: fonts.map((_, styleIndex) => ({ index: styleIndex + 1, height: null,
      cells: [{ row: styleIndex + 1, col: 1, styleIndex,
        value: { type: 'text', text: `cell${styleIndex}` } }] })),
  } as Worksheet;
  let font = '';
  const drawn = new Map<string, string>();
  const noop = () => {};
  const ctx = new Proxy({
    canvas: { width: 400, height: 200 },
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText: () => ({ width: 35 }),
    fillText: (text: string) => drawn.set(text, font),
  } as Record<string, unknown>, {
    get: (target, key) => key in target ? target[key as string] : noop,
    set: (target, key, value) => { target[key as string] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderViewport(ctx, ws, styles, { row: 1, col: 1, rows: 4, cols: 1 });
  return drawn;
}

describe('Japanese Excel theme cell fonts independent of viewer OS', () => {
  it('paints the same Jpan families and bold/italic styles on Japanese Mac and Windows', () => {
    const windows = paintedFonts('Win32');
    const mac = paintedFonts('MacIntel');
    expect(mac).toEqual(windows);
    expect(mac.get('cell0')).toMatch(/^700 15px "メイリオ", "Noto Sans JP", .*, sans-serif, "Noto Sans", /);
    expect(mac.get('cell1')).toMatch(/^italic 15px "游ゴシック Light", "Noto Sans JP", .*, sans-serif, "Noto Sans", /);
    expect(mac.get('cell2')).toMatch(/^15px "游ゴシック", /);
    expect(mac.get('cell3')).toMatch(/^15px "メイリオ", "Noto Sans JP", .*, sans-serif, "Noto Sans", /);
  });

  it('keeps authored families on English Mac and Windows', () => {
    const windows = paintedFonts('Win32', 'en-US');
    expect(paintedFonts('MacIntel', 'en-US')).toEqual(windows);
    expect(windows.get('cell0')).toMatch(/^700 15px "Calibri", /);
    expect(windows.get('cell1')).toMatch(/^italic 15px "Arial", /);
    // A font naming no face takes the chain of the sans class.
    expect(windows.get('cell3')).toMatch(/^15px "Arial", sans-serif, "Noto Sans", /);
  });

  it('keeps authored families when the theme has no Jpan entry', () => {
    const fonts = paintedFonts('Win32', 'ja-JP', false);
    expect(fonts.get('cell0')).toMatch(/^700 15px "Calibri", /);
    expect(fonts.get('cell1')).toMatch(/^italic 15px "Arial", /);
  });

  it('requests the cell weight from a theme face and leaves face matching to CSS', () => {
    const fonts = paintedFonts('Win32', 'ja-JP', true, 'Yu Mincho');
    expect(fonts.get('cell0')).toMatch(/^700 15px "Yu Mincho", /);
  });
});

describe('theme cell font face metadata', () => {
  const theme = {
    themeJapaneseMajorFont: '游ゴシック Light',
    themeJapaneseMinorFont: '游ゴシック',
  };
  const font = { name: 'Calibri', scheme: 'minor' as const, bold: true, italic: false };

  it('resolves different authored names through the same minor face and requested style', () => {
    vi.stubGlobal('navigator', { language: 'ja-JP' });
    expect(resolvedThemeCellFont(font, theme)).toEqual({ family: '游ゴシック', weight: 700, fontData: { charset: 0x80 } });
    expect(resolvedThemeCellFont({ ...font, name: 'Arial', bold: false }, theme))
      .toEqual({ family: '游ゴシック', weight: 400, fontData: { charset: 0x80 } });
    expect(resolvedThemeCellFont({ ...font, italic: true }, theme)).toEqual({ family: '游ゴシック', weight: 700, fontData: { charset: 0x80 } });
    expect(resolvedThemeCellFont({ ...font, bold: false, italic: true }, theme))
      .toEqual({ family: '游ゴシック', weight: 400, fontData: { charset: 0x80 } });
  });

  it.each([
    { scheme: 'minor', face: 'Yu Gothic' },
    { scheme: 'major', face: 'Yu Gothic Light' },
    { scheme: 'minor', face: 'Yu Mincho' },
    { scheme: 'major', face: 'Yu Mincho Demibold' },
  ] as const)('requests the cell weight for $scheme $face whatever the face name says', ({ scheme, face }) => {
    vi.stubGlobal('navigator', { language: 'ja-JP' });
    const worksheet = { themeJapaneseMajorFont: face, themeJapaneseMinorFont: face };
    for (const isBold of [false, true]) {
      expect(resolvedThemeCellFont({ ...font, scheme, bold: isBold }, worksheet))
        .toEqual({ family: face, weight: isBold ? 700 : 400, fontData: { charset: 0x80 } });
    }
  });

  it('uses any theme face without restricting authored names', () => {
    vi.stubGlobal('navigator', { language: 'ja' });
    expect(resolvedThemeCellFont({ ...font, name: 'Another authored face' }, {
      themeJapaneseMinorFont: 'Custom theme face',
    })).toEqual({ family: 'Custom theme face', weight: 700, fontData: { charset: 0x80 } });
    expect(resolvedThemeCellFont({ ...font, scheme: undefined }, theme))
      .toEqual({ family: 'Calibri', weight: 700 });
  });

  it('keeps the authored font when no viewer language is available', () => {
    vi.stubGlobal('navigator', undefined);
    expect(resolvedThemeCellFont(font, { themeJapaneseMinorFont: '游ゴシック' }))
      .toEqual({ family: 'Calibri', weight: 700 });
  });
});

describe('units measured in the default font', () => {
  // Neither the authored face nor the theme's Jpan face is installed: the Latin
  // stack paints 7 px digits and 3 px spaces, the East Asian one 10 and 5.
  const measured = (font: string, text: string) => {
    const latin = font.includes('"Arial"');
    return { width: text.length * (text.trim() ? latin ? 7 : 10 : latin ? 3 : 5) };
  };

  function painted(language: string, scheme: CellFont['scheme'], theme: Partial<Worksheet>) {
    vi.stubGlobal('navigator', { language });
    vi.stubGlobal('OffscreenCanvas', class {
      getContext() {
        return { font: '', measureText(this: { font: string }, text: string) { return measured(this.font, text); } };
      }
    });
    const font: CellFont = { name: 'Absent Face', size: 12, bold: false, italic: false, underline: false,
      strike: false, color: null, family: 2, ...(scheme ? { scheme } : {}) };
    const xf = { fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, alignH: 'left' as const, alignV: null, wrapText: false };
    const styles: Styles = { fonts: [font], fills: [], borders: [], numFmts: [], dxfs: [],
      cellXfs: [xf, { ...xf, indent: 1 }] };
    const ws = {
      name: 'Units', defaultColWidth: 20, defaultRowHeight: 15,
      colWidths: { 2: 6.5 }, rowHeights: {}, mergeCells: [], freezeRows: 0, freezeCols: 0,
      conditionalFormats: [], images: [], charts: [],
      defaultFontFamily: 'Absent Face', defaultFontSize: 12, defaultFontFamilyClass: 2, __defaultFontScheme: scheme,
      ...theme,
      rows: [{ index: 1, height: null, cells: [
        { row: 1, col: 1, styleIndex: 1, value: { type: 'text', text: 'in' } },
        { row: 1, col: 2, styleIndex: 0, value: { type: 'number', number: 12345 } },
      ] }],
    } as unknown as Worksheet;
    // The main realm measures without a canvas (hit testing); a render binds one.
    bindXlsxWorksheetFonts(ws);
    const unbound = getMdwForWorksheet(ws);
    const texts = new Map<string, { font: string; x: number }>();
    let current = '';
    const noop = () => {};
    const ctx = new Proxy({
      canvas: { width: 600, height: 100 },
      get font() { return current; },
      set font(value: string) { current = value; },
      measureText: (text: string) => measured(current, text),
      fillText: (text: string, x: number) => texts.set(text, { font: current, x }),
    } as Record<string, unknown>, {
      get: (target, key) => key in target ? target[key as string] : noop,
      set: (target, key, value) => { target[key as string] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    renderViewport(ctx, ws, styles, { row: 1, col: 1, rows: 1, cols: 2 });
    return { unbound, mdw: getMdwForWorksheet(ws), texts };
  }

  it.each([
    { language: 'ja-JP', scheme: 'minor', theme: { themeJapaneseMinorFont: '不在' }, digit: 10, space: 5 },
    { language: 'ja-JP', scheme: 'major', theme: { themeJapaneseMajorFont: '不在' }, digit: 10, space: 5 },
    { language: 'ja-JP', scheme: 'major', theme: { themeJapaneseMinorFont: '不在' }, digit: 7, space: 3 },
    { language: 'ja-JP', scheme: undefined, theme: { themeJapaneseMinorFont: '不在' }, digit: 7, space: 3 },
    { language: 'en-US', scheme: 'minor', theme: { themeJapaneseMinorFont: '不在' }, digit: 7, space: 3 },
  ] as const)('uses the face of the cells: $language, scheme $scheme, $digit px', ({ language, scheme, theme, digit, space }) => {
    const { unbound, mdw, texts } = painted(language, scheme, theme);
    expect(digit).not.toBe(MDW_FALLBACK);
    expect([unbound, mdw]).toEqual([digit, digit]);
    // The number of a column wide enough for its digits is painted, not `#`.
    expect(texts.get('12345')?.font.includes('"Arial"')).toBe(digit === 7);
    // §18.8.1: an indent level is three spaces of the same font.
    const plain = painted(language, undefined, {}).texts.get('in')!.x - 9;
    expect(texts.get('in')!.x - plain).toBe(3 * space);
  });
});
