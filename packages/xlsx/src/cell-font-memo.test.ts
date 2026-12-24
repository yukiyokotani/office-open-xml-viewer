import { describe, expect, it } from 'vitest';
import { bindXlsxCanvasFonts, cellFontFamilies, XlsxTextCoverage } from './render/cell-fonts.js';
import type { CellFont, Worksheet } from './types.js';

const cell = (name: string, more: Partial<CellFont> = {}) => ({
  name, size: 11, bold: false, italic: false, underline: false, strike: false, color: null, ...more,
}) as CellFont;
const context = () => ({
  font: '', save() {}, restore() {}, measureText: () => ({ width: 7 }),
}) as unknown as CanvasRenderingContext2D;
const sheet = (more: Partial<Worksheet> = {}) =>
  ({ rows: [], defaultFontFamily: 'Workbook Face', defaultFontSize: 11, ...more }) as unknown as Worksheet;
const sources = (family?: string, script?: 'arabic') => ({
  substitutions: new Map(family ? [['authored face', { family, script }]] : []),
  regularAliases: new Map(), families: new Map(),
}) as unknown as Parameters<typeof bindXlsxCanvasFonts>[3];

/** The answers of a coverage that choose a stack. */
const answers = (text: string) => {
  const coverage = new XlsxTextCoverage(text);
  return JSON.stringify([coverage.cjk, coverage.arabic, coverage.greekCyrillic, coverage.scripts,
    coverage.substituteCovers({ script: 'arabic' })]);
};

describe('the key of a text coverage', () => {
  it('gives texts of one key the same answers', () => {
    const byKey = new Map<string, string>();
    const wrong: string[] = [];
    for (let code = 0; code < 0x20000; code++) {
      if (code >= 0xD800 && code < 0xE000) continue;
      const text = String.fromCodePoint(code);
      const { key } = new XlsxTextCoverage(text);
      if (key === undefined) continue;
      const found = answers(text);
      if (!byKey.has(key)) byKey.set(key, found);
      else if (byKey.get(key) !== found) wrong.push(code.toString(16));
    }
    expect(wrong).toEqual([]);
    expect(byKey.get('')).toBe(answers(''));
    expect(answers('Total 1,234.50 \u00e9')).toBe(answers(''));
  });

  it('tells scripts apart in mixed text and has none for Arabic', () => {
    const keys = ['abc', '\u6f22', '\u03b1', '\u0e01', '\u03b1\u0e01'].map((text) => new XlsxTextCoverage(`1 ${text}`).key);
    expect(new Set(keys).size).toBe(keys.length);
    expect(new XlsxTextCoverage('1 \u0645').key).toBeUndefined();
    expect(new XlsxTextCoverage('1 \u0660').key).toBeUndefined();
  });
});

describe('the font families of cells painted under one bind', () => {
  it('are the same for a text asked first and one asked after others', () => {
    const texts = ['a', '\u6f22', 'b', '\u0645', '\u0660', '\u03b1', '1', '\u0e01', '\u0645 a'];
    const fonts = [cell('Authored Face'), cell('Authored Face', { family: 1 }), cell('Authored Face', { charset: 128 }),
      cell('Other Face'), cell('')];
    const shared = context();
    bindXlsxCanvasFonts(shared, sheet(), undefined, sources('Served Face', 'arabic'));
    for (const fallback of [undefined, 'jp', 'kr'] as const) {
      for (const font of fonts) {
        for (const text of texts) {
          const alone = context();
          bindXlsxCanvasFonts(alone, sheet(), undefined, sources('Served Face', 'arabic'));
          expect(cellFontFamilies(shared, font, fallback, text), `${font.name} ${fallback} ${text}`)
            .toBe(cellFontFamilies(alone, font, fallback, text));
        }
      }
    }
  });

  it('follow the font sources and the default font of the next bind', () => {
    const ctx = context();
    bindXlsxCanvasFonts(ctx, sheet(), undefined, sources());
    expect(cellFontFamilies(ctx, cell('Authored Face'), undefined, 'a')).not.toContain('Served Face');
    bindXlsxCanvasFonts(ctx, sheet(), undefined, sources('Served Face'));
    expect(cellFontFamilies(ctx, cell('Authored Face'), undefined, 'a')).toContain('Served Face');
    expect(cellFontFamilies(ctx, cell(''), undefined, 'a')).toContain('Workbook Face');
    bindXlsxCanvasFonts(ctx, sheet({ defaultFontFamily: 'Next Face' }));
    expect(cellFontFamilies(ctx, cell('Authored Face'), undefined, 'a')).not.toContain('Served Face');
    expect(cellFontFamilies(ctx, cell(''), undefined, 'a')).toContain('Next Face');
  });
});
