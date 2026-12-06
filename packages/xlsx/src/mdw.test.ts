import { afterEach, describe, expect, it, vi } from 'vitest';
import { bindXlsxOfficeFontRoutes, bindXlsxWorksheetOfficeFontRoutes, computeMdw, getGridGeometryForWorksheet, getMdwForWorksheet } from './renderer.js';
import { createSheetViewModel } from './internal/sheet-viewer-runtime.js';

afterEach(() => vi.unstubAllGlobals());

function measuringContext(width: number): CanvasRenderingContext2D {
  let savedFont = '';
  return {
    font: '',
    save(this: { font: string }) { savedFont = this.font; },
    restore(this: { font: string }) { this.font = savedFont; },
    measureText: () => ({ width }),
  } as unknown as CanvasRenderingContext2D;
}

describe('ECMA-376 maximum digit width authority', () => {
  it('keeps the painted fallback face authoritative when Calibri is unavailable', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('navigator', { platform: 'MacIntel', userAgent: 'Macintosh' });
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      font: '', measureText: () => ({ width: 9 }),
    }) }) });
    const worksheet = { defaultFontFamily: 'Calibri', defaultFontSize: 12 };
    // Canvas would measure the substituted 9px face; the Office Calibri hmtx
    // maximum is 1038/2048 em, i.e. 8.109375 CSS px before integer CSS-pixel rounding.
    expect(getMdwForWorksheet(worksheet)).toBe(9);
    // A bound route map alone does not establish a paintable face.
    bindXlsxWorksheetOfficeFontRoutes(worksheet as Parameters<typeof bindXlsxWorksheetOfficeFontRoutes>[0], {});
    expect(getMdwForWorksheet(worksheet)).toBe(9);
    // A completed lookup cannot make the unavailable Calibri face paint text.
    // Narrowing columns to its catalog digit width would newly clip fallback
    // glyphs, so the same painted fallback remains authoritative.
    bindXlsxOfficeFontRoutes(measuringContext(9), worksheet as Parameters<typeof bindXlsxOfficeFontRoutes>[1], {});
    expect(getMdwForWorksheet(worksheet)).toBe(9);
  });

  it('measures the paint stack of a default font that names no face', () => {
    // A stylesheet naming no face (the legacy XLS minimal stylesheet) still
    // paints cells with the generic stack; MDW measures it, not a constant.
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      font: '', measureText: () => ({ width: 9 }),
    }) }) });
    expect(getMdwForWorksheet({ defaultFontFamily: undefined, defaultFontSize: 11 } as never)).toBe(9);
    expect(getMdwForWorksheet({ defaultFontFamily: undefined, defaultFontSize: undefined } as never)).toBe(8);
  });

  it('keeps cached column geometry stable when no paint face changes', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('navigator', { platform: 'MacIntel', userAgent: 'Macintosh' });
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      font: '', measureText: () => ({ width: 9 }),
    }) }) });
    const worksheet = {
      defaultFontFamily: 'Calibri', defaultFontSize: 12,
      defaultColWidth: 10, defaultRowHeight: 15, colWidths: {}, rowHeights: {},
    } as Parameters<typeof getGridGeometryForWorksheet>[0];
    const routes = {};
    const ctx = measuringContext(9);
    bindXlsxOfficeFontRoutes(ctx, worksheet, routes);
    const before = getGridGeometryForWorksheet(worksheet);
    bindXlsxOfficeFontRoutes(ctx, worksheet, routes);
    const after = getGridGeometryForWorksheet(worksheet);
    expect(before.maximumDigitWidth).toBe(9);
    expect(after.maximumDigitWidth).toBe(9);
    expect(after.col.sizeOf(1)).toBe(before.col.sizeOf(1));
  });

  it('keeps two viewer-owned worksheet projections independent', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('navigator', { platform: 'MacIntel', userAgent: 'Macintosh' });
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      font: '', measureText: () => ({ width: 9 }),
    }) }) });
    const source = {
      defaultFontFamily: 'Calibri', defaultFontSize: 12,
      defaultColWidth: 10, defaultRowHeight: 15,
      colWidths: {}, rowHeights: {}, rows: [],
    } as unknown as Parameters<typeof createSheetViewModel>[0];
    const first = createSheetViewModel(source);
    const second = createSheetViewModel(source);
    bindXlsxOfficeFontRoutes(measuringContext(9), first, {});
    bindXlsxOfficeFontRoutes(measuringContext(12), second, {});
    expect(getGridGeometryForWorksheet(first).maximumDigitWidth).toBe(9);
    expect(getGridGeometryForWorksheet(second).maximumDigitWidth).toBe(12);
    expect(getGridGeometryForWorksheet(first).maximumDigitWidth).toBe(9);
  });

  it('measures a popup-owned application face on its own Canvas context', () => {
    vi.stubGlobal('navigator', { platform: 'MacIntel', userAgent: 'Macintosh' });
    class MainOffscreenCanvas {
      getContext() { return { font: '', measureText: () => ({ width: 9 }) }; }
    }
    vi.stubGlobal('OffscreenCanvas', MainOffscreenCanvas);
    class PopupCanvas { constructor(readonly ownerDocument: { fonts: FontFaceSet }) {} }
    vi.stubGlobal('HTMLCanvasElement', PopupCanvas);
    const popupFonts = { *[Symbol.iterator]() { yield { family: 'Calibri' }; } } as unknown as FontFaceSet;
    const initialFont = 'italic 13px serif';
    let savedFont = '';
    const ctx = { canvas: new PopupCanvas({ fonts: popupFonts }), font: initialFont,
      save(this: { font: string }) { savedFont = this.font; },
      restore(this: { font: string }) { this.font = savedFont; },
      measureText: () => ({ width: 12 }) } as unknown as CanvasRenderingContext2D;
    const worksheet = { defaultFontFamily: 'Calibri', defaultFontSize: 12 } as Parameters<typeof bindXlsxOfficeFontRoutes>[1];
    bindXlsxOfficeFontRoutes(ctx, worksheet, {});
    expect(getMdwForWorksheet(worksheet)).toBe(12);
    expect(ctx.font).toBe(initialFont);
  });

  it('binds the regular alias the canvas realm\'s font sources loaded', () => {
    class MainCanvas {}
    class PopupCanvas {
      readonly nodeType = 1;
      readonly localName = 'canvas';
      readonly ownerDocument: { fonts: FontFaceSet; defaultView: { HTMLCanvasElement: typeof PopupCanvas } };
      constructor(fonts: FontFaceSet) {
        this.ownerDocument = { fonts, defaultView: { HTMLCanvasElement: PopupCanvas } };
      }
    }
    vi.stubGlobal('HTMLCanvasElement', MainCanvas);
    vi.stubGlobal('document', { fonts: [] });
    const popupFonts = [{ family: 'Lato', status: 'loaded', weight: '400', style: 'normal' }] as unknown as FontFaceSet;
    const observedFonts: string[] = [];
    const ctx = {
      canvas: new PopupCanvas(popupFonts), font: '',
      save() {}, restore() {},
      measureText(this: { font: string }) {
        observedFonts.push(this.font);
        return { width: 9 };
      },
    } as unknown as CanvasRenderingContext2D;
    const worksheet = { defaultFontFamily: 'Lato Regular', defaultFontSize: 11 } as Parameters<typeof bindXlsxOfficeFontRoutes>[1];
    bindXlsxOfficeFontRoutes(ctx, worksheet, {}, {
      substitutions: new Map(), regularAliases: new Map([['lato regular', 'Lato']]),
      families: new Map([['lato', 'ooxml-font-source-1-0']]),
    });
    // The served regular face paints through this workbook's private family.
    expect(observedFonts[0]).toContain('"Lato Regular", "ooxml-font-source-1-0", "Lato",');
  });

  it('keeps actual font measurements authoritative for exact and app faces', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      font: '', measureText: () => ({ width: 9 }),
    }) }) });
    const worksheet = { defaultFontFamily: 'Calibri', defaultFontSize: 12 };
    const route = {
      requestedFamily: 'Calibri', family: '__local_calibri', source: 'local',
      resourceIdentity: 'office-local:test', weight: 400, style: 'normal',
      metric: { family: '__local_calibri' },
    } as const;
    bindXlsxWorksheetOfficeFontRoutes(worksheet as Parameters<typeof bindXlsxWorksheetOfficeFontRoutes>[0], { calibri: route });
    expect(getMdwForWorksheet(worksheet)).toBe(9);
    bindXlsxWorksheetOfficeFontRoutes(worksheet as Parameters<typeof bindXlsxWorksheetOfficeFontRoutes>[0]);
    vi.stubGlobal('document', {
      fonts: [{ family: 'Calibri' }],
      createElement: () => ({ getContext: () => ({ font: '', measureText: () => ({ width: 9 }) }) }),
    });
    expect(getMdwForWorksheet(worksheet)).toBe(9);
  });

  it('uses the painted fallback rather than an authored bold Normal tuple that is unavailable', () => {
    vi.stubGlobal('navigator', { platform: 'MacIntel', userAgent: 'Macintosh' });
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      font: '', measureText: () => ({ width: 9 }),
    }) }) });
    const worksheet = {
      defaultFontFamily: 'Meiryo UI', defaultFontSize: 12,
      defaultFontBold: true,
    };
    bindXlsxOfficeFontRoutes(measuringContext(9), worksheet as Parameters<typeof bindXlsxOfficeFontRoutes>[1], {});
    // The catalogued bold face would quantize to 11px, but cannot paint.
    expect(getMdwForWorksheet(worksheet)).toBe(9);
  });

  it('rounds the maximum digit advance in CSS pixels identically on Japanese Mac and Windows', () => {
    const ctx = measuringContext(0);
    for (const platform of ['Win32', 'MacIntel']) {
      vi.stubGlobal('navigator', { platform, language: 'ja-JP', maxTouchPoints: 0 });
      for (const [maximum, expected] of [[7.4, 7], [7.5, 8], [0, 8]]) {
        ctx.measureText = (digit) => ({
          width: digit === '7' ? maximum : Math.max(0, maximum - 0.2),
        } as TextMetrics);
        expect(computeMdw('Example', 11, undefined, undefined, 400, 'normal', ctx)).toBe(expected);
      }
    }
  });

  it('measures the retained Calibri resource when supplied by the worksheet', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    let selected = '';
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      set font(value: string) { selected = value; },
      measureText: () => ({ width: 7.6 }),
    }) }) });
    const route = {
      requestedFamily: 'Calibri' as const, family: '__pinned_regular',
      source: 'substitute' as const, resourceIdentity: 'bundled:carlito:test',
      weight: 400 as const, style: 'normal' as const,
      metric: { family: '__pinned_regular' },
    };
    expect(computeMdw('Calibri', 11, route)).toBe(8);
    expect(selected).toContain('"__pinned_regular"');
  });
  it('measures the resolved Normal-style face without family-specific overrides', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('document', {
      createElement: () => ({
        getContext: () => ({
          font: '',
          measureText: () => ({ width: 6.2 }),
        }),
      }),
    });

    expect(computeMdw('Meiryo UI', 10)).toBe(6);
  });

  it('measures with the generic class the default font paints with', () => {
    // A 10-character column of an unavailable `<family val="3"/>` face is
    // painted monospace, so its digit width must come from monospace too.
    vi.stubGlobal('OffscreenCanvas', undefined);
    let font = '';
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      set font(value: string) { font = value; },
      get font() { return font; },
      measureText: () => ({ width: / monospace$/u.test(font) ? 9 : 7 }),
    }) }) });
    expect(computeMdw('Courier New', 11)).toBe(7);
    expect(computeMdw('Courier New', 11, undefined, undefined, 400, 'normal',
      undefined, undefined, undefined, { family: 3 })).toBe(9);
    expect(getMdwForWorksheet({ defaultFontFamily: 'Courier New', defaultFontSize: 11,
      defaultFontFamilyClass: 3 })).toBe(9);
  });

  it('remeasures after the active font realm changes', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    let width = 6.2;
    vi.stubGlobal('document', {
      createElement: () => ({
        getContext: () => ({
          font: '',
          measureText: () => ({ width }),
        }),
      }),
    });

    expect(computeMdw('Example', 11)).toBe(6);
    width = 8.1;
    expect(computeMdw('Example', 11)).toBe(8);
  });

});

describe('Normal-font routes for face names that are prototype members', () => {
  it.each(['__proto__', 'constructor', 'toString', 'hasOwnProperty'])(
    'measures a Normal font named %s like any family without a loaded route',
    (name) => {
      vi.stubGlobal('navigator', { platform: 'MacIntel', userAgent: 'Macintosh' });
      const fontsFor = (family: string) => {
        const observed: string[] = [];
        const ctx = {
          save() {}, restore() {},
          set font(value: string) { observed.push(value); },
          get font() { return observed.at(-1) ?? ''; },
          measureText: () => ({ width: 7 }),
        } as unknown as CanvasRenderingContext2D;
        const worksheet = { defaultFontFamily: family, defaultFontSize: 11 } as Parameters<typeof bindXlsxOfficeFontRoutes>[1];
        bindXlsxOfficeFontRoutes(ctx, worksheet, {});
        return observed.map((font) => font.replaceAll(family, '<family>'));
      };
      expect(fontsFor(name)).toEqual(fontsFor('Ordinary Face'));
    },
  );
});
describe('worksheet default fonts named like Object.prototype members', () => {
  it('measures with a structured-cloned empty route map without throwing', () => {
    vi.stubGlobal('OffscreenCanvas', undefined);
    vi.stubGlobal('document', { createElement: () => ({ getContext: () => ({
      font: '', measureText: () => ({ width: 7 }),
    }) }) });
    for (const family of ['__proto__', 'constructor', 'toString', 'hasOwnProperty']) {
      const worksheet = { defaultFontFamily: family, defaultFontSize: 11 };
      bindXlsxWorksheetOfficeFontRoutes(
        worksheet as Parameters<typeof bindXlsxWorksheetOfficeFontRoutes>[0],
        structuredClone({}),
      );
      expect(() => getMdwForWorksheet(worksheet)).not.toThrow();
    }
  });
});

