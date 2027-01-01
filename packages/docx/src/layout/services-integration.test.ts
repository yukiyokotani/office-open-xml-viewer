import { compatProfile } from '../test-support/compat-environment.test-support.js';
import { describe, expect, it, onTestFinished, vi } from 'vitest';
import { sourceFontLayoutOptions } from '../testing/font-sources.js';
import { servedFontLineMetrics } from '../served-font-metrics.js';
import {
  buildSegments,
  layoutLines,
  normalizeFontFamilyUncached,
  type LineLayoutEnvironment,
} from '../line-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { layoutDocument } from '../document-layout.js';
import type { DocParagraph, DocRun, DocxDocumentModel } from '../types.js';
import type { InternalDocxDocumentModel, InternalFieldRun } from '../parser-model.js';
import { createTextLayoutService } from './text.js';
import { createFontResolver } from './font-service.js';
import { mathResourceKey } from './resources.js';
import { layoutSourceStore } from '../layout-source-model-adapter.js';
import { privateResourceLookupOf } from './runtime-state.js';
import { normalizeInternalDocumentModel } from '../parser-model.js';
import { canvasFontString } from '@silurus/ooxml-core';

function measureContext(): CanvasRenderingContext2D {
  return {
    font: '',
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText: (text: string) => ({
      width: [...text].length * 8,
      actualBoundingBoxAscent: 8,
      actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8,
      fontBoundingBoxDescent: 2,
    }),
  } as unknown as CanvasRenderingContext2D;
}

function model(overrides: Partial<DocxDocumentModel> = {}): DocxDocumentModel {
  return {
    section: {
      pageWidth: 612, pageHeight: 792,
      marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72,
      headerDistance: 36, footerDistance: 36,
      titlePage: false, evenAndOddHeaders: false,
    },
    body: [],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    ...overrides,
  };
}

function textRun(text: string, extra: Record<string, unknown> = {}): DocRun {
  return {
    type: 'text', text,
    bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'Authored Sans',
    isLink: false, background: null, vertAlign: null, hyperlink: null,
    ...extra,
  } as DocRun;
}

describe('production layout service integration', () => {
  it('retains the document kernel when production text services are composed by object spread', () => {
    const document = model();
    const base = createLayoutServices(document, { measureContext: measureContext() });
    const text = Object.freeze({ ...base.text });
    const composed = Object.freeze({ ...base, text });

    const layout = layoutDocument(document, composed, { currentDateMs: 10 });

    expect(layout.pages).toHaveLength(1);
    expect(layout.pages[0]?.geometry).toMatchObject({ widthPt: 612, heightPt: 792 });
  });

  it('uses injected text metrics instead of the fallback Canvas width', () => {
    const base = createLayoutServices(model(), { measureContext: measureContext() });
    const text = createTextLayoutService({
      fonts: createFontResolver([]),
      measurer: { fingerprint: 'injected-seven-point-advances', measure: request => ({
        advancePt: [...request.text].length * 7, ascentPt: 8, descentPt: 2,
      }) },
    });
    const services = Object.freeze({ ...base, text });
    const environment: LineLayoutEnvironment = { pageIndex: 0, totalPages: 1, layoutServices: services };
    const segments = buildSegments([textRun('first'), textRun('second')], environment);
    const lines = layoutLines(measureContext(), segments, 300, 0, 1);

    expect(lines).toHaveLength(1);
    expect(lines[0]?.segments.reduce((sum, segment) => sum + segment.measuredWidth, 0)).toBe(77);
    expect(lines[0]?.segments.map(segment => 'text' in segment ? segment.text : '').join('')).toBe('firstsecond');
  });

  it('keeps cross-slot scalar spans in one unbreakable grapheme', () => {
    const ctx = measureContext();
    const services = createLayoutServices(model(), { measureContext: ctx });
    const segments = buildSegments([textRun('a\u0301', {
      fontFamily: 'ASCII Face',
      fontFamilyHighAnsi: 'HANSI Face',
    })], { pageIndex: 0, totalPages: 1, layoutServices: services });
    const text = segments.filter((segment) => 'text' in segment);

    expect(text.map((segment) => 'text' in segment
      ? [segment.text, segment.fontFamily, segment.joinPrev ?? false]
      : null)).toEqual([
        ['a', 'ASCII Face', false],
        ['\u0301', 'HANSI Face', true],
      ]);
    const lines = layoutLines(ctx, segments, 8, 0, 1);
    expect(lines).toHaveLength(1);
    expect(lines[0].segments.map((segment) => 'text' in segment ? segment.text : '')).toEqual(['a', '\u0301']);
  });

  // A measuring context whose "Symbol" face (when `installed`) is symbol-
  // encoded: it draws codes 0x21..0xFE bare and F0-shifted with one glyph each.
  // Every other text has width by character, so the context is conclusive.
  function symbolHostContext(installed: boolean | string): CanvasRenderingContext2D {
    const face = `"${typeof installed === 'string' ? installed : 'Symbol'}"`;
    const ctx = {
      font: '',
      letterSpacing: '0px',
      fontKerning: 'auto',
      measureText(text: string) {
        const cp = text.codePointAt(0) ?? 0;
        const code = cp >= 0xf000 ? cp - 0xf000 : cp;
        const owned = installed !== false && this.font.includes(face) && code >= 0x21 && code <= 0xfe;
        const width = owned ? 100 + code : cp >= 0xf000 ? 7 : 5 + (cp % 5);
        return {
          width: owned || text.length === 1 ? width : [...text].length * 8,
          actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
          fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
        };
      },
    };
    return ctx as unknown as CanvasRenderingContext2D;
  }

  const symbolText = (installed: boolean | string, runs: DocRun[]) => {
    const services = createLayoutServices(model(), { measureContext: symbolHostContext(installed) });
    return buildSegments(runs, { pageIndex: 0, totalPages: 1, layoutServices: services })
      .filter((segment) => 'text' in segment)
      .map((segment) => segment as { text: string; fontFamily?: string | null });
  };
  const symbol = { fontFamily: 'Symbol', fontFamilyHighAnsi: 'Symbol' };

  it('converts Symbol text, bare and private-use, when the measured face lacks it (#2177)', () => {
    const text = symbolText(false, [textRun('abcp', symbol), textRun('\uF061\uF0E5', symbol)]);
    expect(text.map((segment) => segment.text).join('')).toBe('αβχπα∑');
    expect(text.every((segment) => segment.fontFamily !== 'Symbol')).toBe(true);
  });

  it('sets the line of converted symbol text by its symbol font, not by the face that paints it', () => {
    const lineOf = (installed: boolean, rule?: 'exact') => {
      const ctx = symbolHostContext(installed);
      const services = createLayoutServices(model(), { measureContext: ctx });
      const segments = buildSegments([textRun('x', { fontSize: 10 }), textRun('\uF0B7', { ...symbol, fontSize: 10 })], {
        pageIndex: 0, totalPages: 1, layoutServices: services, ...(rule ? { lineSpacing: { rule, value: 10 } } : {}),
      });
      return layoutLines(ctx, segments, 500, 0, 1)[0]!;
    };
    expect(lineOf(false).ascent).toBeCloseTo(10 * 2059 / 2048, 6);
    expect(lineOf(false).descent).toBeCloseTo(10 * 450 / 2048, 6);
    // The host's symbol-encoded face is measured, and exact spacing takes no box.
    expect(lineOf(true).ascent).toBeCloseTo(8, 6);
    expect(lineOf(false, 'exact').ascent).toBeCloseTo(8, 6);
  });

  it('judges each scalar against the face its rFonts slot selects', () => {
    // §17.3.2.26: PUA scalars take the hAnsi slot. A Unicode-encoded Symbol on
    // ascii does not decide them; the installed Wingdings on hAnsi keeps them.
    const text = symbolText('Wingdings', [textRun('\uF0B7\uF0A7', { fontFamily: 'Symbol', fontFamilyHighAnsi: 'Wingdings' })]);
    expect(text.map((segment) => segment.text).join('')).toBe('\uF0B7\uF0A7');
  });

  it('judges symbol text against the complete route it paints with, named fallbacks included', () => {
    // An embedded Symbol (listed in the font table) resolves to its private
    // alias, whose route continues with the authored "Symbol": a code the
    // alias lacks paints in the installed, symbol-encoded host Symbol, so it
    // is kept.
    const services = createLayoutServices(model({ fontFamilyClasses: { Symbol: 'roman' } }), {
      measureContext: symbolHostContext(true),
      embeddedRoutes: [{ requestedFamily: 'Symbol', resolvedFamily: 'Embedded Symbol Alias 2177',
        weight: 400, style: 'normal', resourceIdentity: 'embedded-symbol-2177' }],
    });
    const text = buildSegments([textRun('\uF062', symbol)], { pageIndex: 0, totalPages: 1, layoutServices: services })
      .filter((segment) => 'text' in segment) as { text: string }[];
    expect(text.map((segment) => segment.text).join('')).toBe('\uF062');
  });

  it('keeps the codes a symbol-encoded host face draws in that face', () => {
    const text = symbolText(true, [textRun('a\uF062', symbol)]);
    expect(text.map((segment) => segment.text).join('')).toBe('a\uF062');
    expect(text.every((segment) => segment.fontFamily === 'Symbol')).toBe(true);
  });

  it('normalizes service-backed w:sym private encoding before measurement and paint', () => {
    const services = createLayoutServices(model(), { measureContext: measureContext() });
    const segments = buildSegments([textRun('\uF0B0', {
      fontFamily: 'Symbol',
      fontFamilyHighAnsi: 'Symbol',
      fontFamilyEastAsia: 'Symbol',
    })], { pageIndex: 0, totalPages: 1, layoutServices: services });
    const text = segments.filter((segment) => 'text' in segment);

    expect(text).toHaveLength(1);
    expect(text[0]).toMatchObject({ text: '°' });
    expect((text[0] as { fontFamily?: string | null }).fontFamily).not.toBe('Symbol');
  });

  it('carries the w:kern threshold through the text service measure adapter', () => {
    let fontKerning: CanvasFontKerning = 'auto';
    const states: CanvasFontKerning[] = [];
    const ctx = {
      font: '',
      letterSpacing: '0px',
      get fontKerning() { return fontKerning; },
      set fontKerning(value: CanvasFontKerning) { fontKerning = value; },
      measureText(text: string) {
        states.push(fontKerning);
        const width = fontKerning === 'normal' ? 40 : fontKerning === 'none' ? 30 : 20;
        return {
          width: text ? width : 0,
          actualBoundingBoxAscent: 8,
          actualBoundingBoxDescent: 2,
          fontBoundingBoxAscent: 8,
          fontBoundingBoxDescent: 2,
        } as TextMetrics;
      },
    } as unknown as CanvasRenderingContext2D;
    const services = createLayoutServices(model(), { measureContext: ctx });
    const environment: LineLayoutEnvironment = { pageIndex: 0, totalPages: 1, layoutServices: services };
    const measure = (kerning: number) => {
      const segments = buildSegments([textRun('AV', { fontSize: 10, kerning })], environment);
      return layoutLines(ctx, segments, 300, 0, 1)[0].segments[0].measuredWidth;
    };

    expect(measure(5)).toBe(40);
    expect(measure(20)).toBe(30);
    expect(states).toContain('normal');
    expect(states).toContain('none');
    expect(ctx.fontKerning).toBe('auto');
  });

  it('measures an explicitly unkerned WordprocessingML run and restores the canvas state', () => {
    let fontKerning: CanvasFontKerning = 'auto';
    const states: CanvasFontKerning[] = [];
    const ctx = {
      font: '',
      letterSpacing: '0px',
      get fontKerning() { return fontKerning; },
      set fontKerning(value: CanvasFontKerning) { fontKerning = value; },
      measureText(text: string) {
        states.push(fontKerning);
        return {
          width: text.length * 10,
          actualBoundingBoxAscent: 8,
          actualBoundingBoxDescent: 2,
          fontBoundingBoxAscent: 8,
          fontBoundingBoxDescent: 2,
        } as TextMetrics;
      },
    } as unknown as CanvasRenderingContext2D;
    const services = createLayoutServices(model(), { measureContext: ctx });

    services.text.shape({
      text: 'AV', fontSizePt: 10, weight: 400, style: 'normal', measure: true,
      fonts: { ascii: 'Authored Sans' }, kerning: false,
    });

    expect(states).toContain('none');
    expect(ctx.fontKerning).toBe('auto');
  });

  it('preserves the Canvas kerning policy for non-WordprocessingML text', () => {
    let fontKerning: CanvasFontKerning = 'auto';
    const states: CanvasFontKerning[] = [];
    const ctx = {
      font: '',
      letterSpacing: '0px',
      get fontKerning() { return fontKerning; },
      set fontKerning(value: CanvasFontKerning) { fontKerning = value; },
      measureText(text: string) {
        states.push(fontKerning);
        return {
          width: text.length * 10,
          actualBoundingBoxAscent: 8,
          actualBoundingBoxDescent: 2,
          fontBoundingBoxAscent: 8,
          fontBoundingBoxDescent: 2,
        } as TextMetrics;
      },
    } as unknown as CanvasRenderingContext2D;
    const services = createLayoutServices(model(), { measureContext: ctx });

    services.text.shape({
      text: 'VML', fontSizePt: 10, weight: 400, style: 'normal', measure: true,
      fonts: { ascii: 'Authored Sans' },
    });

    expect(states).toContain('auto');
    expect(ctx.fontKerning).toBe('auto');
  });

  it('projects finite Canvas ink metrics for retained trim geometry', () => {
    const ctx = {
      ...measureContext(),
      measureText: () => ({
        width: 10,
        actualBoundingBoxLeft: 2,
        actualBoundingBoxRight: 11,
        actualBoundingBoxAscent: 7,
        actualBoundingBoxDescent: 3,
        fontBoundingBoxAscent: 8,
        fontBoundingBoxDescent: 4,
      } as TextMetrics),
    } as unknown as CanvasRenderingContext2D;
    const services = createLayoutServices(model(), { measureContext: ctx });

    const shaped = services.text.shape({
      text: 'X', fontSizePt: 10, weight: 400, style: 'normal', measure: true,
      fonts: { ascii: 'Authored Sans' },
    });

    expect(shaped).toMatchObject({
      advancePt: 10,
      ascentPt: 8,
      descentPt: 4,
      inkBounds: { xMinPt: -2, xMaxPt: 11, ascentPt: 7, descentPt: 3 },
    });
  });

  it('uses the byte-identical Canvas route in the service measurer and line probes', () => {
    const fonts: string[] = [];
    let font = '';
    const ctx = {
      ...measureContext(),
      get font() { return font; },
      set font(value: string) { font = value; fonts.push(value); },
    } as CanvasRenderingContext2D;
    const services = createLayoutServices(model({
      fontFamilyClasses: { 'Roman Face': 'roman' },
    }), { measureContext: ctx });
    const shaped = services.text.shape({
      text: 'AV', fontSizePt: 10, fonts: { ascii: 'Roman Face' },
    });
    const span = shaped.spans[0] as NonNullable<typeof shaped.spans[0]>;
    const expected = canvasFontString(span.fontRoute, 10, 400, 'normal');
    expect(fonts).toContain(expected);

    fonts.length = 0;
    const segments = buildSegments([textRun('AVA', { fontFamily: 'Roman Face' })], {
      pageIndex: 0, totalPages: 1, layoutServices: services,
    });
    layoutLines(ctx, segments, 300, 0, 1);
    expect(fonts.filter(Boolean)).toEqual(expect.arrayContaining([expected]));
    expect(segments[0]).toMatchObject({ fontRoute: span.fontRoute });
  });

  it('keeps hint-protected eastAsia text on non-cs formatting inside an rtl run', () => {
    const services = createLayoutServices(model(), { measureContext: measureContext() });
    const run = textRun('A国', {
      fontFamily: 'Latin Face',
      fontFamilyEastAsia: 'EA Face',
      fontFamilyCs: 'CS Face',
      fontHint: 'eastAsia',
      langEastAsia: 'zh-cn',
      rtl: true,
      cs: true,
      fontSize: 10,
      fontSizeCs: 20,
      bold: false,
      boldCs: true,
    });
    const segments = buildSegments([run], { pageIndex: 0, totalPages: 1, layoutServices: services });
    const textSegments = segments.filter((segment) => 'text' in segment && segment.text.length > 0);

    expect(textSegments.map((segment) => 'text' in segment ? {
      text: segment.text,
      fontFamily: segment.fontFamily,
      fontSize: segment.fontSize,
      bold: segment.bold,
    } : null)).toEqual([
      { text: 'A', fontFamily: 'CS Face', fontSize: 20, bold: true },
      { text: '国', fontFamily: 'EA Face', fontSize: 10, bold: false },
    ]);
    expect(textSegments.map((segment) => 'text' in segment
      ? segment.textShapeRequest?.fonts.complexScript === 'CS Face' && segment.textShapeRequest?.complexScript
      : false)).toEqual([true, false]);
  });

  it('classifies Latin runs with a resolved eastAsia axis only on an active useFELayout line grid', () => {
    const hinted = textRun('Hinted Latin title', {
      fontFamilyEastAsia: 'EA Face',
      fontHint: 'eastAsia',
      langEastAsia: 'ja-jp',
    });
    const unhinted = textRun('Unhinted Latin title', {
      fontFamilyEastAsia: 'EA Face',
      fontHint: null,
      langEastAsia: 'ja-jp',
    });
    const off = buildSegments([hinted, unhinted], { pageIndex: 0, totalPages: 1 });
    const on = buildSegments(
      [hinted, unhinted],
      { pageIndex: 0, totalPages: 1, compat: compatProfile({ useFeLayout: true }), lineGridActive: true },
    );

    expect(off.filter((segment) => 'text' in segment)
      .every((segment) => !('metricEastAsian' in segment))).toBe(true);
    expect(on.filter((segment) => 'text' in segment)
      .every((segment) => 'metricEastAsian' in segment && segment.metricEastAsian === true)).toBe(true);
  });

  it('keeps a single pure-CJK hint-protected rtl span on non-cs formatting', () => {
    const services = createLayoutServices(model(), { measureContext: measureContext() });
    const [segment] = buildSegments([textRun('国', {
      fontFamily: 'Latin Face', fontFamilyEastAsia: 'EA Face', fontFamilyCs: 'CS Face',
      fontHint: 'eastAsia', langEastAsia: 'zh-cn', rtl: true, cs: true,
      fontSize: 10, fontSizeCs: 20, bold: false, boldCs: true,
    })], { pageIndex: 0, totalPages: 1, layoutServices: services });

    expect(segment).toMatchObject({ text: '国', fontSize: 10, bold: false, fontFamily: 'EA Face' });
    expect('text' in segment && segment.textShapeRequest?.complexScript).toBe(false);
  });

  it('classifies a CJK-hinted field result on its inherited East Asian axis', () => {
    const services = createLayoutServices(model(), { measureContext: measureContext() });
    const field: InternalFieldRun & { type: 'field' } = {
      type: 'field', fieldType: 'other', instruction: 'REF cjk', fallbackText: '国',
      bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'Latin Face', background: null,
      vertAlign: null, fontFamilyEastAsia: 'EA Face', fontHint: 'eastAsia',
      langEastAsia: 'zh-cn', rtl: true, cs: true, fontFamilyCs: 'CS Face',
      fontSizeCs: 20, boldCs: true, italicCs: true,
    };
    const [segment] = buildSegments([field as DocRun], {
      pageIndex: 0, totalPages: 1, layoutServices: services,
    });

    expect(segment).toMatchObject({ text: '国', fontSize: 10, bold: false, italic: false });
    expect('text' in segment && segment.textShapeRequest).toMatchObject({
      fontHint: 'eastAsia', eastAsiaLanguage: 'zh-cn', complexScript: false,
    });
  });

  it('applies inherited complex-script font, size, and style to an RTL field result', () => {
    const services = createLayoutServices(model(), { measureContext: measureContext() });
    const field: InternalFieldRun & { type: 'field' } = {
      type: 'field', fieldType: 'other', instruction: 'REF rtl', fallbackText: 'A',
      bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'Latin Face', background: null,
      vertAlign: null, rtl: true, cs: true, fontFamilyCs: 'CS Face',
      fontSizeCs: 20, boldCs: true, italicCs: true, langBidi: 'ar-sa',
    };
    const [segment] = buildSegments([field as DocRun], {
      pageIndex: 0, totalPages: 1, layoutServices: services,
    });

    expect(segment).toMatchObject({ text: 'A', fontSize: 20, bold: true, italic: true, rtl: true });
    expect('text' in segment && segment.textShapeRequest).toMatchObject({
      complexScript: true,
      fonts: { complexScript: 'CS Face' },
    });
  });

  it('plumbs the selected eastAsia font charset from fontTable into slot selection', () => {
    const doc = model() as InternalDocxDocumentModel;
    doc.fontFamilyCharsets = { 'EA Face': '86' };
    const services = createLayoutServices(doc, { measureContext: measureContext() });
    const shaped = services.text.shape({
      text: '\u0100',
      fontSizePt: 10,
      fontHint: 'eastAsia',
      eastAsiaLanguage: 'ja-jp',
      fonts: { ascii: 'Latin Face', highAnsi: 'Latin Face', eastAsia: 'EA Face' },
    });

    expect(shaped.spans[0]?.script).toBe('eastAsia');
  });

  it('makes local availability, geometry, diagnostics, and fingerprints truthful and worker-stable', () => {
    const fonts: string[] = [];
    const ctx = {
      ...measureContext(),
      get font() { return fonts.at(-1) ?? ''; },
      set font(value: string) { fonts.push(value); },
      measureText(text: string) {
        const width = (fonts.at(-1) ?? '').includes('__local_times_bi') ? 17 : 5;
        return {
          width: text.length * width,
          actualBoundingBoxAscent: 8,
          actualBoundingBoxDescent: 2,
          fontBoundingBoxAscent: 8,
          fontBoundingBoxDescent: 2,
        } as TextMetrics;
      },
    } as CanvasRenderingContext2D;
    const localMetrics = {
      'times new roman:700:italic': {
        family: '__local_times_bi', lineHeightRatio: 1.2,
        requestedFamily: 'Times New Roman', weight: 700, style: 'italic' as const,
      },
    };
    const shape = (services: ReturnType<typeof createLayoutServices>) => services.text.shape({
      text: 'AV', fontSizePt: 10, weight: 700, style: 'italic',
      fonts: { ascii: 'Times New Roman' },
    });
    const present = createLayoutServices(model(), { measureContext: ctx, localMetrics });
    const worker = createLayoutServices(model(), { measureContext: ctx, localMetrics });
    const absent = createLayoutServices(model(), { measureContext: ctx, localMetrics: {} });

    expect(shape(present).spans[0]?.font).toMatchObject({ source: 'local', resolvedFamily: '__local_times_bi' });
    expect(shape(present).advancePt).toBe(34);
    expect(shape(absent).spans[0]?.font).toMatchObject({
      source: 'native', resolvedFamily: 'Times New Roman',
      route: { familyList: '"Times New Roman", sans-serif', scope: 'native' },
    });
    expect(shape(absent).advancePt).toBe(10);
    expect(present.text.fingerprint).toBe(worker.text.fingerprint);
    expect(present.text.fingerprint).not.toBe(absent.text.fingerprint);
  });

  it('keeps embedded resource metrics separate from local-font resolution', () => {
    const family = 'Arbitrary Embedded Face';
    const alias = '__ooxml_docx_embedded_arbitrary';
    const services = createLayoutServices(model({
      embeddedFonts: [{
        fontName: family,
        style: 'regular',
        partPath: 'word/fonts/font1.odttf',
        fontKey: '{00000000-0000-0000-0000-000000000000}',
      }],
    }), {
      measureContext: measureContext(),
      embeddedRoutes: [{ requestedFamily: family, resolvedFamily: alias,
        weight: 400, style: 'normal', resourceIdentity: `embedded:${alias}` }],
      fontMetrics: {
        'arbitrary embedded face': {
          family: alias,
          requestedFamily: family,
          weight: 400,
          style: 'normal',
          sourceIdentity: `embedded:${alias}`,
          eastAsianLineHeightRatio: 1.43,
        },
      },
    });

    expect(services.text.shape({
      text: '国',
      fontSizePt: 10,
      fonts: { eastAsia: family },
    }).spans[0]?.font).toMatchObject({
      source: 'embedded',
      requestedFamily: family,
      resolvedFamily: alias,
    });
    expect(services.text.fontMetrics?.['arbitrary embedded face'])
      .toMatchObject({ eastAsianLineHeightRatio: 1.43 });
  });

  it('uses each document’s isolated embedded registration for measurement and paint', () => {
    const requestedFamily = 'Shared Authored Face';
    const document = model({ embeddedFonts: [{
      fontName: requestedFamily, style: 'regular',
      partPath: 'word/fonts/shared.ttf', fontKey: '',
    }] });
    const makeServices = (alias: string, ratio: number) => createLayoutServices(document, {
      measureContext: measureContext(),
      embeddedRoutes: [{
        requestedFamily, resolvedFamily: alias, weight: 400, style: 'normal',
        resourceIdentity: `embedded:${alias}`,
      }],
      fontMetrics: { 'shared authored face': {
        family: alias, requestedFamily, weight: 400, style: 'normal',
        sourceIdentity: `embedded:${alias}`, lineHeightRatio: ratio,
        unicodeRanges: [[0x41, 0x5a]],
      } },
    });
    const first = makeServices('__ooxml_docx_embedded_first', 1.1);
    const second = makeServices('__ooxml_docx_embedded_second', 1.4);
    const request = { text: 'A', fontSizePt: 10, fonts: { ascii: requestedFamily } };
    expect(first.text.shape(request).spans[0]?.font).toMatchObject({
      resolvedFamily: '__ooxml_docx_embedded_first',
      resourceIdentity: 'embedded:__ooxml_docx_embedded_first',
    });
    expect(second.text.shape(request).spans[0]?.font).toMatchObject({
      resolvedFamily: '__ooxml_docx_embedded_second',
      resourceIdentity: 'embedded:__ooxml_docx_embedded_second',
    });
    const lineRatio = (services: typeof first) => {
      const [segment] = buildSegments([textRun('A', { fontFamily: requestedFamily })], {
        pageIndex: 0, totalPages: 1, layoutServices: services,
        resolvedLocalFonts: services.text.fontMetrics,
      });
      return 'text' in segment ? segment.resolvedLineHeightRatio : undefined;
    };
    expect(lineRatio(first)).toBe(1.1);
    expect(lineRatio(second)).toBe(1.4);
  });

  it('sizes a matching authored embedded tuple from its own metric', () => {
    const embeddedAlias = '__ooxml_docx_embedded_calibri';
    const services = createLayoutServices(model(), {
      measureContext: measureContext(),
      embeddedRoutes: [{ requestedFamily: 'Calibri', resolvedFamily: embeddedAlias,
        weight: 400, style: 'normal', resourceIdentity: `embedded:${embeddedAlias}` }],
      fontMetrics: { calibri: { family: embeddedAlias,
        requestedFamily: 'Calibri', weight: 400, style: 'normal',
        sourceIdentity: `embedded:${embeddedAlias}`, lineHeightRatio: 1.11 } },
    });
    const [segment] = buildSegments([textRun('A', { fontFamily: 'Calibri' })], {
      pageIndex: 0, totalPages: 1, layoutServices: services,
      resolvedLocalFonts: services.text.fontMetrics,
    });
    expect(services.text.shape({ text: 'A', fontSizePt: 10,
      fonts: { ascii: 'Calibri' } }).spans[0]?.font).toMatchObject({
      source: 'embedded', resolvedFamily: embeddedAlias,
    });
    expect('text' in segment && segment.resolvedLineHeightRatio).toBe(1.11);
  });

  it('does not apply a regular embedded metric to an unavailable bold tuple', () => {
    const family = 'Arbitrary Embedded Face';
    const alias = '__ooxml_docx_embedded_regular';
    const document = model({
      embeddedFonts: [{
        fontName: family,
        style: 'regular',
        partPath: 'word/fonts/font1.odttf',
        fontKey: '{00000000-0000-0000-0000-000000000000}',
      }],
      body: [{
        type: 'paragraph',
        runs: [textRun('国', { fontFamilyEastAsia: family, bold: true })],
      } as DocxDocumentModel['body'][number]],
    });
    const services = createLayoutServices(document, {
      measureContext: measureContext(),
      embeddedRoutes: [{ requestedFamily: family, resolvedFamily: alias,
        weight: 400, style: 'normal', resourceIdentity: `embedded:${alias}` }],
      fontMetrics: {
        'arbitrary embedded face': {
          family: alias,
          requestedFamily: family,
          weight: 400,
          style: 'normal',
          sourceIdentity: `embedded:${alias}`,
          eastAsianLineHeightRatio: 1.43,
        },
      },
    });

    const [segment] = buildSegments((document.body[0] as DocParagraph).runs, {
      pageIndex: 0,
      totalPages: 1,
      layoutServices: services,
      resolvedLocalFonts: services.text.fontMetrics,
    });
    expect('text' in segment && segment.resolvedEastAsianLineHeightRatio).toBeUndefined();
  });

  it('does not promote one Canvas glyph probe into whole-font Word line geometry', () => {
    let font = '12px serif';
    const ctx = {
      ...measureContext(),
      get font() { return font; },
      set font(value: string) { font = value; },
      measureText(text: string) {
        const selected = font.includes('Unlisted CJK Face');
        return {
          width: selected ? 100 : 92,
          actualBoundingBoxAscent: selected ? 80 : 78,
          actualBoundingBoxDescent: selected ? 21 : 20,
          fontBoundingBoxAscent: selected ? 106 : 90,
          fontBoundingBoxDescent: selected ? 44 : 25,
        } as TextMetrics;
      },
    } as CanvasRenderingContext2D;
    const document = model({
      body: [{
        type: 'paragraph',
        runs: [
          textRun('国', { fontFamilyEastAsia: 'Unlisted CJK Face' }),
          textRun('語', { fontFamilyEastAsia: 'Fallback Only Face' }),
        ],
      } as DocxDocumentModel['body'][number]],
    });
    (document as unknown as { fontFamilyCharsets: Record<string, string> }).fontFamilyCharsets = {
      'Unlisted CJK Face': '80',
      'Fallback Only Face': '80',
    };
    const services = createLayoutServices(document, {
      measureContext: ctx,
    });

    // The probe can measure one selected glyph, but cannot establish the
    // face's code-page class or coverage of other scalars in this paragraph.
    expect(services.text.fontMetrics?.['unlisted cjk face']).toBeUndefined();
    expect(services.text.fontMetrics?.['fallback only face']).toBeUndefined();
    expect(font).toBe('12px serif');
  });

  it('takes one deeply immutable font-resource metric snapshot at the document boundary', () => {
    const callerMetric = {
      family: '__local_authored',
      lineHeightRatio: 1.25,
      requestedFamily: 'Authored Sans',
      weight: 400,
      style: 'normal' as const,
      sourceIdentity: 'embedded:test-face',
      synthesized: false,
    };
    const caller: Record<string, typeof callerMetric> = { 'authored sans:400:normal': callerMetric };
    const services = createLayoutServices(model(), {
      measureContext: measureContext(),
      fontMetrics: caller,
    });
    const before = services.text.fingerprint;

    callerMetric.family = '__mutated';
    callerMetric.lineHeightRatio = 99;
    caller['late face:400:normal'] = { ...callerMetric };

    expect(services.text.localMetrics).toEqual({
      'authored sans:400:normal': {
        family: '__local_authored',
        lineHeightRatio: 1.25,
        requestedFamily: 'Authored Sans',
        weight: 400,
        style: 'normal',
        sourceIdentity: 'embedded:test-face',
        synthesized: false,
      },
    });
    expect(Object.isFrozen(services.text.localMetrics)).toBe(true);
    expect(Object.isFrozen(services.text.localMetrics['authored sans:400:normal'])).toBe(true);
    expect(services.text.fingerprint).toBe(before);
  });

  it('derives generic fallback from fontTable family and pitch for each selected face', () => {
    const doc = model({
      body: [{
        type: 'paragraph',
        runs: [
          textRun('serif', { fontFamily: 'Garamond' }),
          textRun('sans', { fontFamily: 'Arial' }),
        ],
      } as DocxDocumentModel['body'][number]],
      fontFamilyClasses: {
        'Roman Face': 'roman',
        'Swiss Face': 'swiss',
        'Fixed Modern': 'modern',
        'Variable Modern': 'modern',
        'Default Modern': 'modern',
        'Auto Panose': 'auto',
      },
      fontFamilyPitches: {
        'Fixed Modern': 'fixed',
        'Variable Modern': 'variable',
      },
    });
    // §17.8.3.13 <w:panose1>: serif style 2 (Cove) fills an `auto` family.
    (doc as unknown as { fontFamilyPanoses: Record<string, string> }).fontFamilyPanoses = {
      'Auto Panose': '02020603050405020304',
      'Swiss Face': '02020603050405020304',
    };
    const services = createLayoutServices(doc, { measureContext: measureContext() });
    const generic = (family: string) => services.text.shape({
      text: 'x', fontSizePt: 10, fonts: { ascii: family },
    }).spans[0]?.font.genericFamily;

    expect(generic('Roman Face')).toBe('serif');
    expect(generic('Swiss Face')).toBe('sans-serif');
    expect(generic('Fixed Modern')).toBe('monospace');
    expect(generic('Variable Modern')).toBe('sans-serif');
    // An omitted pitch is `default`: §17.18.30 modern is monospace.
    expect(generic('Default Modern')).toBe('monospace');
    expect(generic('Auto Panose')).toBe('serif');
    // The recorded family wins over PANOSE.
    expect(generic('Swiss Face')).toBe('sans-serif');
    // Faces the font table does not describe take the default generic; the
    // family name is never classified.
    expect(generic('Garamond')).toBe('sans-serif');
    expect(generic('Arial')).toBe('sans-serif');
    expect(services.text.shape({
      text: 'x', fontSizePt: 10, fonts: { ascii: 'Roman Face' },
    }).spans[0]?.font.route).toMatchObject({
      familyList: expect.stringMatching(/^"Roman Face", "Noto Serif", "Times New Roman", serif(, |$)/),
      scope: 'native',
    });
  });

  // docx-034 regression and its counterpart: Latin text keeps every script
  // fallback after the generic (no host script face draws or sizes it), while
  // East Asian text (Han, Kana, Hangul) and Arabic text reach their library
  // faces before the generic, which a browser may map to a host face of the
  // same script. The decision follows the text each span paints, so a Latin
  // span of a run that also holds CJK keeps the Latin route.
  it('orders script fallbacks by the scripts of the text the route paints', () => {
    const services = createLayoutServices(model({
      fontFamilyClasses: { 'Latin Face': 'roman' },
    }), { measureContext: measureContext(), cjkFallback: 'jp' });
    const spans = (text: string, eastAsiaLanguage?: string) => services.text.shape({
      text, fontSizePt: 10, ...(eastAsiaLanguage ? { eastAsiaLanguage } : {}),
      fonts: { ascii: 'Latin Face', highAnsi: 'Latin Face', eastAsia: 'Latin Face', complexScript: 'Latin Face' },
    }).spans.map((span) => [span.text, span.font.route.familyList] as const);
    const before = (list: string, family: string) => list.indexOf(`"${family}"`) < list.indexOf(', serif');
    for (const [, list] of spans('Ab')) {
      expect(list.startsWith('"Latin Face", "Noto Serif", "Times New Roman", serif, ')).toBe(true);
      expect(before(list, 'Noto Serif JP')).toBe(false);
      expect(before(list, 'Noto Sans Arabic')).toBe(false);
    }
    for (const text of ['A一', 'Aあ', 'A한']) {
      const routed = spans(text);
      expect(routed.map(([part]) => part), text).toEqual(['A', text.slice(1)]);
      expect(before(routed[0]![1], 'Noto Serif JP'), text).toBe(false);
      expect(before(routed[1]![1], 'Noto Serif JP'), text).toBe(true);
      for (const [, list] of routed) expect(before(list, 'Noto Sans Arabic'), text).toBe(false);
    }
    // A Japanese-tagged Han span names its regional chain before the generic,
    // so the named-family coverage proof sees the face that paints it.
    for (const [, list] of spans('一', 'ja-JP')) expect(before(list, 'Noto Serif JP')).toBe(true);
    const [[, arabic]] = spans('ب') as [readonly [string, string]];
    expect(before(arabic, 'Noto Sans Arabic'), arabic).toBe(true);
    expect(before(arabic, 'Noto Serif Hebrew')).toBe(false);
    expect(before(arabic, 'Noto Serif JP')).toBe(false);
  });

  // The CJK region of a stack is chosen once per run (its languages and face
  // charsets), never from the Kana or Hangul of the text a fragment paints:
  // the `한` of a wrapped `あ한` run measures with the stack its run paints,
  // and a Hangul run whose w:lang@val alone changes keeps that stack.
  it('keeps the run region for Kana and Hangul fragments and Latin language changes', () => {
    const services = createLayoutServices(model({
      fontFamilyClasses: { 'Latin Face': 'roman' },
    }), { measureContext: measureContext(), cjkFallback: 'jp' });
    const route = (text: string, extra: object = {}) => services.text.shape({
      text, fontSizePt: 10, fonts: { eastAsia: 'Latin Face' }, ...extra,
    }).spans.map((span) => span.font.route.familyList);
    const [run] = route('あ한');
    expect(route('한', { substituteContext: { text: 'あ한', offset: 1 } })).toEqual([run]);
    expect(run!.indexOf('"Noto Serif JP"'), run).toBeGreaterThan(0);
    expect(run!.indexOf('"Noto Serif JP"'), run).toBeLessThan(run!.indexOf('"Noto Serif KR"'));
    const english = route('한', { language: 'en-US' });
    expect(route('한', { language: 'fr-FR' })).toEqual(english);
    expect(english[0]).toBe(route('あ', { language: 'en-US' })[0]);
  });

  // A line that wraps inside a run holding Latin and Han keeps the Latin box:
  // the `A` of `A一` alone on its line shapes, measures and paints with the
  // route of a Latin-only text, never with the CJK face's taller box.
  it('sizes a Latin-only wrapped fragment of a mixed run like Latin-only text', () => {
    const cjkFirst = (font: string) => /"Noto Serif JP"[^]*, serif/.test(font);
    const context = {
      font: '',
      letterSpacing: '0px',
      fontKerning: 'auto',
      measureText(this: { font: string }, text: string) {
        const [ascent, descent] = cjkFirst(this.font) ? [11, 4] : [8, 2];
        return {
          width: [...text].length * 8,
          actualBoundingBoxAscent: ascent,
          actualBoundingBoxDescent: descent,
          fontBoundingBoxAscent: ascent,
          fontBoundingBoxDescent: descent,
        };
      },
    } as unknown as CanvasRenderingContext2D;
    const services = createLayoutServices(model({
      fontFamilyClasses: { 'Latin Face': 'roman' },
    }), { measureContext: context, cjkFallback: 'jp' });
    const fonts = { ascii: 'Latin Face', highAnsi: 'Latin Face', eastAsia: 'Latin Face' };
    const box = (span: { ascentPt: number; descentPt: number; font: { route: { familyList: string } } }) =>
      [span.ascentPt, span.descentPt, span.font.route.familyList];
    const latinOnly = services.text.shape({ text: 'A', fontSizePt: 10, fonts }).spans[0]!;
    const wrapped = services.text.shape({
      text: 'A', fontSizePt: 10, fonts, substituteContext: { text: 'A一', offset: 0 },
    });
    expect(wrapped.spans.map(box)).toEqual([box(latinOnly)]);
    expect([wrapped.ascentPt, wrapped.descentPt]).toEqual([latinOnly.ascentPt, latinOnly.descentPt]);
    // The Han line of the same run takes the CJK route and its box.
    const han = services.text.shape({
      text: '一', fontSizePt: 10, fonts, substituteContext: { text: 'A一', offset: 1 },
    }).spans[0]!;
    expect(cjkFirst(`x ${han.font.route.familyList}`)).toBe(true);
    expect(han.ascentPt).toBeGreaterThan(latinOnly.ascentPt);
  });

  it('uses bounded consumer defaults only when no rFonts slot resolves', () => {
    const services = createLayoutServices(model(), { measureContext: measureContext() });

    expect(services.text.shape({
      text: 'Header 1', fontSizePt: 10, fonts: {},
    }).spans[0]?.font).toMatchObject({
      source: 'generic', requestedFamily: 'serif', genericFamily: 'serif',
      route: { familyList: 'serif', scope: 'generic' },
    });
    expect(services.text.shape({
      text: 'Header 1', fontSizePt: 10, fonts: { ascii: 'Arial' },
    }).spans[0]?.font).toMatchObject({
      source: 'native', requestedFamily: 'Arial', genericFamily: 'sans-serif',
    });
    expect(services.text.shape({
      text: '漢字', fontSizePt: 10, fonts: {},
    }).spans[0]?.font).toMatchObject({
      source: 'generic', requestedFamily: 'sans-serif', genericFamily: 'sans-serif',
      route: { familyList: 'sans-serif', scope: 'generic' },
    });
  });

  it('retains the full fallback route and fingerprint for a run-only face absent from fontTable', () => {
    const family = 'Times New Roman';
    const document = model({
      body: [{ type: 'paragraph', runs: [textRun('run-only', { fontFamily: family })] }],
    } as Partial<DocxDocumentModel>);
    const alternate = model({
      body: [{ type: 'paragraph', runs: [textRun('run-only', { fontFamily: 'Arial' })] }],
    } as Partial<DocxDocumentModel>);
    const services = createLayoutServices(document, { measureContext: measureContext() });
    const route = services.text.shape({
      text: 'x', fontSizePt: 10, fonts: { ascii: family },
    }).spans[0]?.font.route;

    expect(route).toMatchObject({
      familyList: normalizeFontFamilyUncached(family, {}, {}),
      scope: 'native',
    });
    expect(services.text.fingerprint).not.toBe(
      createLayoutServices(alternate, { measureContext: measureContext() }).text.fingerprint,
    );
  });

  it('retains the full fallback route and fingerprint for a theme-only face', () => {
    const family = 'Cambria';
    const services = createLayoutServices(model({ majorFont: family }), {
      measureContext: measureContext(),
    });
    const route = services.text.shape({
      text: 'x', fontSizePt: 10, fonts: {}, themeFonts: { ascii: family },
    }).spans[0]?.font.route;

    expect(route).toMatchObject({
      familyList: normalizeFontFamilyUncached(family, {}, {}),
      scope: 'native',
    });
    expect(services.text.fingerprint).not.toBe(
      createLayoutServices(model({ majorFont: 'Arial' }), {
        measureContext: measureContext(),
      }).text.fingerprint,
    );
  });

  it('inventories only successfully registered faces and labels Office replacements as substitutions', () => {
    const doc = model({
      majorFont: 'Calibri',
      embeddedFonts: [{ fontName: 'Broken Embedded', partPath: 'word/fonts/missing.odttf', fontKey: '', style: 'regular' }],
    });
    const failed = createLayoutServices(doc, {
      measureContext: measureContext(),
      ...sourceFontLayoutOptions(doc, []),
    });
    const missingEmbedded = failed.text.shape({ text: 'x', fontSizePt: 10, fonts: { ascii: 'Broken Embedded' } });
    const missingGoogle = failed.text.shape({ text: 'x', fontSizePt: 10, fonts: { ascii: 'Calibri' } });
    expect(missingEmbedded.spans[0]?.font.source).toBe('native');
    expect(missingEmbedded.diagnostics).toEqual([]);
    expect(missingGoogle.spans[0]?.font.source).toBe('native');

    const carlito = { family: 'Carlito', weight: '400', style: 'normal', status: 'loaded' } as FontFace;
    const loaded = createLayoutServices(doc, {
      measureContext: measureContext(),
      ...sourceFontLayoutOptions(doc, [carlito]),
    });
    const substituted = loaded.text.shape({ text: 'x', fontSizePt: 10, fonts: { ascii: 'Calibri' } });
    expect(substituted.spans[0]?.font).toMatchObject({ source: 'substitute', resolvedFamily: 'Carlito' });
    expect(substituted.diagnostics[0]?.message).toMatch(/implementation-dependent/i);
    // CSS font matching: a regular-only loaded substitute still paints bold
    // and italic (synthesized) instead of dropping to the host fallback.
    for (const [weight, style] of [[700, 'normal'], [400, 'italic'], [700, 'italic']] as const) {
      const styled = loaded.text.shape({ text: 'x', fontSizePt: 10, fonts: { ascii: 'Calibri' }, weight, style });
      expect(styled.spans[0]?.font).toMatchObject({ source: 'substitute', resolvedFamily: 'Carlito', weight, style });
      expect(styled.spans[0]?.font.route.familyList).toMatch(/^"ooxml-font-source-test-\d+", "Carlito"/);
    }
  });

  it('keeps a loaded source family whatever its face descriptors declare', () => {
    const doc = model({ majorFont: 'Calibri' });
    // Oblique (with an angle range), a weight range and a stretch: CSS
    // matching paints the family for every tuple, so none may be filtered.
    for (const descriptors of [
      { style: 'oblique', weight: '400', stretch: 'normal' },
      { style: 'oblique 10deg 20deg', weight: '100 900', stretch: 'condensed' },
      { style: 'normal', weight: '350', stretch: '75%' },
    ]) {
      const face = { family: 'Review Served', unicodeRange: 'U+0-10FFFF', sourceIndex: 0, face: {} as FontFace, ...descriptors };
      for (const [requested, substitution] of [
        ['Review Missing', { family: 'Review Served' }],
        ['Review Served', undefined],
      ] as const) {
        const services = createLayoutServices(doc, {
          measureContext: measureContext(),
          fontSubstitutes: [{ for: 'Review Missing', use: 'Review Served' }],
          sourceFonts: {
            names: [requested],
            loaded: {
              faces: [face],
              substitutions: new Map(substitution ? [['review missing', substitution]] : []),
              regularAliases: new Map(),
              families: new Map([['review served', 'ooxml-font-source-test-0']]),
            },
            lineMetrics: servedFontLineMetrics,
          },
        });
        for (const [weight, style] of [[400, 'normal'], [700, 'normal'], [400, 'italic'], [700, 'italic']] as const) {
          const shaped = services.text.shape({ text: 'x', fontSizePt: 10, fonts: { ascii: requested }, weight, style });
          expect(shaped.spans[0]?.font, `${descriptors.style} ${requested} ${weight} ${style}`).toMatchObject({
            source: substitution ? 'substitute' : 'source', resolvedFamily: 'Review Served',
          });
          // The served family paints through this document's private family.
          expect(shaped.spans[0]?.font.route.familyList).toMatch(/^"ooxml-font-source-test-0", "Review Served"/);
        }
      }
    }
  });

  describe('w:altName font lookup (§17.8.3.1)', () => {
    const classes = Object.fromEntries(['Review Primary', 'Review Other', 'Review Later'].map((name) => [name, 'swiss']));
    const altDoc = (fontFamilyAltNames: Record<string, string[]>) =>
      ({ ...model({ fontFamilyClasses: classes }), fontFamilyAltNames }) as DocxDocumentModel;
    const face = (family: string) => ({
      family, unicodeRange: 'U+0-10FFFF', sourceIndex: 0, face: {} as FontFace,
      style: 'normal', weight: '400', stretch: 'normal',
    });
    const services = (
      doc: DocxDocumentModel,
      served: string[],
      installedFamilies: string[] = [],
      substitutions: [string, string][] = [],
    ) => createLayoutServices(doc, {
      measureContext: measureContext(),
      installedFamilies,
      sourceFonts: {
        names: ['Review Primary', 'Review Other', 'Review Absent', 'Review Served', 'Review Later'],
        loaded: {
          faces: served.map(face),
          substitutions: new Map(substitutions.map(([name, family]) => [name.toLowerCase(), { family }])),
          regularAliases: new Map(),
          families: new Map(served.map((family, index) => [family.toLowerCase(), `ooxml-font-source-test-${index}`])),
        },
        lineMetrics: servedFontLineMetrics,
      },
    });
    const font = (service: ReturnType<typeof services>, family = 'Review Primary') =>
      service.text.shape({ text: 'x', fontSizePt: 10, fonts: { ascii: family } }).spans[0]!.font;
    const doc = altDoc({ 'Review Primary': ['Review Absent', 'Review Served', 'Review Later'] });

    it('resolves an unavailable family to the first alternate with a face, under that face', () => {
      const alternate = font(services(doc, ['Review Served', 'Review Later']));
      expect(alternate).toMatchObject({ source: 'source', resolvedFamily: 'Review Served' });
      expect(alternate.route.familyList).toMatch(
        /^"ooxml-font-source-test-0", "Review Served", "Review Primary", "Review Absent", "ooxml-font-source-test-0", "Review Served", "ooxml-font-source-test-1", "Review Later", /,
      );
      // The alternates belong to the primary name only.
      expect(font(services(doc, ['Review Served']), 'Review Later')).toMatchObject({ source: 'native' });
    });

    it('never displaces a face of the authored family or an installed authored family', () => {
      expect(font(services(doc, ['Review Primary', 'Review Served'])))
        .toMatchObject({ source: 'source', resolvedFamily: 'Review Primary' });
      expect(font(services(doc, ['Review Served'], ['review primary'])))
        .toMatchObject({ source: 'native', resolvedFamily: 'Review Primary' });
    });

    it('names no alternate in the list of a family that was located', () => {
      // The alternates locate a font; they are not glyph fallbacks of one that was found.
      for (const located of [
        font(services(doc, ['Review Primary', 'Review Served'])),
        font(services(doc, ['Review Served'], ['review primary'])),
      ]) {
        expect(located.route.familyList).not.toContain('Review Served');
        expect(located.route.familyList).not.toContain('Review Absent');
      }
    });

    it('leaves an installed earlier alternate to CSS matching on the native list', () => {
      const installed = font(services(doc, ['Review Served'], ['review absent']));
      expect(installed.source).toBe('native');
      expect(installed.route.familyList).toMatch(/^"Review Primary", "Review Absent", /);
    });

    it('prefers a served face of an alternate to its installed family, as a run naming the alternate does', () => {
      const both = services(doc, ['Review Served'], ['review served']);
      expect(font(both)).toMatchObject({ source: 'source', resolvedFamily: 'Review Served' });
      expect(font(both, 'Review Served')).toMatchObject({ source: 'source', resolvedFamily: 'Review Served' });
    });

    it('keeps a declared substitute for the authored name: the caller routes that name', () => {
      const substitute: [string, string][] = [['Review Primary', 'Review Stand In']];
      expect(font(services(doc, ['Review Stand In', 'Review Served'], [], substitute)))
        .toMatchObject({ source: 'substitute', resolvedFamily: 'Review Stand In' });
      // A substitute declared for an alternate serves a family with nothing else.
      expect(font(services(doc, ['Review Stand In'], [], [['Review Later', 'Review Stand In']])))
        .toMatchObject({ source: 'substitute', resolvedFamily: 'Review Stand In' });
    });

    it('finds an earlier alternate served only by a loaded application face', () => {
      const appFace = { family: 'Review Absent', status: 'loaded', weight: '400', style: 'normal' } as FontFace;
      vi.stubGlobal('document', { fonts: [appFace] });
      onTestFinished(() => { vi.unstubAllGlobals(); });
      const service = createLayoutServices(doc, {
        measureContext: measureContext(),
        sourceFonts: {
          names: ['Review Served'],
          loaded: {
            faces: [face('Review Served')],
            substitutions: new Map(),
            regularAliases: new Map(),
            families: new Map([['review served', 'ooxml-font-source-test-0']]),
          },
          lineMetrics: servedFontLineMetrics,
        },
      });
      expect(font(service)).toMatchObject({ source: 'css', resolvedFamily: 'Review Absent' });
    });

    it('registers no alternate for a name with a script-scoped substitution', () => {
      const scoped = createLayoutServices(doc, {
        measureContext: measureContext(),
        fontSubstitutes: [{ for: 'Review Primary', use: 'Review Served', script: 'arabic' }],
        sourceFonts: {
          names: ['Review Primary', 'Review Served'],
          loaded: {
            faces: [face('Review Served')],
            substitutions: new Map(),
            regularAliases: new Map(),
            families: new Map([['review served', 'ooxml-font-source-test-0']]),
          },
          lineMetrics: servedFontLineMetrics,
        },
      });
      expect(font(scoped).source).toBe('native');
    });

    it('fills only the tuples the authored name lacks, each from the first alternate that has it', () => {
      const embedded = (requestedFamily: string, style: 'normal' | 'italic') => ({
        requestedFamily, resolvedFamily: `ooxml-embedded-${requestedFamily}-${style}`,
        resourceIdentity: `embedded:${requestedFamily}:${style}`, weight: 400, style,
      });
      const service = createLayoutServices(doc, {
        measureContext: measureContext(),
        embeddedRoutes: [
          embedded('Review Primary', 'normal'),
          embedded('Review Served', 'normal'),
          embedded('Review Later', 'italic'),
        ],
      });
      const shaped = (style: 'normal' | 'italic') =>
        service.text.shape({ text: 'x', fontSizePt: 10, fonts: { ascii: 'Review Primary' }, style }).spans[0]!.font;
      expect(shaped('normal')).toMatchObject({ source: 'embedded', resolvedFamily: 'ooxml-embedded-Review Primary-normal' });
      expect(shaped('italic')).toMatchObject({ source: 'embedded', resolvedFamily: 'ooxml-embedded-Review Later-italic' });
    });

    it('consults no alternates for a name routed as a CSS generic keyword', () => {
      const generic = {
        ...model({ fontFamilyClasses: { serif: 'roman', SERIF: 'roman' } }),
        fontFamilyAltNames: { SERIF: ['Review Served'] },
      } as DocxDocumentModel;
      for (const name of ['serif', 'SERIF']) {
        const resolved = font(services(generic, ['Review Served']), name);
        expect(resolved.source).not.toBe('source');
        expect(resolved.route.familyList).not.toContain('Review Served');
      }
    });

    it('keeps the route of a font spelled like a generic keyword', () => {
      const named = model({ fontFamilyClasses: { serif: 'swiss', SERIF: 'swiss' } });
      const route = createLayoutServices(named, { measureContext: measureContext() }).text
        .shape({ text: '語', fontSizePt: 10, fonts: { eastAsia: 'SERIF' }, language: 'ja-JP' }).spans[0]!.font.route.familyList;
      expect(route).toMatch(/^"SERIF", /);
    });

    it('resolves every spelling of a name through its alternates', () => {
      const spellings = ['Review Primary', 'REVIEW PRIMARY', 'review primary'];
      const cased = {
        ...model({ fontFamilyClasses: Object.fromEntries(spellings.map((name) => [name, 'swiss'])) }),
        fontFamilyAltNames: { 'Review Primary': ['Review Served'] },
      } as DocxDocumentModel;
      const service = services(cased, ['Review Served']);
      for (const spelling of spellings) {
        expect(font(service, spelling)).toMatchObject({ source: 'source', resolvedFamily: 'Review Served' });
      }
    });

    it('tries each family\'s own alternates, never a registration made for another family', () => {
      const chained = altDoc({
        'Review Primary': ['Review Served'],
        'Review Other': ['Review Primary', 'Review Later'],
      });
      const service = services(chained, ['Review Served', 'Review Later']);
      expect(font(service)).toMatchObject({ resolvedFamily: 'Review Served' });
      expect(font(service, 'Review Other')).toMatchObject({ source: 'source', resolvedFamily: 'Review Later' });
    });
  });

  it('collects every currently representable math story, including rich text boxes and nested tables', () => {
    const math = (value: string) => ({
      type: 'math', nodes: [{ type: 'text', text: value }], display: false, fontSize: 10,
    });
    const paragraph = (value: string) => ({ type: 'paragraph', runs: [math(value)] });
    const table = (value: string) => ({
      type: 'table', rows: [{ cells: [{ content: [paragraph(value)] }] }],
    });
    const shapeWithRichTextBox = {
      type: 'shape',
      textBoxContent: [paragraph('shape-inline'), table('shape-table')],
    };
    const doc = model({
      body: [
        paragraph('body'),
        { type: 'paragraph', runs: [shapeWithRichTextBox] },
      ],
      headers: { default: { body: [table('header')] }, first: null, even: null },
      footers: { default: null, first: { body: [paragraph('footer')] }, even: null },
      footnotes: [{ id: '1', content: [table('footnote')] }],
      endnotes: [{ id: '2', content: [paragraph('endnote')] }],
    } as unknown as Partial<DocxDocumentModel>);
    const normalized = normalizeInternalDocumentModel(doc);
    const services = createLayoutServices(normalized.document, { measureContext: measureContext() });

    expect(normalized.mathOccurrences).toHaveLength(7);
    expect(normalized.mathOccurrences.map((occurrence) => occurrence.source)).toEqual(
      expect.arrayContaining([
        { story: 'textbox', storyInstance: 'body:body:1.0', path: [0, 0] },
        { story: 'textbox', storyInstance: 'body:body:1.0', path: [1, 0, 0, 0, 0] },
      ]),
    );
    for (const occurrence of normalized.mathOccurrences) {
      expect(occurrence.resourceKey).toBe(mathResourceKey(occurrence.source, 'inline'));
      expect(() => services.math.resolve(occurrence.resourceKey)).not.toThrow();
    }
  });

  it('keeps identical and private math contents out of public resource identity', () => {
    const first = { type: 'math', nodes: [{ type: 'text', text: 'PRIVATE-SENTINEL' }], display: false, fontSize: 10 };
    const second = { ...first, nodes: [{ type: 'text', text: 'PRIVATE-SENTINEL' }] };
    const doc = model({ body: [
      { type: 'paragraph', runs: [first] },
      { type: 'paragraph', runs: [second] },
    ] } as unknown as Partial<DocxDocumentModel>);
    const normalized = normalizeInternalDocumentModel(doc);
    const services = createLayoutServices(normalized.document);
    const keys = normalized.mathOccurrences.map((occurrence) => occurrence.resourceKey);

    expect(new Set(keys).size).toBe(2);
    expect(keys.join(' ')).not.toContain('PRIVATE-SENTINEL');
    expect(services.math.fingerprint).not.toContain('PRIVATE-SENTINEL');
  });

  it('resolves repeated math ASTs by structural keys after cloning without mutating input', () => {
    const mathRun = () => ({
      type: 'math', nodes: [{ type: 'text', text: 'same' }], display: false, fontSize: 10,
    });
    const paragraphs = [
      { type: 'paragraph', runs: [mathRun()] },
      { type: 'paragraph', runs: [mathRun()] },
    ] as unknown as Array<{ type: 'paragraph'; runs: DocRun[] }>;
    const doc = model({ body: paragraphs } as unknown as Partial<DocxDocumentModel>);
    const before = structuredClone(doc);
    const normalized = normalizeInternalDocumentModel(doc);
    const services = createLayoutServices(normalized.document);
    const normalizedParagraphs = normalized.document.body as unknown as typeof paragraphs;
    const environment = { pageIndex: 0, totalPages: 1, layoutServices: services };
    const first = buildSegments([...normalizedParagraphs[0].runs], environment)[0];
    const second = buildSegments([...normalizedParagraphs[1].runs], environment)[0];

    expect(doc).toEqual(before);
    expect(normalizedParagraphs[0]).not.toBe(paragraphs[0]);
    expect('mathResourceKey' in first && 'mathResourceKey' in second
      ? first.mathResourceKey === second.mathResourceKey
      : true).toBe(false);
  });

  it('requires runtime math handles to match available metadata exactly', () => {
    const doc = model({ body: [
      { type: 'paragraph', runs: [{ type: 'math', nodes: [], display: false, fontSize: 10 }] },
      { type: 'paragraph', runs: [{ type: 'math', nodes: [], display: true, fontSize: 10 }] },
    ] } as unknown as Partial<DocxDocumentModel>);
    const [availableOccurrence, unavailableOccurrence] = layoutSourceStore(doc).mathOccurrences;
    const available = { resourceKey: mathResourceKey(availableOccurrence.source, 'inline'), widthEm: 1, ascentEm: 0.8, descentEm: 0.2, diagnostics: [] };
    const unavailable = { resourceKey: mathResourceKey(unavailableOccurrence.source, 'display'), widthEm: 0, ascentEm: 0, descentEm: 0, available: false as const, diagnostics: [] };
    const drawable = {} as CanvasImageSource;

    expect(() => createLayoutServices(doc, { mathResources: [available], mathDrawables: new Map() }))
      .toThrow(/math metadata.*missing/i);
    expect(() => createLayoutServices(doc, {
      mathResources: [unavailable],
      mathDrawables: new Map([[unavailable.resourceKey, drawable]]),
    })).toThrow(/math metadata.*missing|extra/i);

    const services = createLayoutServices(doc, {
      mathResources: [available, unavailable],
      mathDrawables: new Map([[available.resourceKey, drawable]]),
    });
    expect(privateResourceLookupOf(services)?.keys).toEqual([available.resourceKey]);
  });

  it('gives main and worker factories identical fingerprints for identical successful snapshots', () => {
    const options = {
      measureContext: measureContext(),
      embeddedRoutes: [{ requestedFamily: 'Embedded', resolvedFamily: '__ooxml_docx_embedded_same',
        weight: 700, style: 'italic' as const, resourceIdentity: 'embedded:__ooxml_docx_embedded_same' }],
      localMetrics: { authored: { family: '__local_authored', lineHeightRatio: 1.25 } },
    };
    const main = createLayoutServices(model(), options);
    const worker = createLayoutServices(model(), { ...options, measureContext: measureContext() });

    expect(main.text.fingerprint).toBe(worker.text.fingerprint);
    expect(main.images.fingerprint).toBe(worker.images.fingerprint);
    expect(main.math.fingerprint).toBe(worker.math.fingerprint);
  });
});


it('retains CJK routes in registered and generic fonts with different service fingerprints', () => {
  const document = model({ majorFont: 'Calibri', minorFont: 'Calibri' });
  const options = { measureContext: measureContext(),
    ...sourceFontLayoutOptions(document, [{ family: 'Carlito', status: 'loaded', weight: '400', style: 'normal' }]),
  };
  const sc = createLayoutServices(document, { ...options, cjkFallback: 'sc' });
  const tc = createLayoutServices(document, { ...options, cjkFallback: 'tc' });
  expect(sc.text.fingerprint).not.toBe(tc.text.fingerprint);
  const request = { text: '漢', slot: 'eastAsia' as const, fonts: { eastAsia: 'Calibri' } };
  // The resolved substitute must keep its CJK fallback during measurement and paint.
  const scRun = sc.text.resolve(request);
  expect(scRun.route.familyList).toContain('Noto Sans SC');
  expect(tc.text.resolve(request).route.familyList).toContain('Noto Sans TC');
});


it('uses preserved DOCX language on Han-only runs and keeps authored fonts authoritative', () => {
  const document = model({ majorFont: 'Calibri', fontFamilyClasses: { SimSun: 'roman' } });
  // GB2312_CHARSET (0x86) in word/fontTable.xml marks the face as Simplified Chinese.
  (document as unknown as { fontFamilyCharsets: Record<string, string> }).fontFamilyCharsets = { SimSun: '86' };
  const services = createLayoutServices(document, {
    measureContext: measureContext(), cjkFallback: 'sc',
  });
  const japanese = services.text.resolve({
    text: '漢', fonts: { ascii: 'Calibri' }, slot: 'eastAsia', eastAsiaLanguage: 'ja-JP',
  }).route.familyList;
  expect(japanese.indexOf('Noto Sans JP')).toBeLessThan(japanese.indexOf('Noto Sans SC'));
  const chinese = services.text.resolve({
    text: '漢', fonts: { eastAsia: 'SimSun' }, slot: 'eastAsia', eastAsiaLanguage: 'ja-JP',
  }).route.familyList;
  expect(chinese.indexOf('Noto Serif SC')).toBeLessThan(chinese.indexOf('Noto Serif JP'));
  const latin = services.text.resolve({
    text: 'à', fonts: { ascii: 'Calibri' }, slot: 'eastAsia', eastAsiaLanguage: 'ja-JP',
  }).route.familyList;
  const neutralLatin = services.text.resolve({
    text: 'à', fonts: { ascii: 'Calibri' }, slot: 'eastAsia',
  }).route.familyList;
  expect(latin).toBe(neutralLatin);
});
