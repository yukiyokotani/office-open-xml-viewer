import { describe, expect, it } from 'vitest';
import { createLayoutServices, nativeRouteLineRequests } from './layout-runtime.js';
import { buildSegments, type LayoutTextSeg } from './line-layout.js';
import { createFontResolver, nativeRouteMetricKey, type NativeRouteLineMetric } from './layout/font-service.js';
import { documentFarEastFamilies } from './layout/production-services.js';
import { DEFAULT_DOCX_COMPAT_PROFILE } from './layout/compat-profile.js';
import { layoutSourceStore } from './layout-source-model-adapter.js';
import { indexedFontMetrics, measuredMetricForAuthoredClass, selectResourceMetric, projectedResourceMetric } from './line-breaker/font-metrics.js';
import { formatOrdinalNumber, type ResolvedFontMetric } from '@silurus/ooxml-core';
import { containsHanScript, fallbackScriptsOf } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import type { DocRun, DocxDocumentModel } from './types.js';

function run(text: string, fields: Partial<Record<string, unknown>> = {}): DocRun {
  return {
    type: 'text', text, fontFamily: 'Absent Serif 1843', fontSize: 11, bold: false, italic: false,
    underline: false, strikethrough: false, color: null, ...fields,
  } as DocRun;
}

describe('native route enumeration', () => {
  it('enumerates every native family list layout requests, per language, slot and tuple', () => {
    const runs = [
      run('Latin text'),
      run('Bold', { bold: true }),
      run('Italic bold', { bold: true, italic: true }),
      run('漢字 and Latin', { fontFamilyEastAsia: 'Absent Mincho 1843', langEastAsia: 'zh-CN' }),
      run('漢字', { fontFamilyEastAsia: 'Absent Mincho 1843', langEastAsia: 'ja-JP' }),
      run('かな', { fontFamilyEastAsia: 'Absent Gothic 1843' }),
    ];
    const empty = { default: null, first: null, even: null };
    const model = {
      section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
        marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
      body: [{ type: 'paragraph', runs, defaultFontFamily: 'Absent Serif 1843' }],
      headers: empty, footers: empty,
      fontFamilyClasses: { 'Absent Serif 1843': 'roman', 'Absent Mincho 1843': 'roman' },
    } as unknown as DocxDocumentModel;
    const options = { cjkFallback: 'kr' as const };
    const enumerated = new Set(nativeRouteLineRequests(model, model, options)
      .map(request => nativeRouteMetricKey(request.familyList, request.weight, request.style)));
    const layoutServices = createLayoutServices(model, options);
    const requested = new Set<string>();
    for (const authored of runs) {
      for (const segment of buildSegments([authored], { pageIndex: 0, totalPages: 1, layoutServices })) {
        const text = segment as LayoutTextSeg;
        if (text.fontSource !== 'native' || !text.fontRoute) continue;
        requested.add(nativeRouteMetricKey(text.fontRoute.familyList, text.bold ? 700 : 400,
          text.italic ? 'italic' : 'normal'));
      }
    }
    // Regional lists (zh-CN, ja-JP, the kr fallback) and three tuples occur.
    expect(requested.size).toBeGreaterThanOrEqual(5);
    for (const key of requested) expect(enumerated).toContain(key);
  });
});

describe('native route enumeration of mixed-script text', () => {
  const empty = { default: null, first: null, even: null };
  const modelOf = (texts: string[]) => ({
    section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
      marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
    body: [{ type: 'paragraph', runs: texts.map((text) => run(text)), defaultFontFamily: 'Absent Serif 1843' }],
    headers: empty, footers: empty,
    // No class: the sans-serif stack, which has library faces for every script.
    fontFamilyClasses: {},
  }) as unknown as DocxDocumentModel;
  const keysOf = (model: DocxDocumentModel) => nativeRouteLineRequests(model, model, {})
    .map((request) => nativeRouteMetricKey(request.familyList, request.weight, request.style));

  it('requests the list of a family with w:altName names both located and not located', () => {
    const model = { ...modelOf(['abc']), fontFamilyAltNames: { 'Absent Serif 1843': ['Other Name 1843'] } } as DocxDocumentModel;
    const keys = keysOf(model);
    for (const installedFamilies of [[], ['absent serif 1843']]) {
      const resolved = createLayoutServices(model, { installedFamilies }).text.resolve({ text: 'abc',
        fonts: { ascii: 'Absent Serif 1843' }, slot: 'ascii', weight: 400, style: 'normal' });
      expect(resolved.route.familyList.includes('Other Name 1843')).toBe(installedFamilies.length === 0);
      expect(keys).toContain(nativeRouteMetricKey(resolved.route.familyList, resolved.weight, resolved.style));
    }
  });

  it('requests the combined fallback list of a text with two complex scripts', () => {
    const text = 'مرحبا สวัสดี';
    const model = modelOf([text]);
    const layoutServices = createLayoutServices(model, {});
    const keys = keysOf(model);
    for (const slot of ['ascii', 'complexScript'] as const) {
      const resolved = layoutServices.text.resolve({ text, fonts: { ascii: 'Absent Serif 1843',
        complexScript: 'Absent Serif 1843' }, slot, weight: 400, style: 'normal' });
      expect(resolved.source).toBe('native');
      if (resolved.source !== 'native') continue;
      expect(keys).toContain(nativeRouteMetricKey(resolved.route.familyList, resolved.weight, resolved.style));
      // The single-script probes alone never produce this list.
      const single = keysOf(modelOf(['مرحبا']));
      expect(single).not.toContain(nativeRouteMetricKey(resolved.route.familyList, resolved.weight, resolved.style));
    }
  });

  // The lists layout really looks up for these runs: every native text
  // segment's route, taken from the production segment builder.
  const layoutKeys = (runs: DocRun[], options: { cjkFallback?: 'kr' } = {}) => {
    const model = modelOf([]);
    (model.body[0] as { runs: DocRun[] }).runs = runs;
    const layoutServices = createLayoutServices(model, options);
    const requested = new Set<string>();
    for (const segment of buildSegments(runs, { pageIndex: 0, totalPages: 1, layoutServices })) {
      const text = segment as LayoutTextSeg;
      if (text.fontSource !== 'native' || !text.fontRoute) continue;
      requested.add(nativeRouteMetricKey(text.fontRoute.familyList, text.bold ? 700 : 400,
        text.italic ? 'italic' : 'normal'));
    }
    const enumerated = new Set(nativeRouteLineRequests(model, model, options)
      .map((request) => nativeRouteMetricKey(request.familyList, request.weight, request.style)));
    return { requested, enumerated };
  };

  it('requests the list layout looks up for adjacent runs of one sequence', () => {
    for (const runs of [
      [run('مرحبا '), run('สวัสดี')],
      // A language-only seam is no sequence boundary.
      [run('مرحبا ', { lang: 'ar-SA' }), run('สวัสดี', { lang: 'th-TH' })],
      [run('مرحبا '), run('hello '), run('שלום '), run('สวัสดี')],
    ]) {
      const { requested, enumerated } = layoutKeys(runs);
      expect(requested.size).toBeGreaterThan(0);
      for (const key of requested) expect(enumerated).toContain(key);
    }
    // The cross-run list is one the single-run probes alone never produce.
    const joined = layoutKeys([run('مرحبا '), run('สวัสดี')]).requested;
    const alone = layoutKeys([run('مرحبا ')]).enumerated;
    expect([...joined].some((key) => !alone.has(key))).toBe(true);
  });

  it('requests the list of a fragment with its own Han presence and the sequence scripts', () => {
    for (const runs of [
      [run('漢 مرحبا สวัสดี')],
      [run('漢 '), run('مرحبا '), run('สวัสดี')],
      [run('مرحبا 漢 '), run('สวัสดี')],
    ]) {
      const { requested, enumerated } = layoutKeys(runs, { cjkFallback: 'kr' });
      expect(requested.size).toBeGreaterThan(0);
      for (const key of requested) expect(enumerated).toContain(key);
    }
  });

  it('keeps language probes apart from mixed-script probes of the same face', () => {
    // A language tag that spells a mixed-script key must not stand for it.
    const arabicHebrew = run('ب א', { langEastAsia: 'ja-JP' });
    const han = run('漢', { langEastAsia: '3:0' });
    const model = modelOf([]);
    const paragraph = (runs: DocRun[], defaultFontFamily: string) => ({ type: 'paragraph', runs, defaultFontFamily });
    (model as { body: unknown[] }).body = [paragraph([arabicHebrew], 'Absent Other 1843'), paragraph([han], 'Absent Other 1843')];
    const options = { cjkFallback: 'kr' as const };
    const layoutServices = createLayoutServices(model, options);
    const enumerated = new Set(nativeRouteLineRequests(model, model, options)
      .map((request) => nativeRouteMetricKey(request.familyList, request.weight, request.style)));
    const requested = new Set<string>();
    for (const segment of buildSegments([han], { pageIndex: 0, totalPages: 1, layoutServices })) {
      const text = segment as LayoutTextSeg;
      if (text.fontSource !== 'native' || !text.fontRoute) continue;
      requested.add(nativeRouteMetricKey(text.fontRoute.familyList, 400, 'normal'));
    }
    expect(requested.size).toBeGreaterThan(0);
    for (const key of requested) expect(enumerated).toContain(key);
  });

  it('joins the runs of a sequence whose complex-script usages interleave', () => {
    const cs = { cs: true, fontFamilyCs: 'Absent CS 1843' };
    const { requested, enumerated } = layoutKeys([run('مرحبا ', cs), run('สวัสดี', cs)]);
    expect(requested.size).toBeGreaterThan(0);
    for (const key of requested) expect(enumerated).toContain(key);
  });

  it('requests the same lists for any single-script document', () => {
    const latin = new Set(keysOf(modelOf(['Latin text'])));
    for (const text of ['مرحبا', 'สวัสดี', 'שלום', '漢字']) {
      expect(new Set(keysOf(modelOf([text])))).toEqual(latin);
    }
  });
});

const EMPTY_STORIES = { default: null, first: null, even: null };

function documentWith(runs: DocRun[], fonts: Readonly<{
  codePages?: Record<string, string>; charsets?: Record<string, string>;
}> = {}): DocxDocumentModel {
  return {
    section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
      marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
    body: [{ type: 'paragraph', runs, defaultFontFamily: 'Absent Serif 1843' }],
    headers: EMPTY_STORIES, footers: EMPTY_STORIES,
    fontFamilyClasses: { 'Absent Serif 1843': 'roman', 'Absent Mincho 1843': 'roman' },
    ...(fonts.codePages ? { fontFamilyCodePages: fonts.codePages } : {}),
    ...(fonts.charsets ? { fontFamilyCharsets: fonts.charsets } : {}),
  } as unknown as DocxDocumentModel;
}

/** A Canvas whose every scalar advances half an em, at any size. */
const halfEmContext = (): CanvasRenderingContext2D => fixedEmContext(0.5);

function fixedEmContext(advanceEm: number): CanvasRenderingContext2D {
  const ctx = {
    font: '10px serif', letterSpacing: '0px', fontKerning: 'auto',
    measureText(text: string) {
      const px = Number.parseFloat(/([\d.]+)px/.exec(ctx.font)?.[1] ?? '10');
      return { width: [...text].length * px * advanceEm,
        actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2,
        fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2 } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

/** A measured native route line: a Canvas font box 0.8/0.2 em with 0.1 em
 * CSS normal-line leading, as admitDocxNativeRouteLines records it. */
const MEASURED: ResolvedFontMetric = Object.freeze({
  family: 'Painting Face', requestedFamily: 'Painting Face', weight: 400, style: 'normal',
  requiresGlyphCoverage: true, nativeRoutePrimaryFamily: '"Painting Face"',
  lineHeightRatio: 1.1, designAscentRatio: 0.9, designDescentRatio: 0.2, lineGapRatio: 0.1,
  normalAscentRatio: 0.8, normalDescentRatio: 0.2, normalLineGapRatio: 0.1,
});

describe('LIBRARY_ABSENT_FACE_FALLBACK_LINE_BOX', () => {
  it("sizes every native route in the painting family's Office class", () => {
    // The class is the authored face's own document record: w:sig@csb0 bits
    // 17-20, else the w:charset; a zero csb0 records nothing.
    const source = layoutSourceStore(documentWith([run('x')], {
      codePages: { 'Absent Mincho 1843': '00020000', 'Absent Serif 1843': '00000001', 'Zero Sig 1843': '00000000' },
      charsets: { 'Absent Gothic 1843': '80', 'Zero Sig 1843': '86', 'Absent Serif 1843': '80' },
    }));
    expect(documentFarEastFamilies(source)).toEqual(['absent gothic 1843', 'absent mincho 1843', 'zero sig 1843']);

    // The resolver marks a native resolution of such a face, whatever paints.
    const resolver = createFontResolver([], { farEastFamilies: ['Absent Mincho 1843'] });
    expect(resolver.resolve({ requestedFamily: 'Absent Mincho 1843' }).authoredFarEast).toBe(true);
    expect(resolver.resolve({ requestedFamily: 'Absent Serif 1843' }).authoredFarEast).toBeUndefined();

    // Word gives a Far East face 1.3 x its box, the added leading split
    // evenly: here over the measured font box 0.8 + 0.2 em.
    const farEast = measuredMetricForAuthoredClass(MEASURED, true);
    expect(farEast.farEastCodePage).toBe(true);
    expect(farEast.lineHeightRatio).toBeCloseTo(1.3, 12);
    expect(farEast.designAscentRatio).toBeCloseTo(0.95, 12);
    expect(farEast.designDescentRatio).toBeCloseTo(0.35, 12);
    // Any other face keeps the painting face's normal line.
    expect(measuredMetricForAuthoredClass(MEASURED, false)).toMatchObject({
      farEastCodePage: false, lineHeightRatio: 1.1, designAscentRatio: 0.9, designDescentRatio: 0.2,
    });
    // A metric that carries its own class (parsed tables) is unchanged.
    const parsed = { ...MEASURED, farEastCodePage: false };
    expect(measuredMetricForAuthoredClass(parsed, true)).toBe(parsed);
    // A producer that lays out every face by its own box (plain) never takes
    // the Far East projection.
    expect(projectedResourceMetric(farEast, 'plain')).toMatchObject({
      lineHeightRatio: 1.1, designAscentRatio: 0.9, designDescentRatio: 0.2,
    });
  });

  it('gives an absent Far East face one line height, whichever face paints', () => {
    // The metrics of a CJK sans with a tall box and no leading.
    const tall = Object.freeze({ ...MEASURED, lineHeightRatio: 1.448, designAscentRatio: 1.16, designDescentRatio: 0.288,
      lineGapRatio: 0, normalAscentRatio: 1.16, normalDescentRatio: 0.288, normalLineGapRatio: 0 });
    const request = { requestedFamily: 'Missing Face' };
    const list = createFontResolver([]).resolve(request).route.familyList;
    const line = (metric: ResolvedFontMetric & { drawnFarEast?: true }, text: string, options: Parameters<typeof createFontResolver>[1] = {}) => {
      const resolver = createFontResolver([], { ...options,
        nativeRouteMetrics: { [nativeRouteMetricKey(list, 400, 'normal')]: metric } });
      return selectResourceMetric(new Map(), resolver.resolve(request), text, text !== '');
    };
    const recorded = { farEastFamilies: ['Missing Face'] };
    for (const metric of [MEASURED, tall]) {
      const { normalAscentRatio: ascent, normalDescentRatio: descent } = metric;
      // Also for the mark, Latin text and characters the painting face lacks.
      for (const text of ['', '\u6f22', 'Hxg', '\u6f22\u{1f600}', '\u{1f600}']) {
        const box = line(metric, text, recorded)!;
        expect(box.lineHeightRatio, text).toBe(1.3);
        expect(box.farEastCodePage).toBe(true);
        expect(box.designAscentRatio! + box.designDescentRatio!).toBeCloseTo(1.3, 12);
        // The same room above and below the painting face's box.
        expect(box.designAscentRatio! - ascent!).toBeCloseTo(box.designDescentRatio! - descent!, 12);
        // A producer that lays out every face by its own box keeps that box.
        expect(projectedResourceMetric(box, 'plain')?.lineHeightRatio).toBeCloseTo(metric.lineHeightRatio!, 12);
      }
      // Without a record, East Asian text alone shows the class.
      expect(line(metric, '\u6f22')?.lineHeightRatio).toBe(1.3);
      expect(line(metric, '')?.lineHeightRatio).toBeCloseTo(metric.lineHeightRatio!, 12);
    }
    // An alternate name is the same font: it is installed, not absent. Its
    // record may be only that of the font that names it (the parsers), so its
    // face gives the class.
    const alternateNames = { 'missing face': ['Painting Face'] };
    for (const farEastFamilies of [['Missing Face'], ['Missing Face', 'Painting Face']]) {
      const options = { farEastFamilies, alternateNames };
      expect(line(tall, '', options)?.lineHeightRatio).toBeCloseTo(1.448, 12);
      expect(line({ ...tall, drawnFarEast: true }, '', options)?.lineHeightRatio).toBeCloseTo(1.3 * 1.448, 12);
    }
  });

  it('gives an absent Far East face the same line when a declared substitute paints', () => {
    const request = { requestedFamily: 'Missing Face' };
    const identity = 'font-source:served face';
    const face = { family: 'Served Face', weight: 400, style: 'normal' as const, sourceIdentity: identity };
    // A subset the CSS line measured, and one whose tables were read: the Far
    // East factor is on the sides of its own line, not of the other class.
    const measured = { ...face, ...MEASURED, ...face, lineHeightRatio: 1.448, designAscentRatio: 1.16, designDescentRatio: 0.288,
      normalAscentRatio: 1.16, normalDescentRatio: 0.288, normalLineGapRatio: 0, unicodeRanges: [[0x3000, 0x9fff]] as const };
    const parsed = { ...face, farEastCodePage: true, lineHeightRatio: 1.8824, eastAsianLineHeightRatio: 1.8824, designAscentRatio: 1.3772, designDescentRatio: 0.5052,
      otherClassLine: { farEastCodePage: false, lineHeightRatio: 1.448, designAscentRatio: 1.16, designDescentRatio: 0.288 },
      unicodeRanges: [[0x3000, 0x9fff]] as const };
    const tuple = { weight: 400, style: 'normal' as const, resolvedFamily: 'Served Face', resourceIdentity: identity };
    const substitute = (farEastFamilies: string[]) =>
      createFontResolver([{ ...tuple, requestedFamily: 'Missing Face', source: 'substitute' }], { farEastFamilies }).resolve(request);
    for (const metric of [measured, parsed]) {
      const index = indexedFontMetrics({ metric: metric as ResolvedFontMetric });
      // Text of other subsets, or that the served face does not draw, included.
      for (const text of ['', '\u6f22', 'Hxg', '\u6f22\u{1f600}']) {
        const box = selectResourceMetric(index, substitute(['Missing Face']), text, text !== '')!;
        expect(box?.lineHeightRatio, text).toBe(1.3);
        expect(box.eastAsianLineHeightRatio ?? 1.3).toBe(1.3);
        expect(box.designAscentRatio! - 1.16).toBeCloseTo(box.designDescentRatio! - 0.288, 12);
      }
      // Without a record, the East Asian text the substitute draws shows the class.
      expect(selectResourceMetric(index, substitute([]), '\u6f22', false)?.lineHeightRatio).toBe(1.3);
      expect(selectResourceMetric(index, substitute([]), 'Hxg')).toBeUndefined();
    }
    // A face served under the authored name is that face.
    const own = createFontResolver([{ ...tuple, requestedFamily: 'Served Face', source: 'source' }], { farEastFamilies: ['Served Face'] });
    expect(selectResourceMetric(indexedFontMetrics({ metric: parsed as ResolvedFontMetric }), own.resolve({ requestedFamily: 'Served Face' }), '\u6f22')
      ?.lineHeightRatio).toBe(1.8824);
  });

  it('keeps the line of slices of one web font that overlap on Latin text', () => {
    // Only the slice whose cmap has East Asian characters names an East Asian
    // line; it equals the ordinary line of both.
    const slice = { family: 'Served Face', sourceIdentity: 'font-source:served face', weight: 400, style: 'normal' as const,
      farEastCodePage: true, lineHeightRatio: 1.8824, designAscentRatio: 1.3772, designDescentRatio: 0.5052, lineGapRatio: 0 };
    const kana = { ...slice, eastAsianLineHeightRatio: 1.8824, unicodeRanges: [[0x31, 0x7a], [0x3041, 0x3093]] };
    const latin = { ...slice, unicodeRanges: [[0x20, 0x7e]] };
    const select = (...metrics: object[]) => selectResourceMetric(
      indexedFontMetrics(Object.fromEntries(metrics.entries()) as unknown as Record<string, ResolvedFontMetric>),
      createFontResolver([{ requestedFamily: 'Served Face', resolvedFamily: 'Served Face', source: 'source',
        resourceIdentity: 'font-source:served face', weight: 400, style: 'normal' }]).resolve({ requestedFamily: 'Served Face' }),
      'x', false);
    expect(select(kana, latin)?.lineHeightRatio).toBe(1.8824);
    expect(select(latin, kana)?.lineHeightRatio).toBe(1.8824);
    // Files whose East Asian lines do differ still lend none.
    expect(select(latin, { ...kana, eastAsianLineHeightRatio: 1.5 })).toBeUndefined();
  });

  it('applies the multiplier of a code-page record only to the native family that actually paints', () => {
    const request = { requestedFamily: 'Missing Face' };
    const list = createFontResolver([]).resolve(request).route.familyList;
    const line = (farEastFamilies: string[]) => {
      const resolver = createFontResolver([], { farEastFamilies, nativeRouteMetrics: {
        [nativeRouteMetricKey(list, 400, 'normal')]: MEASURED,
      } });
      return selectResourceMetric(new Map(), resolver.resolve(request), '', false);
    };
    expect(line([])?.lineHeightRatio).toBeCloseTo(1.1);
    expect(line(['Painting Face'])?.lineHeightRatio).toBeCloseTo(1.3);
  });

  it('leaves the class of an unrecorded displayed family to its installed face', () => {
    const model = {
      ...documentWith([
        run('x', { fontFamily: 'Unrecorded Mincho 1843', fontFamilyEastAsia: 'Zero Sig 1843' }),
        run('x', { fontFamily: 'Recorded Serif 1843', fontFamilyEastAsia: 'Recorded Mincho 1843' }),
        run('x', { fontFamily: 'Latin Charset 1843', fontFamilyEastAsia: 'Default Charset 1843' }),
        run('x', { fontFamily: 'Displayed Theme 1843', fontFamilyEastAsia: 'Unknown To Producer 1843' }),
      ], {
        codePages: { 'recorded mincho 1843': '00020000', 'Recorded Serif 1843': '00000001',
          'Absent Serif 1843': '00000001', 'Zero Sig 1843': '00000000', 'Unknown To Producer 1843': '00000000' },
        charsets: { 'Latin Charset 1843': '00', 'Default Charset 1843': '01', 'Unknown To Producer 1843': '00' },
      }),
      majorFont: 'Undisplayed Theme 1843',
      minorFont: 'Displayed Theme 1843',
    } as DocxDocumentModel;
    const unrecorded = (source: Parameters<typeof nativeRouteLineRequests>[0]) => [...new Set(
      nativeRouteLineRequests(source, model).flatMap((request) => request.judgedFamilies ?? []))].sort();
    // Neither a recorded class, Far East or not, nor a theme face that no
    // text displays asks for the installed face. A theme face that text
    // displays does, and so do a record of the default charset alone and the
    // ANSI charset beside a zero signature.
    expect(unrecorded(model)).toEqual(['Default Charset 1843', 'Displayed Theme 1843',
      'Unknown To Producer 1843', 'Unrecorded Mincho 1843', 'Zero Sig 1843']);
    // An alternate name asks for its own face, whatever record the parser
    // handed it; the font that names it keeps its record.
    const named = { ...model, fontFamilyAltNames: { 'Recorded Mincho 1843': ['Alternate 1843'] } } as DocxDocumentModel;
    expect(unrecorded(named)).toEqual(['Alternate 1843', ...unrecorded(model)]);
    // Another producer's line boxes never ask.
    for (const setting of ['__plainFontLineBoxes', '__libreOfficeLineBoxes']) {
      expect(unrecorded({ ...model, settings: { [setting]: true } } as unknown as DocxDocumentModel), setting).toEqual([]);
    }
  });

  it('applies the class of the installed face as its record would', () => {
    const request = { requestedFamily: 'Painting Face' };
    const list = createFontResolver([]).resolve(request).route.familyList;
    const resolve = (metric: NativeRouteLineMetric, farEastFamilies: string[] = []) => createFontResolver([], {
      farEastFamilies, nativeRouteMetrics: { [nativeRouteMetricKey(list, 400, 'normal')]: metric },
    }).resolve(request);
    const drawn = resolve({ ...MEASURED, drawnFarEast: true });
    const recorded = resolve(MEASURED, ['Painting Face']);
    expect(drawn.authoredFarEast).toBe(true);
    const line = selectResourceMetric(new Map(), drawn, '', false);
    expect(line?.lineHeightRatio).toBeCloseTo(1.3, 12);
    expect(line).toMatchObject({ ...selectResourceMetric(new Map(), recorded, '', false) });
    expect(resolve(MEASURED).authoredFarEast).toBeUndefined();
  });

  it('floors Latin interword space at the measured average width of the face that paints', () => {
    const model = documentWith([run('two words')]);
    const layoutServices = createLayoutServices(model, { measureContext: halfEmContext() });
    const font = layoutServices.text.resolve({ fonts: { ascii: 'Absent Serif 1843' }, slot: 'ascii',
      weight: 400, style: 'normal' });
    // No parsed OS/2 table: the measured, frequency-weighted xAvg.
    expect(layoutServices.text.averageCharWidthRatio?.(font)).toBeCloseTo(0.5, 9);
    const segments = buildSegments([run('two words')], {
      pageIndex: 0, totalPages: 1, layoutServices, characterSpacingControl: 'compressPunctuation',
      compat: { ...DEFAULT_DOCX_COMPAT_PROFILE, latinInterwordXavgFloor: true },
    });
    const text = segments.find((segment) => 'text' in segment) as LayoutTextSeg | undefined;
    expect(text?.latinSpaceFloorRatio).toBeCloseTo(0.25, 9);
  });

  it('floors Latin interword space at a quarter em where single-byte cells are balanced', () => {
    const model = documentWith([run('two words')]);
    // Every glyph is 0.4 em wide, so half the average width is 0.2 em.
    const layoutServices = createLayoutServices(model, { measureContext: fixedEmContext(0.4) });
    const floor = (balanceSingleByteDoubleByteWidth: boolean) => (buildSegments([run('two words')], {
      pageIndex: 0, totalPages: 1, layoutServices, characterSpacingControl: 'compressPunctuation',
      compat: { ...DEFAULT_DOCX_COMPAT_PROFILE, latinInterwordXavgFloor: true,
        balanceSingleByteDoubleByteWidth },
    }).find((segment) => 'text' in segment) as LayoutTextSeg | undefined)?.latinSpaceFloorRatio;
    expect(floor(false)).toBeCloseTo(0.2, 9);
    expect(floor(true)).toBeCloseTo(0.25, 9);
  });
});

describe('native route enumeration across sequence seams (#2499)', () => {
  const empty = { default: null, first: null, even: null };
  const field = (fieldType: string, instruction: string, fallbackText: string): DocRun => ({
    type: 'field', fieldType, instruction, fallbackText, fontFamily: 'Absent Serif 1843', fontSize: 11,
    bold: false, italic: false, underline: false, strikethrough: false, color: null, background: null,
    vertAlign: null,
  } as unknown as DocRun);
  const deleted = { revision: { kind: 'deletion', author: 'A', id: '1' } };
  // Layout's lists for these runs in every environment given, against the
  // enumeration of the one document (whose sections name `formats`).
  const covered = (runs: DocRun[], environments: Array<Record<string, unknown>>, formats: string[] = []) => {
    const model = {
      section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
        marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36,
        ...(formats[0] ? { pageNumType: { fmt: formats[0] } } : {}) },
      body: [
        ...formats.slice(1).map((fmt) => ({ type: 'sectionBreak', pageNumType: { fmt } })),
        { type: 'paragraph', runs, defaultFontFamily: 'Absent Serif 1843' },
      ],
      headers: empty, footers: empty, fontFamilyClasses: {},
    } as unknown as DocxDocumentModel;
    const layoutServices = createLayoutServices(model, {});
    const enumerated = new Set(nativeRouteLineRequests(model, model, {})
      .map((request) => nativeRouteMetricKey(request.familyList, request.weight, request.style)));
    const missing = new Set<string>();
    for (const environment of environments) {
      const requested = new Set<string>();
      for (const segment of buildSegments(runs, { pageIndex: 0, totalPages: 1, layoutServices, ...environment })) {
        const text = segment as LayoutTextSeg;
        if (text.fontSource !== 'native' || !text.fontRoute) continue;
        requested.add(nativeRouteMetricKey(text.fontRoute.familyList, text.bold ? 700 : 400,
          text.italic ? 'italic' : 'normal'));
      }
      // Every environment lays out native text.
      expect(requested.size).toBeGreaterThan(0);
      for (const key of requested) if (!enumerated.has(key)) missing.add(key);
    }
    return [...missing];
  };
  const views = [{}, { showTrackedChanges: true }];

  it('joins a sequence across a run the final view omits', () => {
    for (const kind of ['deletion', 'moveFrom']) {
      const revision = { revision: { ...deleted.revision, kind } };
      expect(covered([run('مرحبا '), run('שלום ', revision), run('สวัสดี')], views)).toEqual([]);
      // A deleted run of another face, and a deleted anchor (a boundary in
      // the markup view).
      expect(covered([run('مرحبا '), run('שלום ', { ...revision, fontFamily: 'Absent Other 1843' }),
        run('สวัสดี')], views)).toEqual([]);
      // Adjacent omitted runs of one markup formatting join in the markup view.
      expect(covered([run('hello '), run('مرحبا ', revision), run('สวัสดี', revision), run(' world')], views))
        .toEqual([]);
      expect(covered([run('مرحبا '), { type: 'anchorHost', fontFamily: 'Absent Serif 1843', ...revision } as unknown as DocRun,
        run('สวัสดี')], views)).toEqual([]);
    }
    expect(covered([run('مرحبا '), field('page', 'PAGE', '1'), run('สวัสดี')].map((r, i) =>
      i === 1 ? { ...r, ...deleted } as unknown as DocRun : r), views.map((view) => ({ ...view, pageNumberFormat: 'hebrew1' })), ['hebrew1'])).toEqual([]);
  });

  it('joins a sequence across an unselected optional hyphen and an empty run', () => {
    expect(covered([run('مرحبا'), run('', { optionalHyphen: true }), run('สวัสดี')], views)).toEqual([]);
    expect(covered([run('مرحبا '), run(''), run('สวัสดี')], views)).toEqual([]);
    expect(covered([run('مرحبا '), field('other', 'REF x', ''), run('สวัสดี')], views)).toEqual([]);
  });

  it('probes the scripts of a generated PAGE or NUMPAGES result', () => {
    const pages = (format: string) => [{ pageNumberFormat: format }, { pageNumberFormat: format, displayPageNumber: 0 }];
    // The section format, and the field's own switch, select the script.
    for (const format of ['hebrew1', 'thaiNumbers', 'hindiNumbers', 'arabicAbjad', 'chineseCounting', 'decimal']) {
      expect(covered([run('مرحبا '), field('page', 'PAGE', '1'), run(' สวัสดี')], pages(format),
        ['decimal', format])).toEqual([]);
    }
    expect(covered([run('مرحبا '), field('page', 'PAGE \\* HEBREW1', '1'), run(' สวัสดี')], pages('decimal')))
      .toEqual([]);
    expect(covered([run('مرحبا '), field('numPages', 'NUMPAGES \\* THAIARABIC', '1'), run(' שלום')],
      [{ totalPages: 3 }])).toEqual([]);
    // The cached result is never displayed: its script does not join.
    expect(covered([run('مرحبا '), field('page', 'PAGE', 'א'), run(' สวัสดี')], pages('decimal')))
      .toEqual([]);
  });

  it('shows in a page number of any value only scripts the number one shows', () => {
    // native-route-line-metrics.ts pageNumberScripts: every ST_NumberFormat
    // the core converter renders, and an unknown one (decimal).
    const formats = ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter', 'decimalFullWidth',
      'decimalHalfWidth', 'decimalZero', 'thaiNumbers', 'hindiNumbers', 'ideographDigital',
      'japaneseDigitalTenThousand', 'koreanDigital', 'koreanDigital2', 'taiwaneseDigital', 'chineseCounting',
      'taiwaneseCounting', 'chineseCountingThousand', 'chineseLegalSimplified', 'japaneseCounting',
      'japaneseLegal', 'koreanCounting', 'koreanLegal', 'taiwaneseCountingThousand', 'ideographLegalTraditional',
      'arabicAlpha', 'arabicAbjad', 'russianLower', 'russianUpper', 'thaiLetters', 'chosung', 'ganada',
      'chicago', 'hindiVowels', 'hindiConsonants', 'decimalEnclosedCircle', 'decimalEnclosedCircleChinese',
      'aiueoFullWidth', 'aiueo', 'hebrew1', 'hebrew2', 'hex', 'numberInDash', 'none', 'cardinalText',
      'ordinalText', 'ordinal', 'unknownFormat'];
    const values = [...Array.from({ length: 3001 }, (_, n) => n - 1),
      ...Array.from({ length: 10 }, (_, k) => [10 ** k - 1, 10 ** k, 10 ** k + 1]).flat(), 2147483647];
    for (const format of formats) {
      const one = formatOrdinalNumber(1, format);
      const scripts = new Set(fallbackScriptsOf(one));
      for (const n of values) {
        let text: string;
        try {
          text = formatOrdinalNumber(n, format);
        } catch (error) {
          // Only the converter's output budget declines a value.
          expect(error, `${format} ${n}`).toBeInstanceOf(RangeError);
          continue;
        }
        expect(fallbackScriptsOf(text).filter((script) => !scripts.has(script)), `${format} ${n}`).toEqual([]);
        if (containsHanScript(text)) expect(containsHanScript(one), `${format} ${n}`).toBe(true);
      }
    }
  });

  it('probes the scripts of a generated DATE or TIME result', () => {
    const now = [{ currentDateMs: Date.UTC(2026, 0, 2) }];
    expect(covered([run('مرحبا '), field('date', 'DATE \\@ "yyyy \'שנה\'"', '2020'), run(' สวัสดี')], now))
      .toEqual([]);
    expect(covered([run('مرحبا '), field('time', 'TIME \\@ "H:mm"', 'א'), run(' สวัสดี')], now)).toEqual([]);
    // An unsupported picture keeps the cached result.
    expect(covered([run('مرحبا '), field('date', 'DATE \\@ "ggg"', 'שנה'), run(' สวัสดี')], now)).toEqual([]);
    expect(covered([run('مرحبا '), field('date', 'DATE \\@ ""', 'שנה'), run(' สวัสดี')], now)).toEqual([]);
    // Supported and declined pictures whose literals and cache differ.
    expect(covered([run('مرحبا '), field('date', 'DATE \\@ "yyyy \'ก\'"', 'שנה'), run(' हिन्दी')], now))
      .toEqual([]);
    expect(covered([run('مرحبا '), field('date', 'DATE \\@ "ggg \'ก\'"', 'שנה'), run(' हिन्दी')], now))
      .toEqual([]);
  });
});
