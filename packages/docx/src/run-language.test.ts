import { describe, expect, it, vi } from 'vitest';

// Node has no Canvas realm to run the route sentinels in; production judges
// named-family ownership there (core createNamedFamilyOracle). Rendering tests
// below use faces their recording canvas draws itself.
// 'ж' stands for text only a generic fallback draws.
// Text units the face-resolution predicates scan (see the faceText cost test).
const scanned = vi.hoisted(() => ({ units: 0 }));
vi.mock('@silurus/ooxml-core/internal/script-preload-accumulator', async (importOriginal) => {
  const original = await importOriginal<typeof import('@silurus/ooxml-core/internal/script-preload-accumulator')>();
  return {
    ...original,
    containsHanScript: (text: string) => { scanned.units += text.length; return original.containsHanScript(text); },
  };
});
const langHelperCalls = vi.hoisted(() => ({ count: 0, tagCalls: 0 }));
vi.mock('@silurus/ooxml-core/internal/canvas-language', async (importOriginal) => {
  const original = await importOriginal<typeof import('@silurus/ooxml-core/internal/canvas-language')>();
  const counted = <A extends unknown[], R>(fn: (...args: A) => R) => (...args: A): R => {
    langHelperCalls.count += 1;
    return fn(...args);
  };
  return {
    ...original,
    selectCanvasLanguage: counted(original.selectCanvasLanguage),
    restoreCanvasLanguage: counted(original.restoreCanvasLanguage),
    saveCanvasState: counted(original.saveCanvasState),
  };
});
// The tag function lives in its own module so that every call is counted,
// those made inside layout/text.ts included.
vi.mock('./layout/language-tag.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./layout/language-tag.js')>();
  return {
    ...original,
    canvasLanguageTag: (...args: Parameters<typeof original.canvasLanguageTag>) => {
      langHelperCalls.tagCalls += 1;
      return original.canvasLanguageTag(...args);
    },
  };
});
vi.mock('@silurus/ooxml-core', async (importOriginal) => {
  const original = await importOriginal<typeof import('@silurus/ooxml-core')>();
  return {
    ...original,
    fontSubstituteScriptCoversText: (...args: Parameters<typeof original.fontSubstituteScriptCoversText>) => {
      scanned.units += args[1].length;
      return original.fontSubstituteScriptCoversText(...args);
    },
    createNamedFamilyOracle: () => ({
      sentinelsApply: true,
      available: true,
      // U+0640 (a generated justification kashida) is drawn by named families
      // of "Kashida Face" only.
      // '〓' likewise stands for East Asian text only a fallback draws.
      // "Fallback Face" stands for a route no named family of which draws.
      draws: (list: string, _w: number, _s: string, text: string) => !/[ж〓\ufe41]/u.test(text)
        && !list.includes('Fallback Face')
        && (!text.includes('\u0640') || list.includes('Kashida Face')),
      drawsCluster: (list: string, _w: number, _s: string, text: string) => !/[ж〓\ufe41]/u.test(text)
        && !list.includes('Fallback Face')
        && (!text.includes('\u0640') || list.includes('Kashida Face')),
    }),
  };
});
// Counts the punctuation-adjustment entries read while a closed line's
// segments are split into their applied-language stretches.
const stretchListReads = vi.hoisted(() => ({ count: 0, splits: 0, punctuationRanges: 0, joinedRequests: 0 }));
vi.mock('./line-breaker/language-parts.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./line-breaker/language-parts.js')>();
  return {
    ...original,
    // (Range lookups of the punctuation rules: segments crossing ranges only.)
    segmentPunctuationRange: (...args: Parameters<typeof original.segmentPunctuationRange>) => {
      stretchListReads.punctuationRanges += 1;
      return original.segmentPunctuationRange(...args);
    },
    joinedPieceRequest: (...args: Parameters<typeof original.joinedPieceRequest>) => {
      stretchListReads.joinedRequests += 1;
      return original.joinedPieceRequest(...args);
    },
    splitLineLanguageParts: (...args: Parameters<typeof original.splitLineLanguageParts>) => {
      const [line] = args;
      for (const item of line) {
        if (!('text' in item) || !item.punctuationCompressions) continue;
        stretchListReads.splits += 1;
        item.punctuationCompressions = new Proxy(item.punctuationCompressions, {
          get(target, key, receiver) {
            if (typeof key === 'string' && /^\d+$/u.test(key)) stretchListReads.count += 1;
            return Reflect.get(target, key, receiver);
          },
        });
      }
      return original.splitLineLanguageParts(...args);
    },
  };
});
// The suffixes the production cross-run kinsoku retraction requeues.
const kinsokuTails = vi.hoisted(() => ({ tails: [] as Array<{ text: string; measuredWidth: number }> }));
vi.mock('./line-breaker/kinsoku.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./line-breaker/kinsoku.js')>();
  return {
    ...original,
    retractLeadingKinsoku: (...args: Parameters<typeof original.retractLeadingKinsoku>) => {
      const result = original.retractLeadingKinsoku(...args);
      if (result.kind === 'retracted') kinsokuTails.tails.push({ text: result.tail.text, measuredWidth: result.tail.measuredWidth });
      return result;
    },
  };
});
import { compatProfile } from './test-support/compat-environment.test-support.js';
import { createFontResolver } from './layout/font-service.js';
import { measureParagraphIntrinsicWidths } from './layout/intrinsic-width.js';
import { createLayoutServices } from './layout-runtime.js';
import type { ParagraphLayoutContext } from './layout-context.js';
import { runOverlayMeasure } from './run-overlay-measure.js';
import { canvasLanguageTag, contextualPrefixReader, createTextLayoutService, rubyGuideShapeRequest, sliceTextShapeRequest, textFaceHanTableCount, textScopeScanStats, type GlyphMeasureRequest, type TextShapeRequest, type TextShapeSpan } from './layout/text.js';
import { renderDocumentToCanvas } from './renderer.js';
import { buildSegments, layoutLines } from './line-layout.js';
import { joinedPieceRequest, stretchSeaBreaks } from './line-breaker/language-parts.js';
import { canvasFontRouteWithLanguage, type CanvasFontRoute } from '@silurus/ooxml-core';
import type { BodyElement, DocParagraph, DocxDocumentModel, DocxTextRun, NumberingInfo, SectionProps } from './types';

// ECMA-376 §17.3.2.20 w:lang — w:val governs text that is neither East Asian
// nor complex script, w:eastAsia and w:bidi the other two §17.3.2.26 slots.
// The run language reaches Canvas `lang`, which selects language-specific
// OpenType forms (locl), e.g. Serbian italic Cyrillic (#2001). It reaches
// Canvas only for text a named face of the route draws: generic and
// last-resort fallback faces are chosen per language (CSS Fonts 4 §5.1/§5.4).

describe('text service: §17.3.2.20 language per font slot', () => {
  const measured: GlyphMeasureRequest[] = [];
  const service = createTextLayoutService({
    fonts: createFontResolver([
      { requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' },
    ]),
    measurer: {
      fingerprint: 'run-language',
      // '中' stands for text no named family draws (generic fallback).
      namedFamiliesDraw: (request) => !request.text.includes('中'),
      measure: (request) => {
        measured.push(request);
        // A language-sensitive face: Serbian forms are narrower.
        const em = request.fontRoute.lang?.startsWith('sr') ? 4 : 5;
        return { advancePt: [...request.text].length * em, ascentPt: 8, descentPt: 2 };
      },
    },
  });
  const fonts = { ascii: 'Face', highAnsi: 'Face', eastAsia: 'Face', complexScript: 'Face' };
  // The fingerprint of the route 'Face' resolves to here (a pin's route).
  const ROUTE = service.shape({ text: 'b', fontSizePt: 10, fonts, clusterGeometry: false }).spans[0]!.fontRoute.fingerprint;

  it('measures each slot with its own language and reports it on the span', () => {
    measured.length = 0;
    const languages = { language: 'sr-latn-rs', eastAsiaLanguage: 'ja-jp', complexScriptLanguage: 'ar-sa' };
    const mixed = service.shape({ text: 'ж中', fontSizePt: 10, fonts, clusterGeometry: false, ...languages });
    // §17.3.2.7 w:cs puts the whole run on the complex-script slot.
    const cs = service.shape({
      text: 'بa', fontSizePt: 10, fonts, clusterGeometry: false, complexScript: true, ...languages,
    });
    const kana = service.shape({ text: 'か', fontSizePt: 10, fonts, clusterGeometry: false, ...languages });
    expect([...mixed.spans, ...cs.spans, ...kana.spans].map((span) => [span.script, span.fontRoute.lang])).toEqual([
      // Generic fallback draws '中': its language would choose the face.
      ['highAnsi', 'sr-latn-rs'], ['eastAsia', undefined], ['complexScript', 'ar-sa'], ['eastAsia', 'ja-jp'],
    ]);
    expect(measured.map((request) => [request.text, request.fontRoute.lang])).toEqual([
      ['ж', 'sr-latn-rs'], ['中', undefined], ['بa', 'ar-sa'], ['か', 'ja-jp'],
    ]);
    // A span without a language keeps the resolved route itself, so its
    // identity, cache keys and output are those of untagged text.
    expect(mixed.spans[1]!.fontRoute).toBe(mixed.spans[1]!.font.route);
    expect('lang' in mixed.spans[1]!.fontRoute).toBe(false);
    // An admitted language is part of the route identity; the resolved faces
    // (font.route, the line-metric identity) are unchanged.
    expect(mixed.spans[0]!.fontRoute.fingerprint).toBe(`${mixed.spans[0]!.font.route.fingerprint}:lang:sr-latn-rs`);
    expect(mixed.spans[0]!.fontRoute.familyList).toBe(mixed.spans[0]!.font.route.familyList);
    expect(kana.spans[0]!.font.route.fingerprint).toBe(mixed.spans[1]!.fontRoute.fingerprint);
    expect(kana.spans[0]!.fontRoute.fingerprint).not.toBe(mixed.spans[1]!.fontRoute.fingerprint);
  });

  it('keys measurement by the route, whose identity has a language only when one is set', () => {
    measured.length = 0;
    const serbian = service.shape({ text: 'бгд', fontSizePt: 10, fonts, language: 'sr-rs', clusterGeometry: false });
    const plain = service.shape({ text: 'бгд', fontSizePt: 10, fonts, clusterGeometry: false });
    // Word's "x-none" names no language: same measurement as untagged text.
    const none = service.shape({ text: 'бгд', fontSizePt: 10, fonts, language: 'x-none', clusterGeometry: false });
    expect([serbian.advancePt, plain.advancePt, none.advancePt]).toEqual([12, 15, 15]);
    expect(measured.map((request) => request.fontRoute.lang ?? 'absent')).toEqual(['sr-rs', 'absent']);
    expect(plain.spans[0]!.fontRoute).toBe(none.spans[0]!.fontRoute);
    expect(serbian.spans[0]!.fontRoute.fingerprint).not.toBe(plain.spans[0]!.fontRoute.fingerprint);
    // Not a language tag (and Canvas's own keyword): no language either.
    for (const language of ['inherit', 'not a tag', 'x'.repeat(200)]) {
      expect(service.shape({ text: 'бгд', fontSizePt: 10, fonts, language, clusterGeometry: false }).spans[0]!.fontRoute)
        .toBe(plain.spans[0]!.fontRoute);
    }
  });

  it('sets no language without named-family ownership evidence', () => {
    const unjudged = createTextLayoutService({
      fonts: createFontResolver([{ requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' }]),
      measurer: { fingerprint: 'unjudged', measure: request => {
        expect(request.fontRoute.lang).toBeUndefined();
        return { advancePt: 5, ascentPt: 8, descentPt: 2 };
      } },
    });
    const shaped = unjudged.shape({ text: 'б', fontSizePt: 10, fonts, language: 'sr-rs', clusterGeometry: false });
    expect(shaped.spans[0]!.fontRoute.lang).toBeUndefined();
  });

  it('reuses a piece\'s acquired route language in every derived request of that slot group', () => {
    const withheld = { text: 'бгд', fontSizePt: 10, fonts, language: 'sr-rs', clusterGeometry: false as const,
      canvasLanguagePin: { group: 'latin' as const, route: ROUTE, lang: null } };
    expect(service.shape(withheld).spans[0]!.fontRoute.lang).toBeUndefined();
    expect(service.shape(sliceTextShapeRequest(withheld, 0, 1)).spans[0]!.fontRoute.lang).toBeUndefined();
    // A fragment of an accepted piece shapes through the piece's route: the
    // retained decision is not judged again for a slice of the same text.
    const accepted = { ...withheld, canvasLanguagePin: { group: 'latin' as const, route: ROUTE, lang: 'sr-rs' } };
    const whole = service.shape(accepted).spans[0]!.fontRoute;
    expect(whole.lang).toBe('sr-rs');
    expect(service.shape(sliceTextShapeRequest(accepted, 1, 3)).spans[0]!.fontRoute).toBe(whole);
    // Another slot group is decided on its own.
    expect(service.shape({ ...accepted, text: 'か', eastAsiaLanguage: 'ja-jp' }).spans.map(span => span.fontRoute.lang))
      .toEqual(['ja-jp']);
    // A decision proved on another route does not carry over: proved afresh.
    expect(service.shape({ ...withheld, canvasLanguagePin: { group: 'latin' as const, route: 'other', lang: null } })
      .spans[0]!.fontRoute.lang).toBe('sr-rs');
  });

  it('never gives a ruby guide the base run\'s Canvas language, keeping its regional font input', () => {
    const base = { text: '漢', fontSizePt: 10, fonts, language: 'en-us', eastAsiaLanguage: 'zh-cn',
      complexScriptLanguage: 'ar-sa', canvasLanguagePin: { group: 'eastAsia' as const, route: ROUTE, lang: 'zh-cn' } };
    const guide = rubyGuideShapeRequest(base, 'かんab');
    expect([guide.language, guide.complexScriptLanguage, guide.eastAsiaLanguage, guide.canvasEastAsiaLanguage,
      guide.canvasLanguagePin]).toEqual([undefined, undefined, 'zh-cn', null, undefined]);
    expect(service.shape({ ...guide, clusterGeometry: false }).spans.map(span => span.fontRoute.lang))
      .toEqual([undefined, undefined]);
    // An untagged base gives an untagged guide request, as before languages.
    const untagged = rubyGuideShapeRequest({ text: '漢', fontSizePt: 10, fonts }, 'かん');
    expect('canvasEastAsiaLanguage' in untagged).toBe(false);
  });

  it('shapes a ruby guide in its own languages', () => {
    const base = { text: '漢', fontSizePt: 10, fonts, language: 'en-us', eastAsiaLanguage: 'zh-cn',
      clusterGeometry: false as const };
    const languages = (own: Parameters<typeof rubyGuideShapeRequest>[2]) =>
      service.shape(rubyGuideShapeRequest(base, 'かж', own)).spans.map(span => span.fontRoute.lang);
    expect(languages({ language: 'sr-rs', canvasEastAsiaLanguage: 'ja-jp' })).toEqual(['ja-jp', 'sr-rs']);
    // An axis the guide leaves out takes nothing from the base.
    expect(languages({ language: 'sr-rs' })).toEqual([undefined, 'sr-rs']);
    expect(languages({ canvasEastAsiaLanguage: null })).toEqual([undefined, undefined]);
    // Regional font selection stays the base's.
    expect(rubyGuideShapeRequest(base, 'か', { canvasEastAsiaLanguage: 'ja-jp' }).eastAsiaLanguage).toBe('zh-cn');
  });

  it('shapes a fragment through the route its piece was resolved and painted with', () => {
    // Regional fallback is chosen only for text containing Han: a fragment
    // without Han would otherwise resolve another route than its piece.
    const regional = createTextLayoutService({
      fonts: createFontResolver([], {
        regionalFamilyLists: { sc: { Absent: '"SC Face", serif' } },
        nativeFamilyLists: { Absent: '"Plain Face", serif' },
      }),
      measurer: { fingerprint: 'regional', namedFamiliesDraw: () => true,
        measure: request => ({ advancePt: [...request.text].length * 10, ascentPt: 8, descentPt: 2 }) },
    });
    const piece = { text: 'か漢', fontSizePt: 10, fonts: { eastAsia: 'Absent' }, eastAsiaLanguage: 'zh-cn',
      clusterGeometry: false as const, faceText: 'か漢' };
    const whole = regional.shape(piece).spans[0]!.fontRoute;
    expect([whole.familyList, whole.lang]).toEqual(['"SC Face", serif', 'zh-cn']);
    // The fragment keeps the piece's route and language.
    expect(regional.shape(sliceTextShapeRequest(piece, 0, 1)).spans[0]!.fontRoute).toBe(whole);
    // Without the piece (an independent probe), the fragment resolves its own.
    expect(regional.shape({ ...piece, text: 'か', faceText: undefined }).spans[0]!.fontRoute.familyList)
      .toBe('"Plain Face", serif');
  });

  it('keys a fragment by what a resolution reads from its piece, never by the piece text', () => {
    const regional = createTextLayoutService({
      fonts: createFontResolver([], {
        regionalFamilyLists: { sc: { Absent: '"SC Face", serif' } },
        nativeFamilyLists: { Absent: '"Plain Face", serif' },
      }),
      measurer: { fingerprint: 'regional-keys', namedFamiliesDraw: () => true,
        measure: request => ({ advancePt: [...request.text].length * 10, ascentPt: 8, descentPt: 2 }) },
    });
    const serialized = (count: number) => {
      const text = Array.from({ length: count }, (_, index) => String.fromCharCode(0x4e00 + index)).join('');
      const piece = { text, fontSizePt: 10, fonts: { eastAsia: 'Absent' }, eastAsiaLanguage: 'zh-cn',
        clusterGeometry: false as const, measure: false as const, faceText: text };
      const route = regional.shape(piece).spans[0]!.fontRoute;
      const stringify = JSON.stringify;
      let units = 0;
      let carriesPiece = false;
      const spy = vi.spyOn(JSON, 'stringify').mockImplementation((...args: Parameters<typeof JSON.stringify>) => {
        const out = stringify(...args);
        units += out?.length ?? 0;
        carriesPiece ||= out?.includes(text) === true;
        // The piece enters a fragment's key as its Han presence alone,
        // whatever the piece's length.
        const part = /\["faceText",("[^"]*")\]/u.exec(out ?? '');
        if (part) expect(part[1]).toBe('"H"');
        return out;
      });
      try {
        // Every one-character fragment still shapes through the piece's route.
        for (let index = 0; index < count; index += 1) {
          expect(regional.shape(sliceTextShapeRequest(piece, index, index + 1)).spans[0]!.fontRoute).toBe(route);
        }
      } finally {
        spy.mockRestore();
      }
      expect(carriesPiece).toBe(false);
      return units;
    };
    // Linear in the number of fragments: no key repeats the piece's text.
    const small = serialized(128);
    const large = serialized(512);
    expect(large / small).toBeLessThan(4.5);
    // 128 one-character fragments: well under the 135,424 units their keys
    // took when each carried the piece.
    expect(small).toBeLessThan(128 * 400);
    // Pieces that resolve alike share their fragments' shapes.
    const shapes: string[] = [];
    const shared = createTextLayoutService({
      fonts: createFontResolver([], { nativeFamilyLists: { Absent: '"Plain Face", serif' } }),
      measurer: { fingerprint: 'shared-keys', namedFamiliesDraw: () => true,
        measure: (request) => {
          shapes.push(request.text);
          return { advancePt: 10, ascentPt: 8, descentPt: 2 };
        } },
    });
    for (const text of ['\u4e00\u4e8c', '\u4e00\u4e09']) {
      shared.shape(sliceTextShapeRequest({ text, fontSizePt: 10, fonts: { eastAsia: 'Absent' },
        eastAsiaLanguage: 'zh-cn', clusterGeometry: false as const, faceText: text }, 0, 1));
    }
    expect(shapes).toEqual(['\u4e00']);
  });

  it('scans a piece once for its face facts, however many fragments resolve for it', () => {
    const service = createTextLayoutService({
      fonts: createFontResolver([
        { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
      ], {
        scriptScopedFamilies: { 'scoped face': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } },
        regionalFamilyLists: { sc: { Absent: '"SC Face", serif' } },
        nativeFamilyLists: { Absent: '"Plain Face", serif' },
      }),
      measurer: { fingerprint: 'face-scan', namedFamiliesDraw: () => true,
        measure: request => ({ advancePt: [...request.text].length * 10, ascentPt: 8, descentPt: 2 }) },
    });
    const unitsFor = (count: number) => {
      // Han with an Arabic letter in the middle: every slot names the scoped
      // face, so each slot's coverage is a fact of the piece.
      const text = Array.from({ length: count }, (_, index) =>
        index === count >> 1 ? '\u0628' : String.fromCharCode(0x4e00 + count + index)).join('');
      const piece = { text, fontSizePt: 10, eastAsiaLanguage: 'zh-cn', clusterGeometry: false as const,
        measure: false as const, faceText: text,
        fonts: { ascii: 'Scoped Face', highAnsi: 'Scoped Face', eastAsia: 'Scoped Face', complexScript: 'Scoped Face' } };
      scanned.units = 0;
      const whole = service.shape(piece);
      for (let index = 0; index < count; index += 1) service.shape(sliceTextShapeRequest(piece, index, index + 1));
      expect(whole.spans.length).toBeGreaterThan(0);
      return scanned.units;
    };
    // One Han scan and at most one coverage scan per slot of the piece, plus
    // the fragments' own (one-unit) texts: linear, not count × count (a
    // rescan per fragment took 17,024 units for 128 fragments, 264,704 for
    // 512).
    for (const count of [128, 512]) expect(unitsFor(count)).toBeLessThanOrEqual(8 * count);
  });

  it('resolves untagged text directly, consulting no table keyed by its text', () => {
    const service = createTextLayoutService({
      fonts: createFontResolver([
        { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
      ], {
        scriptScopedFamilies: { 'scoped face': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } },
        regionalFamilyLists: { sc: { Absent: '"SC Face", serif' } },
        nativeFamilyLists: { Absent: '"Plain Face", serif' },
      }),
      measurer: { fingerprint: 'untagged-resolve', namedFamiliesDraw: () => true,
        measure: request => ({ advancePt: [...request.text].length * 10, ascentPt: 8, descentPt: 2 }) },
    });
    const text = '\u4e00\u0628\u4e8c-untagged';
    const lookups = { count: 0 };
    const tableGet = Map.prototype.get;
    const tableHas = Map.prototype.has;
    const spyGet = vi.spyOn(Map.prototype, 'get').mockImplementation(function (this: Map<unknown, unknown>, key: unknown) {
      if (key === text) lookups.count += 1;
      return tableGet.call(this, key);
    });
    const spyHas = vi.spyOn(Map.prototype, 'has').mockImplementation(function (this: Map<unknown, unknown>, key: unknown) {
      if (key === text) lookups.count += 1;
      return tableHas.call(this, key);
    });
    try {
      for (const slot of ['ascii', 'eastAsia', 'complexScript'] as const) {
        for (const fonts of [{ [slot]: 'Absent' }, { [slot]: 'Scoped Face' }]) {
          scanned.units = 0;
          service.resolve({ text, slot, fonts, eastAsiaLanguage: 'zh-cn', weight: 400, style: 'normal' });
          // Re-resolving the text scans it again: no retained fact answers it.
          const first = scanned.units;
          service.resolve({ text, slot, fonts, eastAsiaLanguage: 'zh-cn', weight: 400, style: 'normal' });
          expect(scanned.units).toBe(2 * first);
        }
      }
      // Untagged shaping (no faceText) resolves its groups the same way. (A
      // scoped face would add main's per-run scope cache, keyed by its run.)
      service.shape({ text, fontSizePt: 10, eastAsiaLanguage: 'zh-cn', clusterGeometry: false as const,
        measure: false as const, fonts: { eastAsia: 'Absent', complexScript: 'Absent' } });
      expect(lookups.count).toBe(0);
      // The probe sees the table a tagged piece's fragments use.
      service.shape(sliceTextShapeRequest({ text, fontSizePt: 10, eastAsiaLanguage: 'zh-cn',
        clusterGeometry: false as const, measure: false as const, faceText: text,
        fonts: { eastAsia: 'Absent' } }, 0, 1));
      expect(lookups.count).toBeGreaterThan(0);
    } finally {
      spyGet.mockRestore();
      spyHas.mockRestore();
    }
  });

  it('selects the Canvas language of a script-class run independently of the slot table', () => {
    const regional = createTextLayoutService({
      fonts: createFontResolver([], {
        regionalFamilyLists: { sc: { Absent: '"SC Face", serif' } },
        nativeFamilyLists: { Absent: '"Plain Face", serif' },
      }),
      measurer: { fingerprint: 'script-class', namedFamiliesDraw: () => true,
        measure: request => ({ advancePt: [...request.text].length * 10, ascentPt: 8, descentPt: 2 }) },
    });
    const base = { fontSizePt: 10, fonts: { ascii: 'Absent', highAnsi: 'Absent', eastAsia: 'Absent', complexScript: 'Absent' },
      language: 'fr-fr', eastAsiaLanguage: 'zh-cn', complexScriptLanguage: 'ar-sa', clusterGeometry: false as const };
    const languages = (request: Parameters<typeof regional.shape>[0]) =>
      regional.shape(request).spans.map(span => [span.text, span.script, span.fontRoute.lang]);
    // U+1D11E takes the East Asian slot of §17.3.2.26, yet it is text of the
    // run's one (Latin-class) language; without the fact the slot decides.
    expect(languages({ ...base, text: 'a\u{1d11e}' })).toEqual([['a', 'ascii', 'fr-fr'], ['\u{1d11e}', 'eastAsia', 'zh-cn']]);
    expect(languages({ ...base, text: 'a\u{1d11e}', scriptClassLanguage: 'fr-FR' }).map(span => span[2]))
      .toEqual(['fr-fr', 'fr-fr']);
    // Present and empty: the class names no language, whatever the axes say.
    expect(languages({ ...base, text: 'a\u{1d11e}\u5b57', scriptClassLanguage: '' })
      .every(span => span[2] === undefined)).toBe(true);
    // The Asian axis stays the regional font-selection input: Han of a
    // Latin-class run still resolves the zh-CN regional route.
    const han = regional.shape({ ...base, text: '\u5b57', scriptClassLanguage: 'fr-FR' }).spans[0]!.fontRoute;
    expect([han.familyList, han.lang]).toEqual(['"SC Face", serif', 'fr-fr']);
    // A ruby guide takes no language from a script-class base either.
    const guide = rubyGuideShapeRequest({ ...base, text: '\u5b57', scriptClassLanguage: 'zh-CN' }, '\u3058');
    expect(guide.scriptClassLanguage).toBe('');
    expect(regional.shape(guide).spans.map(span => span.fontRoute.lang)).toEqual([undefined]);
  });

  it('applies no Canvas language to scoped Arabic that shares a physical face across slots', () => {
    // Scoped substitute routes carry no Canvas language (language-parts.ts
    // bounded policies): the text shapes exactly as without languages.
    const scoped = createTextLayoutService({
      fonts: createFontResolver([
        { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
      ], { scriptScopedFamilies: { 'scoped face': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } } }),
      measurer: { fingerprint: 'scoped-language', namedFamiliesDraw: () => true, measure: request => ({
        advancePt: [...request.text].length * (request.fontRoute.lang === undefined ? 5 : 4), ascentPt: 8, descentPt: 2,
      }) },
    });
    const request = {
      // BMP Arabic is ASCII-slot; supplementary Arabic mathematical letters
      // are East-Asian-slot in §17.3.2.26, even with the same scoped face.
      text: 'ا\u{1EE00}', fontSizePt: 10, clusterGeometry: false as const,
      fonts: { ascii: 'Scoped Face', eastAsia: 'Scoped Face' },
    };
    const untagged = scoped.shape(request);
    expect(untagged.spans.map(span => [span.text, span.fontRoute.lang])).toEqual([[request.text, undefined]]);
    for (const tags of [{ language: 'ar', eastAsiaLanguage: 'ur' }, { language: 'ar', eastAsiaLanguage: 'ar' },
      { complexScriptLanguage: 'ar-SA' }, { scriptClassLanguage: 'ar' }]) {
      const tagged = scoped.shape({ ...request, ...tags });
      expect(tagged.spans.map(span => [span.text, span.fontRoute]), JSON.stringify(tags))
        .toEqual(untagged.spans.map(span => [span.text, span.fontRoute]));
      expect(tagged.advancePt).toBe(untagged.advancePt);
    }
  });
});

describe('text service: language ranges of one text sequence', () => {
  const measured: GlyphMeasureRequest[] = [];
  let admits = true;
  const service = createTextLayoutService({
    fonts: createFontResolver([
      { requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' },
    ]),
    measurer: {
      fingerprint: 'language-ranges',
      namedFamiliesDraw: () => admits,
      measure: (request) => {
        measured.push(request);
        return { advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 };
      },
    },
  });
  const fonts = { ascii: 'Face', highAnsi: 'Face', eastAsia: 'Face', complexScript: 'Face' };
  const text = 'abcdefgh';
  const ranged = (first: string | undefined, second: string | undefined, third: string | undefined = second) => ({
    text, fontSizePt: 10, fonts, clusterGeometry: false as const,
    substituteContext: { text, offset: 0 }, ...(first ? { language: first } : {}),
    languageRanges: [
      { end: 3, ...(first ? { language: first } : {}) }, { end: 6, ...(second ? { language: second } : {}) },
      { end: 8, ...(third ? { language: third } : {}) },
    ],
  });

  it('shapes each stretch in its own language, and one span where the applied language is the same', () => {
    admits = true;
    expect(service.shape(ranged('sr-rs', 'en-us', 'en-us')).spans.map(span => [span.text, span.fontRoute.lang]))
      .toEqual([['abc', 'sr-rs'], ['defgh', 'en-us']]);
    // Tags Canvas is given as one language, and tags that name none.
    expect(service.shape(ranged('sr-RS', 'SR-rs')).spans.map(span => [span.text, span.fontRoute.lang]))
      .toEqual([[text, 'sr-rs']]);
    expect(service.shape(ranged(undefined, 'x-none')).spans.map(span => [span.text, span.fontRoute.lang]))
      .toEqual([[text, undefined]]);
    // Withheld alike: the measured string is the contiguous text.
    admits = false;
    measured.length = 0;
    const withheld = service.shape({ ...ranged('sr-rs', 'en-us', 'th-th'), fontSizePt: 11 });
    expect(withheld.spans.map(span => [span.text, span.fontRoute.lang])).toEqual([[text, undefined]]);
    expect(measured.map(request => request.text)).toEqual([text]);
  });

  it('shapes a slice inside one range exactly as a request naming that range\'s languages', () => {
    admits = true;
    const slice = service.shape(sliceTextShapeRequest(ranged('sr-rs', 'en-us', 'th-th'), 3, 6));
    const direct = service.shape({
      text: 'def', fontSizePt: 10, fonts, clusterGeometry: false, language: 'en-us', substituteContext: { text, offset: 3 },
    });
    expect(slice).toBe(direct);
  });

  it('shapes every fragment through the decisions retained for its piece', () => {
    admits = true;
    const piece = ranged('sr-rs', 'en-us', 'th-th');
    const route = service.shape(piece).spans[0]!.font.route.fingerprint;
    const pinned = { ...piece, canvasLanguagePin: { group: 'latin' as const, route, lang: 'sr-rs',
      parts: [{ end: 3, lang: 'sr-rs' }, { end: 6, lang: null }, { end: 8, lang: 'th-th' }] } };
    // The oracle is not asked again: the retained decisions stand.
    admits = false;
    expect(service.shape(sliceTextShapeRequest(pinned, 1, 7)).spans.map(span => [span.text, span.fontRoute.lang]))
      .toEqual([['bc', 'sr-rs'], ['def', undefined], ['g', 'th-th']]);
    expect(service.shape(sliceTextShapeRequest(pinned, 6, 8)).spans.map(span => [span.text, span.fontRoute.lang]))
      .toEqual([['gh', 'th-th']]);
  });

  it('shapes scoped Arabic on one or several routes as untagged text, whatever languages its slots name', () => {
    // Scoped substitute routes carry no Canvas language: no language is
    // admitted, so no route is asked to prove one, the cross-slot scoped
    // merge is that of text without languages, and every span is drawn in
    // lang inherit.
    const oracleCalls: string[] = [];
    const scoped = (lists: Record<string, string>) => createTextLayoutService({
      fonts: createFontResolver([
        { requestedFamily: 'Scoped A', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
        { requestedFamily: 'Scoped B', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
      ], {
        scriptScopedFamilies: {
          'scoped a': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] },
          'scoped b': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] },
        },
        nativeFamilyLists: lists,
      }),
      measurer: {
        fingerprint: `scoped-routes-${JSON.stringify(lists)}`,
        namedFamiliesDraw: ({ text }) => { oracleCalls.push(text); return true; },
        measure: request => ({ advancePt: [...request.text].length * (request.fontRoute.lang === undefined ? 5 : 3),
          ascentPt: 8, descentPt: 2 }),
      },
    });
    const twoRoutes = scoped({ 'Scoped A': '"Named A", serif', 'Scoped B': '"Named B", serif' });
    const oneRoute = scoped({});
    // U+10EC3 is dual-joining and takes the East Asian slot (§17.3.2.26).
    for (const text of ['ب\u{10EC3}ب', '\u0628\u{10EC3}'.repeat(64)]) {
      for (const [service, fonts] of [[oneRoute, { ascii: 'Scoped A', eastAsia: 'Scoped A' }],
        [twoRoutes, { ascii: 'Scoped A', eastAsia: 'Scoped B' }],
        [twoRoutes, { ascii: 'Scoped B', eastAsia: 'Scoped A' }]] as const) {
        const request = { text, fontSizePt: 10, clusterGeometry: false as const, fonts };
        const untagged = service.shape(request);
        expect(untagged.spans.map(span => span.text)).toEqual([text]);
        for (const tags of [{ language: 'ar', eastAsiaLanguage: 'ur' }, { language: 'ar', eastAsiaLanguage: 'ar' },
          { language: 'ar-SA' }, { eastAsiaLanguage: 'ur-PK' }, { complexScriptLanguage: 'ar-EG' },
          { language: 'ar-SA', eastAsiaLanguage: 'ur-PK', complexScriptLanguage: 'fa-IR' },
          { eastAsiaLanguage: 'ar-SA', canvasEastAsiaLanguage: null }]) {
          oracleCalls.length = 0;
          const tagged = service.shape({ ...request, ...tags });
          expect(tagged.spans.map(span => [span.text, span.fontRoute]), JSON.stringify(tags))
            .toEqual(untagged.spans.map(span => [span.text, span.fontRoute]));
          expect(tagged.advancePt).toBe(untagged.advancePt);
          expect(oracleCalls).toEqual([]);
        }
      }
    }
  });

  it('resolves faces over the contiguous text whose regional inputs agree, whatever w:val seams it crosses', () => {
    // Regional fallback is chosen for text containing Han. A w:val seam
    // between か and 漢 (one w:eastAsia) must not resolve か without the Han
    // of its contiguous East Asian text.
    const measuredTexts: string[] = [];
    const regional = createTextLayoutService({
      fonts: createFontResolver([], {
        regionalFamilyLists: { sc: { Absent: '"SC Face", serif' } },
        nativeFamilyLists: { Absent: '"Plain Face", serif' },
      }),
      measurer: { fingerprint: 'regional-ranges', namedFamiliesDraw: () => false,
        measure: (request) => {
          measuredTexts.push(`${request.text}|${request.fontRoute.familyList}`);
          return { advancePt: [...request.text].length * (request.fontRoute.familyList.includes('SC') ? 15 : 10),
            ascentPt: 8, descentPt: 2 };
        } },
    });
    const text = 'か漢';
    const base = { text, fontSizePt: 10, fonts: { eastAsia: 'Absent' }, eastAsiaLanguage: 'zh-cn',
      clusterGeometry: false as const, substituteContext: { text, offset: 0 } };
    // The seamed text measures first: its one measured string is the
    // control's own (the control then reuses it).
    const seamed = regional.shape({ ...base, language: 'en-us', languageRanges: [
      { end: 1, language: 'en-us', eastAsiaLanguage: 'zh-cn' }, { end: 2, language: 'fr-fr', eastAsiaLanguage: 'zh-cn' },
    ] });
    expect(measuredTexts.splice(0)).toEqual([`${text}|"SC Face", serif`]);
    const control = regional.shape(base);
    const shape = (result: typeof control) => [result.advancePt,
      result.spans.map(span => [span.text, span.fontRoute.familyList, span.fontRoute.lang])];
    expect(shape(control)).toEqual([30, [[text, '"SC Face", serif', undefined]]]);
    expect(shape(seamed)).toEqual(shape(control));
    expect(measuredTexts).toEqual([]);
    // A genuine regional change still resolves each text on its own.
    const regionalSeam = regional.shape({ ...base, languageRanges: [
      { end: 1, eastAsiaLanguage: 'ja-jp' }, { end: 2, eastAsiaLanguage: 'zh-cn' },
    ] });
    expect(regionalSeam.spans.map(span => [span.text, span.fontRoute.familyList]))
      .toEqual([['か', '"Plain Face", serif'], ['漢', '"SC Face", serif']]);
  });

  it('scans a scoped run context once whatever w:eastAsia values its pieces name', () => {
    const scopeWork = (count: number, hint?: 'eastAsia') => {
      const scoped = createTextLayoutService({
        fonts: createFontResolver([
          { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
        ], { scriptScopedFamilies: { 'scoped face': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } } }),
        measurer: { fingerprint: 'scoped-scan', namedFamiliesDraw: () => false, measure: request => ({
          advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 }) },
      });
      const context = 'با '.repeat(count);
      // Alternating Chinese and other w:eastAsia values: the one fact hinted
      // classification reads varies from piece to piece.
      const eastAsia = (index: number) => (index % 2 === 0 ? `en-x-${index}` : `zh-x-${index}`);
      const languageRanges = Array.from({ length: count }, (_, index) => ({
        end: 3 * (index + 1), eastAsiaLanguage: eastAsia(index) }));
      for (let index = 0; index < count; index += 1) {
        scoped.shape({ text: 'با', fontSizePt: 10, clusterGeometry: false, measure: false,
          fonts: { ascii: 'Scoped Face', eastAsia: 'Scoped Face' }, eastAsiaLanguage: eastAsia(index),
          ...(hint ? { fontHint: hint, languageRanges } : {}),
          substituteContext: { text: context, offset: 3 * index } });
      }
      return textScopeScanStats(scoped);
    };
    // One scan of the context, at 100 runs as at 400.
    expect(scopeWork(100)).toEqual({ scans: 1, utf16Units: 300 });
    expect(scopeWork(400)).toEqual({ scans: 1, utf16Units: 1200 });
    // Hinted pieces classify the context in each range's own w:eastAsia.
    expect(scopeWork(100, 'eastAsia')).toEqual({ scans: 1, utf16Units: 300 });
    expect(scopeWork(400, 'eastAsia')).toEqual({ scans: 1, utf16Units: 1200 });
  });

  it('takes no language tag call for a request naming no language', () => {
    langHelperCalls.tagCalls = 0;
    const plain = service.shape({ text: 'plain 日本 text', fontSizePt: 12, fonts, clusterGeometry: false });
    expect(plain.spans.length).toBeGreaterThan(1);
    expect(langHelperCalls.tagCalls).toBe(0);
    service.shape({ text: 'tagged', fontSizePt: 12, fonts, clusterGeometry: false, language: 'en-us' });
    expect(langHelperCalls.tagCalls).toBeGreaterThan(0);
  });
});

describe('text service: one coverage proof per requested Canvas language', () => {
  // The named families draw no `z` (nor Arabic `ا`): text holding one is
  // withheld, and the proof is of the whole text requesting a language.
  const proved: string[] = [];
  const service = createTextLayoutService({
    fonts: createFontResolver([{ requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' }]),
    measurer: {
      fingerprint: 'proof-per-request',
      namedFamiliesDraw: ({ text }) => { proved.push(text); return !/[z\u0627]/u.test(text); },
      measure: (request) => ({ advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 }),
    },
  });
  const fonts = { ascii: 'Face', highAnsi: 'Face', eastAsia: 'Face', complexScript: 'Face' };
  const shaped = (pieces: readonly (readonly [string, Record<string, unknown>])[], extra: Record<string, unknown> = {}) => {
    const text = pieces.map(([piece]) => piece).join('');
    let end = 0;
    const languageRanges = pieces.map(([piece, fields]) => ({ end: (end += piece.length), ...fields }));
    proved.length = 0;
    return service.shape({ text, fontSizePt: 10, fonts, clusterGeometry: false, substituteContext: { text, offset: 0 },
      ...extra, ...pieces[0]![1], languageRanges }).spans.map(span => [span.text, span.fontRoute.lang]);
  };

  it('proves Western text by its w:val whatever w:bidi each range names', () => {
    for (const [first, second] of [['ab', 'z'], ['z', 'ab']] as const) {
      const same = shaped([[first, { language: 'sr', complexScriptLanguage: 'he' }],
        [second, { language: 'sr', complexScriptLanguage: 'he' }]]);
      expect(same).toEqual([[first + second, undefined]]);
      expect(proved).toEqual([first + second]);
      for (const bidi of [['he', 'ar'], ['ar', 'he'], [undefined, 'ar']]) {
        expect(shaped([[first, { language: 'sr', complexScriptLanguage: bidi[0] }],
          [second, { language: 'sr', complexScriptLanguage: bidi[1] }]]), JSON.stringify(bidi)).toEqual(same);
        expect(proved).toEqual([first + second]);
      }
    }
  });

  it('proves Western text by its w:val whatever w:eastAsia each range names', () => {
    for (const [first, second] of [['ab', 'z'], ['z', 'ab']] as const) {
      expect(shaped([[first, { language: 'sr', eastAsiaLanguage: 'ja-jp' }],
        [second, { language: 'sr', eastAsiaLanguage: 'zh-cn' }]])).toEqual([[first + second, undefined]]);
      expect(proved).toEqual([first + second]);
    }
  });

  it('proves complex-script text by its w:bidi whatever w:val each range names', () => {
    for (const [first, second] of [['\u0633\u0644', '\u0627'], ['\u0627', '\u0633\u0644']] as const) {
      expect(shaped([[first, { language: 'sr', complexScriptLanguage: 'ar-sa' }],
        [second, { language: 'ru', complexScriptLanguage: 'ar-sa' }]], { complexScript: true }))
        .toEqual([[first + second, undefined]]);
      expect(proved).toEqual([first + second]);
    }
  });

  it('still proves text requesting different Canvas languages apart', () => {
    expect(shaped([['ab', { language: 'sr' }], ['z', { language: 'ru' }]])).toEqual([['ab', 'sr'], ['z', undefined]]);
  });
});

describe('linear and allocation-free paths around language ranges', () => {
  const layoutRun = (text: string, extra: Record<string, unknown> = {}) => ({
    type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'Face', isLink: false,
    background: null, vertAlign: null, hyperlink: null, ...extra,
  });
  const environment = (text: ReturnType<typeof createTextLayoutService>) => ({
    pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), layoutServices: { text } as never,
  });
  type Runs = Parameters<typeof buildSegments>[0];

  it('reads cluster prefixes over many spans in one forward pass', () => {
    // One span per `漢`, as a snapToChars line alternating admitted ja and
    // zh stretches shapes; every cluster asks for its start and end prefix.
    const work = (count: number, spanCount: number) => {
      let visits = 0;
      const per = count / spanCount;
      const spans = new Proxy(Array.from({ length: spanCount }, (_, index) => ({
        text: '\u6f22'.repeat(per), start: index * per, end: (index + 1) * per, advancePt: 10 * per,
        fontRoute: {}, font: { weight: 400, style: 'normal' },
      }) as unknown as TextShapeSpan), {
        get(target, key, receiver) {
          if (typeof key === 'string' && /^\d+$/u.test(key)) visits += 1;
          return Reflect.get(target, key, receiver);
        },
      });
      const prefix = contextualPrefixReader({ text: '\u6f22'.repeat(count), fontSizePt: 10, fonts: {} },
        spans, 10 * count, request => ({ advancePt: 10 * request.text.length, ascentPt: 8, descentPt: 2 }));
      for (let index = 0; index < count; index += 1) {
        expect(prefix(index)).toBe(10 * index);
        expect(prefix(index + 1) - prefix(index)).toBe(10);
      }
      // A boundary behind the cursor is still exact.
      expect(prefix(count >> 1)).toBe(10 * (count >> 1));
      return visits;
    };
    const tagged = [work(100, 100), work(400, 400)];
    const untagged = [work(100, 1), work(400, 1)];
    expect(untagged[1]).toBeLessThan(untagged[0]! * 5);
    expect(tagged[1]).toBeLessThan(tagged[0]! * 5);
    // Close to the untagged work: a constant number of visits per cluster
    // (about 5, against about 80,000 in all for a scan restarted per cluster).
    expect(tagged[1]).toBeLessThan(400 * 6);
  });

  it('reads the prefixes of one long span through a window', () => {
    const work = (count: number) => {
      let measured = 0;
      // The advance of `a` depends on the letter before it, as kerning does.
      const advance = (text: string) => {
        measured += text.length;
        let total = 0;
        for (let index = 0; index < text.length; index += 1) {
          total += text[index] === 'b' ? 7 : text[index - 1] === 'b' ? 4 : 5;
        }
        return total;
      };
      const text = 'aabab'.repeat(count / 5);
      const exact = advance(text);
      measured = 0;
      const span = { text, start: 0, end: count, advancePt: exact, fontRoute: {},
        font: { weight: 400, style: 'normal' } } as unknown as TextShapeSpan;
      const prefix = contextualPrefixReader({ text, fontSizePt: 10, fonts: {} },
        [span], exact, request => ({ advancePt: advance(request.text), ascentPt: 8, descentPt: 2 }));
      const read: number[] = [];
      for (let boundary = 1; boundary < count; boundary += 1) read.push(prefix(boundary));
      const total = measured;
      for (const boundary of [1, 1024, 1025, 1200, count - 1]) {
        expect(read[boundary - 1]).toBe(advance(text.slice(0, boundary)));
      }
      return total;
    };
    expect(work(20_000)).toBeLessThan(work(5_000) * 5);
  });

  it('tells where the letters of joined Arabic words end as drawn', () => {
    // A letter is 20 wide at the end of a word and 5 before one that it joins to.
    const advance = (text: string) => [...text].reduce((total, letter, index) =>
      total + (letter === ' ' ? 3 : text[index + 1] !== undefined && text[index + 1] !== ' ' ? 5 : 20), 0);
    const text = '\u0628\u0628\u0628 '.repeat(500);
    const exact = advance(text);
    const span = { text, start: 0, end: text.length, advancePt: exact, fontRoute: {},
      font: { weight: 400, style: 'normal' } } as unknown as TextShapeSpan;
    const shifts = new Map<number, number>();
    const prefix = contextualPrefixReader({ text, fontSizePt: 10, fonts: {} }, [span], exact,
      request => ({ advancePt: advance(request.text), ascentPt: 8, descentPt: 2 }), undefined, shifts);
    for (let word = 0; word < 500; word += 1) {
      const ends = [0, 1, 2, 3, 4].map(letter => word * 4 + letter);
      // Lines are fitted with the prefixes as cut.
      expect(ends.map(end => prefix(end) - word * 33)).toEqual([0, 20, 25, 30, 33]);
      expect(ends.map(end => prefix(end) - word * 33 + (shifts.get(end) ?? 0))).toEqual([0, 5, 10, 30, 33]);
    }
  });

  it('builds untagged requests without language keys and shapes them without a Han table', () => {
    const text = createTextLayoutService({
      fonts: createFontResolver([{ requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' }]),
      measurer: { fingerprint: 'untagged-keys', namedFamiliesDraw: () => true, measure: request => ({
        advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 }) },
    });
    const before = textFaceHanTableCount();
    const segments = buildSegments([
      layoutRun('plain \u6f22\u5b57 text'), layoutRun(' more', { bold: true }), layoutRun(' \u304b\u306a'),
    ] as unknown as Runs, environment(text));
    const requests = segments.flatMap(segment => ('textShapeRequest' in segment && segment.textShapeRequest
      ? [segment.textShapeRequest] : []));
    expect(requests.length).toBeGreaterThan(2);
    const languageKeys = ['language', 'complexScriptLanguage', 'canvasEastAsiaLanguage', 'scriptClassLanguage',
      'languageRanges', 'scopeLanguageRanges', 'canvasLanguagePin', 'faceText', 'verticalForms'];
    for (const request of requests) {
      expect(Object.keys(request).filter(key => languageKeys.includes(key))).toEqual([]);
    }
    expect(textFaceHanTableCount()).toBe(before);
    // Text crossing language ranges does build one.
    buildSegments([layoutRun('a\u6f22', { lang: 'en-us' }), layoutRun('\u5b57b', { lang: 'fr-fr' })] as unknown as Runs,
      environment(text));
    expect(textFaceHanTableCount()).toBeGreaterThan(before);
  });

  it('classifies untagged scalars and slot groups without language range bookkeeping', () => {
    const text = createTextLayoutService({
      fonts: createFontResolver([{ requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' }]),
      measurer: { fingerprint: 'untagged-scalars', namedFamiliesDraw: () => true, measure: request => ({
        advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 }) },
    });
    const fonts = { ascii: 'Face', highAnsi: 'Face', eastAsia: 'Face', complexScript: 'Face' };
    // The scalar and slot-group records the shaper pushes while classifying.
    const records = (request: Parameters<typeof text.shape>[0]) => {
      const pushed: object[] = [];
      const push = Array.prototype.push;
      // A plain replacement (a spy would record its own calls by pushing).
      Array.prototype.push = function (this: unknown[], ...items: unknown[]) {
        for (const item of items) {
          if (item && typeof item === 'object' && ('slot' in item || 'breakBefore' in item)) push.call(pushed, item);
        }
        return push.apply(this, items);
      };
      try {
        text.shape(request);
      } finally {
        Array.prototype.push = push;
      }
      return pushed;
    };
    const untagged = records({ text: 'ab\u6f22\u5b57 cd', fontSizePt: 10, fonts, clusterGeometry: false });
    expect(untagged.length).toBeGreaterThan(0);
    expect(untagged.filter(record => 'range' in record)).toEqual([]);
    // Text crossing language ranges records the range of each.
    const crossing = 'ab\u6f22';
    const tagged = records({ text: crossing, fontSizePt: 10, fonts, clusterGeometry: false,
      substituteContext: { text: crossing, offset: 0 }, language: 'en-us',
      languageRanges: [{ end: 1, language: 'en-us' }, { end: 3, language: 'fr-fr' }] });
    expect(tagged.length).toBeGreaterThan(0);
    expect(tagged.every(record => 'range' in record)).toBe(true);
  });

  it('keys a scoped sequence by its language-free route: w:eastAsia withheld at shaping changes no line', () => {
    // Named families draw U+10EC3 but not U+10EC4, so a Canvas language
    // admitted per run would give the two runs different routes. The East
    // Asian axis is automatic (§17.3.2.20): final shaping applies no
    // language, and the scope preflight must not either.
    const lines = (extra: Record<string, unknown>) => {
      const scoped = createTextLayoutService({
        fonts: createFontResolver([
          { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
        ], { scriptScopedFamilies: { 'scoped face': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } } }),
        measurer: { fingerprint: 'scoped-preflight', namedFamiliesDraw: ({ text }) => !text.includes('\u{10EC4}'),
          measure: request => ({ advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 }) },
      });
      const runs = [
        layoutRun('\u{10EC3}'.repeat(3), { fontFamily: 'Scoped Face', fontFamilyEastAsia: 'Scoped Face', ...extra }),
        layoutRun('\u{10EC4}'.repeat(4), { fontFamily: 'Scoped Face', fontFamilyEastAsia: 'Scoped Face', ...extra }),
      ] as unknown as Runs;
      const env = environment(scoped);
      const ctx = { font: '10px serif', letterSpacing: '0px', fontKerning: 'auto',
        measureText: (text: string) => ({ width: [...text].length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
          actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }) } as unknown as CanvasRenderingContext2D;
      return layoutLines(ctx, buildSegments(runs, env), 18, 0, 1).map(line => [...line.segments
        .map(segment => ('text' in segment ? segment.text : '')).join('')].length);
    };
    const untagged = lines({});
    expect(untagged).toEqual([3, 3, 1]);
    expect(lines({ lang: 'ar-sa', langEastAsia: 'ar-sa', langEastAsiaAutomatic: true })).toEqual(untagged);
  });

  it('wraps as untagged text where a symbol font sits only in an unused slot and w:lang tags one run', () => {
    const lines = (extra: Record<string, unknown>) => {
      const service = createTextLayoutService({
        fonts: createFontResolver([]),
        measurer: { fingerprint: 'symbol-slot', measure: request => ({ advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 }) },
      });
      const runs = [
        layoutRun('abc', { fontFamilyCs: 'Symbol', ...extra }),
        layoutRun('defg', { fontFamilyCs: 'Symbol' }),
      ] as unknown as Runs;
      const ctx = { font: '10px serif', letterSpacing: '0px', fontKerning: 'auto',
        measureText: (text: string) => ({ width: [...text].length * 5, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
          actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }) } as unknown as CanvasRenderingContext2D;
      return layoutLines(ctx, buildSegments(runs, environment(service)), 18, 0, 1).map(line => line.segments
        .map(segment => ('text' in segment ? segment.text : '')).join(''));
    };
    const untagged = lines({});
    expect(untagged).toEqual(['abc', 'def', 'g']);
    expect(lines({ lang: 'en-us' })).toEqual(untagged);
    expect(lines({ lang: 'en-us', langBidi: 'ar-sa' })).toEqual(untagged);
  });

  it('scans a hinted scoped sequence once when every token lies inside one language range', () => {
    const scopeWork = (count: number, hint?: 'eastAsia') => {
      const scoped = createTextLayoutService({
        fonts: createFontResolver([
          { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
        ], { scriptScopedFamilies: { 'scoped face': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } } }),
        measurer: { fingerprint: 'scoped-sequence', namedFamiliesDraw: () => false, measure: request => ({
          advancePt: [...request.text].length * 5, ascentPt: 8, descentPt: 2 }) },
      });
      // Alternating Chinese and other w:eastAsia values, one per token.
      buildSegments(Array.from({ length: count }, (_, index) => layoutRun('\u0628\u0627 ', {
        fontFamily: 'Scoped Face', fontFamilyEastAsia: 'Scoped Face', lang: 'ar-sa',
        langEastAsia: index % 2 === 0 ? 'en-us' : 'zh-cn', ...(hint ? { fontHint: hint } : {}),
      })) as unknown as Runs, environment(scoped));
      return textScopeScanStats(scoped);
    };
    // The sequence's context (300 or 1,200 units) is scanned once; the rest
    // is the sequence acquisition's scope key of the one distinct source run
    // text (3 units), once per classification, whatever the token count.
    expect(scopeWork(100)).toEqual({ scans: 2, utf16Units: 303 });
    expect(scopeWork(400)).toEqual({ scans: 2, utf16Units: 1203 });
    // Hinted tokens classify the context in each range's own w:eastAsia:
    // still one scan of it (two before, one per Chinese-or-not value).
    expect(scopeWork(100, 'eastAsia')).toEqual({ scans: 3, utf16Units: 306 });
    expect(scopeWork(400, 'eastAsia')).toEqual({ scans: 3, utf16Units: 1206 });
  });
});

describe('line flush: SEA break offsets of each applied-language stretch', () => {
  it('projects the offsets of a segment onto its stretches in linear work', () => {
    // A segment of `count` stretches, each with a break inside and one at
    // each seam (seams are not interior to either stretch).
    const work = (count: number) => {
      const offsets = Array.from({ length: 2 * count - 1 }, (_, index) => 2 * (index + 1));
      let reads = 0;
      const breaks = new Proxy(offsets, {
        get(target, key, receiver) {
          if (typeof key === 'string' && /^\d+$/u.test(key)) reads += 1;
          return Reflect.get(target, key, receiver);
        },
      });
      const projected = Array.from({ length: count }, (_, index) => stretchSeaBreaks(breaks, 4 * index, 4 * (index + 1)));
      expect(projected.every(stretch => stretch?.length === 1 && stretch[0] === 2)).toBe(true);
      return reads;
    };
    const small = work(100);
    const large = work(400);
    expect(large).toBeLessThan(small * 6);
    expect(large).toBeLessThan(400 * 12);
    expect(stretchSeaBreaks(undefined, 0, 4)).toBeUndefined();
    expect(stretchSeaBreaks([1, 4, 6], 0, 4)).toEqual([1]);
    expect(stretchSeaBreaks([1, 4, 6], 4, 8)).toEqual([2]);
  });
});

describe('joined word-boundary probe: a piece without a decision', () => {
  const route = { familyList: '"Face"', scope: 'test', fingerprint: 'face' } as unknown as CanvasFontRoute;
  const context = { text: 'a bc', offset: 0 };
  const left = { text: 'a ', substituteContext: context } as unknown as TextShapeRequest;
  const right = (pin: TextShapeRequest['canvasLanguagePin']) =>
    ({ text: 'bc', substituteContext: { ...context, offset: 2 }, language: 'sr-rs', canvasLanguagePin: pin }) as unknown as TextShapeRequest;

  it('joins as the withheld decision on a withheld route, keeping the other piece\'s later decisions', () => {
    const tagged = right({ group: 'latin', route: 'face', lang: null, parts: [{ end: 3, lang: null }, { end: 4, lang: 'sr-rs' }] });
    const pin = joinedPieceRequest(left, tagged, 'a bc', { fontRoute: route, script: 'ascii' })?.canvasLanguagePin;
    expect(pin).toEqual({ group: 'latin', route: 'face', lang: null,
      parts: [{ end: 2, lang: null }, { end: 3, lang: null }, { end: 4, lang: 'sr-rs' }] });
    // The inverse order: the untagged piece follows the tagged one.
    const first = { ...tagged, text: 'a ', substituteContext: context,
      canvasLanguagePin: { group: 'latin', route: 'face', lang: 'sr-rs', parts: [{ end: 1, lang: 'sr-rs' }, { end: 4, lang: null }] } } as TextShapeRequest;
    const second = { text: 'bc', substituteContext: { ...context, offset: 2 } } as unknown as TextShapeRequest;
    expect(joinedPieceRequest(first, second, 'a bc', { fontRoute: route, script: 'ascii' })?.canvasLanguagePin?.parts)
      .toEqual([{ end: 1, lang: 'sr-rs' }, { end: 2, lang: null }, { end: 4, lang: null }]);
  });

  it('declines beside an admitted language, another route or another slot group', () => {
    const admitted = right({ group: 'latin', route: 'face', lang: 'sr-rs' });
    expect(joinedPieceRequest(left, admitted, 'a bc', { fontRoute: canvasFontRouteWithLanguage(route, 'sr-rs'), script: 'ascii' }))
      .toBeUndefined();
    const withheld = right({ group: 'latin', route: 'face', lang: null });
    expect(joinedPieceRequest(left, withheld, 'a bc', { fontRoute: { ...route, fingerprint: 'other' }, script: 'ascii' }))
      .toBeUndefined();
    expect(joinedPieceRequest(left, withheld, 'a bc', { fontRoute: route, script: 'eastAsia' })).toBeUndefined();
    // Neither piece retains a decision (text without languages): as before.
    expect(joinedPieceRequest(left, { ...left, text: 'bc' }, 'a bc', { fontRoute: route, script: 'ascii' }))
      .toEqual({ ...left, text: 'a bc' });
  });
});

describe('Canvas lang at measure and paint', () => {
  const FONT_PX = 20;
  function recordingCanvas() {
    let font = `${FONT_PX}px serif`;
    const draws: Array<{ text: string; x: number; lang: string }> = [];
    const measures: Array<{ text: string; lang: string }> = [];
    const ctx = {
      lang: 'inherit',
      get font() { return font; },
      set font(v: string) { font = v; },
      letterSpacing: '0px',
      fontKerning: 'auto',
      measureText(this: { lang: string }, s: string) {
        measures.push({ text: s, lang: this.lang });
        const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? String(FONT_PX));
        // Serbian forms are narrower, so fitting depends on the language.
        const em = this.lang.startsWith('sr') ? 0.4 * p : 0.5 * p;
        // An 'fi' ligature makes advances non-additive across a seam.
        const ligatures = s.split('fi').length - 1;
        return {
          width: ([...s].length - 0.5 * ligatures) * em,
          fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
          actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
        } as TextMetrics;
      },
      fillText(this: { lang: string }, text: string, x: number) { draws.push({ text, x, lang: this.lang }); },
      save() {}, restore() {}, beginPath() {}, closePath() {}, moveTo() {}, lineTo() {},
      stroke() {}, fill() {}, fillRect() {}, strokeRect() {}, clip() {}, rect() {},
      setLineDash() {}, drawImage() {}, clearRect() {}, arc() {},
      quadraticCurveTo() {}, bezierCurveTo() {},
      createLinearGradient() { return { addColorStop() {} }; },
      scale() {}, translate() {}, rotate() {}, transform() {}, setTransform() {}, resetTransform() {},
      strokeText() {},
      fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
      textAlign: 'left' as CanvasTextAlign, textBaseline: 'alphabetic' as CanvasTextBaseline,
      direction: 'ltr' as CanvasDirection,
      globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
    };
    const canvas = { width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx };
    return { canvas: canvas as unknown as HTMLCanvasElement, ctx, draws, measures };
  }

  function run(text: string, extra: Record<string, unknown> = {}): DocxTextRun {
    return {
      type: 'text', text, bold: false, italic: true, underline: false, strikethrough: false,
      fontSize: FONT_PX, color: null, fontFamily: 'Times New Roman', isLink: false,
      background: null, vertAlign: null, hyperlink: null, ...extra,
    } as unknown as DocxTextRun;
  }

  function documentOf(runs: DocxTextRun[]): DocxDocumentModel {
    const paragraph = {
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs, defaultFontSize: FONT_PX, defaultFontFamily: 'Times New Roman', widowControl: false,
    } as unknown as DocParagraph;
    const section = {
      pageWidth: 600, pageHeight: 600, marginTop: 0, marginRight: 0, marginBottom: 0,
      marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false,
      evenAndOddHeaders: false,
    } as SectionProps;
    return {
      section, body: [paragraph as unknown as BodyElement],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
    } as unknown as DocxDocumentModel;
  }

  it('preserves numbering-level language through marker measurement and paint', async () => {
    const { canvas, ctx, draws, measures } = recordingCanvas();
    const document = documentOf([run('Body')]);
    const paragraph = document.body[0] as DocParagraph;
    paragraph.numbering = {
      numId: 1, level: 0, format: 'bullet', text: 'где', indentLeft: 0,
      tab: 18, suff: 'space', fontFamily: 'Times New Roman',
      fontFacts: { lang: 'sr-rs', fontSize: FONT_PX, italic: true },
    } as unknown as NumberingInfo;
    await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 600 });
    expect(draws.filter(draw => draw.text === 'где').map(draw => draw.lang)).toEqual(['sr-rs']);
    expect(measures.filter(measure => measure.text === 'где').map(measure => measure.lang))
      .toContain('sr-rs');
    expect(draws.filter(draw => draw.text === 'Body').map(draw => draw.lang)).toEqual(['inherit']);
    expect(ctx.lang).toBe('inherit');
  });

  it('draws a tagged run with the language it was measured with, and restores it', async () => {
    const { canvas, ctx, draws, measures } = recordingCanvas();
    await renderDocumentToCanvas(documentOf([
      run('где', { lang: 'sr-rs' }),
      run('где'),
    ]), canvas, 0, { dpr: 1, width: 600 });
    const glyphs = draws.filter((draw) => draw.text === 'где');
    expect(glyphs.map((draw) => draw.lang)).toEqual(['sr-rs', 'inherit']);
    // The second run starts where the Serbian-measured first run ends.
    expect(glyphs[1]!.x - glyphs[0]!.x).toBeCloseTo(3 * 0.4 * FONT_PX, 6);
    const textMeasures = measures.filter((measure) => measure.text === 'где');
    expect(new Set(textMeasures.map((measure) => measure.lang))).toEqual(new Set(['sr-rs', 'inherit']));
    expect(ctx.lang).toBe('inherit');
  });

  it('keeps a grapheme cluster whole across a language-only run seam', async () => {
    const { canvas, draws } = recordingCanvas();
    // A base and its variation selector authored in runs that differ only in
    // w:val stay one cluster, drawn once in the language of the cluster's
    // first unit; the rest of the second run keeps its own language.
    await renderDocumentToCanvas(documentOf([
      run('\u25fc', { lang: 'fr-ch' }),
      run('\ufe0e', { lang: 'en-us' }),
      run('ab', { lang: 'en-us' }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([['\u25fc\ufe0e', 'fr-ch'], ['ab', 'en-us']]);
  });

  it('transfers only the crossing cluster to its base language', async () => {
    const { canvas, draws } = recordingCanvas();
    // 'я' + U+0301 share one font slot and route: the cluster is one draw, in
    // Serbian (its base), and every other cluster keeps its own run language.
    await renderDocumentToCanvas(documentOf([
      run('гя', { lang: 'sr-rs' }),
      run('\u0301бв', { lang: 'en-us' }),
      run('г', { lang: 'en-us' }),
      run('д', { lang: 'sr-rs' }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([
      ['гя\u0301', 'sr-rs'], ['бвг', 'en-us'], ['д', 'sr-rs'],
    ]);
    // Each piece starts where the previous one, measured in its own
    // language, ends (Serbian forms are narrower).
    expect(draws[1]!.x - draws[0]!.x).toBeCloseTo(3 * 0.4 * FONT_PX, 6);
    expect(draws[2]!.x - draws[1]!.x).toBeCloseTo(3 * 0.5 * FONT_PX, 6);

    // The language seam inside the word is no line-break opportunity: a word
    // that does not fit after 'гггг ' moves to the next line whole.
    const wrapped = recordingCanvas();
    const narrow = documentOf([
      run('гггг гя', { lang: 'sr-rs' }),
      run('\u0301бв', { lang: 'en-us' }),
    ]);
    (narrow.section as SectionProps).pageWidth = 70;
    await renderDocumentToCanvas(narrow, wrapped.canvas, 0, { dpr: 1, width: 70 });
    expect(wrapped.draws.filter(draw => draw.text.trim())
      .map(draw => [draw.text.trim(), Math.round(draw.x * 1e6) / 1e6, draw.lang]))
      .toEqual([['гггг', 0, 'sr-rs'], ['гя\u0301', 0, 'sr-rs'], ['бв', 24, 'en-us']]);
  });

  it('confines the language transfer to the cluster in emoji and multi-run sequences', async () => {
    const { canvas, draws } = recordingCanvas();
    await renderDocumentToCanvas(documentOf([
      run('\u{1f469}', { lang: 'fr-ch' }),
      run('\u200d', { lang: 'en-us' }),
      run('\u{1f467} ', { lang: 'de-de' }),
      run('x', { lang: 'sr-rs' }),
      run('a', { lang: 'sr-rs' }),
      run('\u0301b', { lang: 'en-us' }),
      run('c', { lang: 'en-us' }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    // §17.3.2.26 font slots still delimit shaped spans (an emoji is East
    // Asian text, which these runs give no language; U+0301 is not in the
    // slot of its ASCII base), exactly as inside one run. The western
    // language of every unit of a crossing cluster is its base run's; the
    // text after the cluster keeps its own.
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([
      ['\u{1f469}', 'inherit'], ['\u200d', 'fr-ch'], ['\u{1f467}', 'inherit'], [' ', 'de-de'],
      ['xa', 'sr-rs'], ['\u0301', 'sr-rs'], ['bc', 'en-us'],
    ]);
  });

  it('draws a cluster spread over three runs as one string in its base language', async () => {
    const { canvas, draws } = recordingCanvas();
    await renderDocumentToCanvas(documentOf([
      run('\u0433', { lang: 'sr-rs' }), run('\u0301', { lang: 'en-us' }), run('\u0323', { lang: 'sr-rs' }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([['\u0433\u0301\u0323', 'sr-rs']]);
  });

  it('admits only well-formed BCP 47 tags', () => {
    expect(['sr-Latn-RS', 'i-klingon', 'zh-min-nan', 'x-private', 'iw'].map(canvasLanguageTag))
      .toEqual(['sr-latn-rs', 'i-klingon', 'zh-min-nan', 'x-private', 'he']);
    // RFC 5646 §4.5: a registered zh extlang replaces its prefix.
    expect(['zh-yue', 'zh-Yue-HK', 'zh-cmn-Hans-CN', 'zh-nan-TW'].map(canvasLanguageTag))
      .toEqual(['yue', 'yue-hk', canvasLanguageTag('cmn-Hans-CN'), 'nan-tw']);
    // Under another prefix, unregistered, or unmapped: no language.
    expect(['en-cmn-Hans-CN', 'en-eng', 'zh-abc', 'zh-yuex-HK-yue', 'ar-arz'].map(canvasLanguageTag))
      .toEqual([undefined, undefined, undefined, undefined, undefined]);
    expect(['en-a', 'en-us-gb', 'x-none', 'inherit', '', `en-${'a'.repeat(70)}`].map(canvasLanguageTag))
      .toEqual([undefined, undefined, undefined, undefined, undefined, undefined]);
    // The written spelling must be ASCII: Unicode lowering would fold
    // U+212A KELVIN SIGN to "k" and U+0130 to "i" + U+0307.
    expect(['\u212Ao-KR', 'x-\u212A', 'en-\u212A', 'en_US', 'en-US '].map(canvasLanguageTag))
      .toEqual([undefined, undefined, undefined, undefined, undefined]);
    expect(['KO-KR', 'X-Private'].map(canvasLanguageTag)).toEqual(['ko-kr', 'x-private']);
  });

  it('shapes x-none and ill-formed tags exactly as untagged text', async () => {
    const drawn = async (lang?: string) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(documentOf([run('f'), run('i', lang ? { lang } : {})]), canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => [draw.text, draw.x, draw.lang]);
    };
    const untagged = await drawn();
    expect(untagged).toEqual([['fi', 0, 'inherit']]);
    expect(await drawn('x-none')).toEqual(untagged);
    expect(await drawn('en-a')).toEqual(untagged);
  });

  it('draws a cluster of runs naming one language on every axis whole in its base language', async () => {
    const { canvas, draws } = recordingCanvas();
    const uniform = (lang: string) => ({ lang, langEastAsia: lang, langBidi: lang });
    await renderDocumentToCanvas(documentOf([
      run('\u0433', uniform('sr-rs')), run('\u0301', uniform('en-us')),
    ]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([['\u0433\u0301', 'sr-rs']]);
  });

  it('shapes every range of a mixed sequence in its own run\'s language tuple', async () => {
    const { canvas, draws } = recordingCanvas();
    const all = (lang: string) => ({ lang, langEastAsia: lang, langBidi: lang });
    // One sequence: a Serbian base, a mark and kana in ja-JP on every axis,
    // then a mark and Han with en-US on w:val and ja-JP on the other axes.
    await renderDocumentToCanvas(documentOf([
      run('\u0433', all('sr-rs')), run('\u0301\u304b', all('ja-jp')),
      run('\u0301\u6f22', { lang: 'en-us', langEastAsia: 'ja-jp', langBidi: 'ja-jp' }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.map(draw => draw.text).join('')).toBe('\u0433\u0301\u304b\u0301\u6f22');
    // No text takes another run's East Asian language.
    const language = (text: string) => draws.find(draw => draw.text.includes(text))?.lang;
    expect([language('\u0433'), language('\u304b'), language('\u6f22')]).toEqual(['sr-rs', 'ja-jp', 'ja-jp']);
  });

  it('takes no East Asian or complex-script Canvas language on an axis the parser marks automatic', async () => {
    // ECMA-376 §17.3.2.20: a style naming w:eastAsia="ja-JP" and w:bidi,
    // then a run whose <w:lang> names both attributes empty. The parser
    // keeps the inherited langEastAsia/langBidi (regional font selection,
    // bidi digit classes) and marks those Canvas axes automatic apart. (An
    // omitted attribute inherits the axis whole and is not marked.)
    const style = { lang: 'en-us', langEastAsia: 'ja-jp', langBidi: 'ar-sa' };
    const partial = { ...style, langEastAsiaAutomatic: true, langBidiAutomatic: true };
    const { canvas, draws } = recordingCanvas();
    await renderDocumentToCanvas(documentOf([run('\u6f22', partial), run('x\u5b57', style)]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([
      ['\u6f22', 'inherit'], ['x', 'en-us'], ['\u5b57', 'ja-jp'],
    ]);
    // The regional font-selection input keeps the inherited w:eastAsia.
    const text = createLayoutServices(documentOf([]), { measureContext: recordingCanvas().ctx as never }).text;
    const [han] = buildSegments([run('\u6f22', partial)] as unknown as Parameters<typeof buildSegments>[0], { pageIndex: 0, totalPages: 1,
      compat: compatProfile({ compatibilityMode: 15 }), layoutServices: { text } as never });
    expect(han && 'textShapeRequest' in han ? han.textShapeRequest : undefined).toMatchObject({
      eastAsiaLanguage: 'ja-jp', canvasEastAsiaLanguage: null,
    });
    expect(han && 'textShapeRequest' in han ? han.textShapeRequest?.complexScriptLanguage : 'unset').toBeUndefined();
    // Complex-script text: no Canvas language, while digits stay AN under
    // the per-attribute w:bidi.
    const arabic = recordingCanvas();
    await renderDocumentToCanvas(documentOf([run('\u0633 12-34', { rtl: true, ...partial })]), arabic.canvas, 0, { dpr: 1, width: 600 });
    expect(arabic.draws.map(draw => draw.text)).toEqual(expect.arrayContaining(['-', '12', '34', '\u0633']));
    expect(new Set(arabic.draws.map(draw => draw.lang))).toEqual(new Set(['inherit']));
    const inherited = recordingCanvas();
    await renderDocumentToCanvas(documentOf([run('\u0633', { cs: true, ...style })]), inherited.canvas, 0, { dpr: 1, width: 600 });
    expect(inherited.draws.map(draw => draw.lang)).toEqual(['ar-sa']);
  });

  it('draws script-class runs in their class language, cluster seams included', async () => {
    const { canvas, draws } = recordingCanvas();
    // OpenDocument runs: the three axes are the style's own values; the
    // script-class language names each run's language.
    const axes = { lang: 'fr-fr', langEastAsia: 'ja-jp', langBidi: 'ar-sa' };
    await renderDocumentToCanvas(documentOf([
      run('a\u{1d11e}', { ...axes, langScriptClass: 'fr-FR' }),
      run('\u0301\u5b57', { ...axes, langScriptClass: 'ja-JP' }),
      run('x', { ...axes, langScriptClass: '' }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.map(draw => draw.text).join('')).toBe('a\u{1d11e}\u0301\u5b57x');
    // U+1D11E and the mark completing its cluster are French (§17.3.2.26
    // font slots still delimit shaped spans, as inside one run); the class
    // without a language draws untagged.
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([
      ['a', 'fr-fr'], ['\u{1d11e}', 'fr-fr'], ['\u0301', 'fr-fr'], ['\u5b57', 'ja-jp'], ['x', 'inherit'],
    ]);
  });

  it('classes digits by the w:bidi language of their own range', async () => {
    const drawn = async (runs: DocxTextRun[]) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(documentOf(runs), canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => draw.text).sort();
    };
    // Digits of a right-to-left run are AN under an Arabic w:bidi language (segmented
    // into digit groups) and EN under a Hebrew one; runs differing only in w:bidi are
    // one sequence, and each part keeps its own class.
    const arabic = run('12-34', { rtl: true, langBidi: 'ar-sa' });
    const hebrew = run('56-78', { rtl: true, langBidi: 'he-il' });
    expect(await drawn([arabic, hebrew]))
      .toEqual([...await drawn([arabic]), ...await drawn([hebrew])].sort());
    expect(await drawn([arabic])).toEqual(['-', '12', '34']);
    expect(await drawn([hebrew])).toEqual(['56-78']);
  });

  it('keeps Arabic joining across runs whose unused w:val differs', async () => {
    const drawn = async (secondLang: string) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(documentOf([
        run('\u0633\u0644', { cs: true, lang: 'en-us', langBidi: 'ar-sa' }),
        run('\u0627\u0645', { cs: true, lang: secondLang, langBidi: 'ar-sa' }),
      ]), canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => draw.text);
    };
    const same = await drawn('en-us');
    expect(same).toEqual(['\u0633\u0644\u0627\u0645']);
    expect(await drawn('fr-fr')).toEqual(same);
  });

  it('keeps Arabic joining across runs whose unused East Asian axis differs', async () => {
    const drawn = async (second: Partial<DocxTextRun>) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(documentOf([
        run('\u0633\u0644', { cs: true, langBidi: 'ar-sa', langEastAsia: 'ja-jp' }),
        run('\u0627\u0645', { cs: true, langBidi: 'ar-sa', langEastAsia: 'ja-jp', ...second }),
      ]), canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => draw.text);
    };
    expect(await drawn({})).toEqual(['\u0633\u0644\u0627\u0645']);
    expect(await drawn({ langEastAsiaAutomatic: true } as Partial<DocxTextRun>)).toEqual(['\u0633\u0644\u0627\u0645']);
  });

  it('keeps Arabic joining across runs whose automatic w:bidi names no Canvas language', async () => {
    const drawn = async (second: Partial<DocxTextRun>) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(documentOf([
        run('\u0633\u0644', { cs: true, langBidi: 'x-none' }),
        run('\u0627\u0645', { cs: true, langBidi: 'x-none', ...second }),
      ]), canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => draw.text);
    };
    expect(await drawn({})).toEqual(['\u0633\u0644\u0627\u0645']);
    expect(await drawn({ langBidiAutomatic: true } as Partial<DocxTextRun>)).toEqual(['\u0633\u0644\u0627\u0645']);
  });

  it('keeps each forced complex-script run\'s regional East Asian value for punctuation layout', async () => {
    const lines = async (firstRegion: string, secondRegion: string) => {
      const { canvas, draws } = recordingCanvas();
      const document = documentOf([
        run('\u0633 ', { cs: true, langBidi: 'ar-sa', langEastAsia: firstRegion, fontSize: 25 }),
        run('\u0628\u062f!', { cs: true, langBidi: 'ar-sa', langEastAsia: secondRegion, fontSize: 25 }),
      ]);
      document.section.pageWidth = 55;
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 55 });
      return draws.map(draw => draw.text);
    };
    // Each run's own region decides whether its trailing '!' hangs (§17.3.1.21),
    // so swapping the regions swaps the line structure.
    // The mark is drawn apart from its word, on the right of it.
    expect(await lines('ja-jp', 'zh-cn')).toEqual(['\u0628\u062f', '\u0633', ' ', '!']);
    expect(await lines('zh-cn', 'ja-jp')).toEqual(['\u0633', ' ', '\u0628\u062f', '!']);
  });

  it('reads a punctuation mark\'s own regional value inside a piece crossing a language seam', async () => {
    const lines = async (runs: DocxTextRun[]) => {
      const { canvas, draws } = recordingCanvas();
      const document = documentOf(runs);
      document.section.pageWidth = 55;
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 55 });
      return draws.map(draw => draw.text);
    };
    const facts = { cs: true, langBidi: 'ar-sa', fontSize: 25 };
    // The seam falls inside the word: the word is still one piece, and its
    // trailing '!' hangs by the w:eastAsia of the run that holds the mark.
    for (const [first, second] of [['ja-jp', 'zh-cn'], ['zh-cn', 'ja-jp']] as const) {
      const whole = await lines([
        run('\u0633 ', { ...facts, langEastAsia: first }), run('\u0628\u062f!', { ...facts, langEastAsia: second }),
      ]);
      expect(await lines([
        run('\u0633 \u0628', { ...facts, langEastAsia: first }), run('\u062f!', { ...facts, langEastAsia: second }),
      ])).toEqual(whole);
    }
  });

  it('measures and paints a hinted East Asian forced complex-script run with its automatic axis', async () => {
    const hinted = { cs: true, fontHint: 'eastAsia', lang: 'en-us', langEastAsia: 'ja-jp' };
    const automatic = { ...hinted, langEastAsiaAutomatic: true };
    const explicit = { ...hinted };
    const kana = (extra: Record<string, unknown>) => run('\u304d', extra);
    // Alone: the automatic axis selects no Canvas language at measure or paint.
    const alone = recordingCanvas();
    await renderDocumentToCanvas(documentOf([kana(automatic)]), alone.canvas, 0, { dpr: 1, width: 600 });
    expect(alone.draws.map(draw => draw.lang)).toEqual(['inherit']);
    expect(new Set(alone.measures.filter(m => m.text.includes('\u304d')).map(m => m.lang))).toEqual(new Set(['inherit']));
    // Adjacent explicit and automatic runs, in both orders: each is measured
    // and painted in its own language.
    for (const order of [[explicit, automatic], [automatic, explicit]]) {
      const { canvas, draws, measures } = recordingCanvas();
      await renderDocumentToCanvas(documentOf(order.map((extra) => kana(extra))), canvas, 0, { dpr: 1, width: 600 });
      const expected = order.map((extra) => extra === automatic ? 'inherit' : 'ja-jp');
      expect(draws.map(draw => draw.lang)).toEqual(expected);
      expect(draws.map(draw => draw.text)).toEqual(['\u304d', '\u304d']);
      expect(new Set(measures.filter(m => m.text === '\u304d').map(m => m.lang))).toEqual(new Set(expected));
    }
  });

  it('keeps Arabic joining across script-class tags that differ only in spelling', async () => {
    const drawn = async (secondClass: string) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(documentOf([
        run('\u0633\u0644', { lang: 'ar-sa', langBidi: 'ar-sa', langScriptClass: 'ar-SA' }),
        run('\u0627\u0645', { lang: 'ar-sa', langBidi: 'ar-sa', langScriptClass: secondClass }),
      ]), canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => draw.text);
    };
    expect(await drawn('ar-SA')).toEqual(['\u0633\u0644\u0627\u0645']);
    expect(await drawn('AR-sa')).toEqual(['\u0633\u0644\u0627\u0645']);
  });

  it('shapes ranges whose applied Canvas language is withheld alike as one piece', async () => {
    // Forced complex-script runs on a route no named family draws: neither
    // w:bidi tag reaches Canvas, so the seam marks no applied state and the
    // word keeps its joining.
    const drawn = async (firstBidi: string | undefined, secondBidi: string | undefined) => {
      const { canvas, draws } = recordingCanvas();
      const face = { fontFamily: 'Fallback Face', fontFamilyCs: 'Fallback Face' };
      await renderDocumentToCanvas(documentOf([
        run('\u0633\u0644', { cs: true, ...face, ...(firstBidi ? { langBidi: firstBidi } : {}) }),
        run('\u0627\u0645', { cs: true, ...face, ...(secondBidi ? { langBidi: secondBidi } : {}) }),
      ]), canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => [draw.text, draw.lang]);
    };
    const untagged = await drawn(undefined, undefined);
    expect(untagged).toEqual([['\u0633\u0644\u0627\u0645', 'inherit']]);
    expect(await drawn('ar-sa', 'ar-eg')).toEqual(untagged);
  });

  it('still shapes ranges whose applied Canvas languages differ apart where no join crosses the seam', async () => {
    const { canvas, draws } = recordingCanvas();
    // ALEF (Joining_Type R) does not join the following MEEM.
    await renderDocumentToCanvas(documentOf([
      run('\u0633\u0644\u0627', { cs: true, langBidi: 'ar-sa' }),
      run('\u0645\u0631', { cs: true, langBidi: 'ar-eg' }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    // Right-to-left: drawn in visual order.
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([
      ['\u0645\u0631', 'ar-eg'], ['\u0633\u0644\u0627', 'ar-sa'],
    ]);
  });

  describe('cursive joining across an applied-language seam', () => {
    const render = async (runs: DocxTextRun[]) => {
      const { canvas, draws, measures } = recordingCanvas();
      await renderDocumentToCanvas(documentOf(runs), canvas, 0, { dpr: 1, width: 600 });
      return { draws: draws.map(draw => [draw.text, draw.lang, draw.x]), measures };
    };
    const word = async (pieces: readonly string[], langs: readonly (string | undefined)[]) => render(
      pieces.map((text, index) => run(text, { cs: true, ...(langs[index] ? { langBidi: langs[index] } : {}) })));

    it('paints a word whose letters join across the seams as the untagged word', async () => {
      // KAF TEH | ALEF BEH over four w:bidi languages: KAF-TEH-ALEF join.
      const pieces = ['\u0643', '\u062a', '\u0627', '\u0628'];
      const untagged = await word(pieces, [undefined, undefined, undefined, undefined]);
      expect(untagged.draws).toEqual([['\u0643\u062a\u0627\u0628', 'inherit', expect.any(Number)]]);
      const tagged = await word(pieces, ['ar-sa', 'fa-ir', 'ur-pk', 'ar-eg']);
      expect(tagged.draws).toEqual(untagged.draws);
      expect(new Set(tagged.measures.map(m => m.lang))).toEqual(new Set(['inherit']));
    });

    it('treats ZWJ as joining and keeps the word whole', async () => {
      // ALEF (Joining_Type R) joins no following letter; only the ZWJ makes
      // the seam a join.
      const pieces = ['\u0627\u200d', '\u0645'];
      const untagged = await word(pieces, [undefined, undefined]);
      expect(untagged.draws.length).toBe(1);
      expect(await word(pieces, ['ar-sa', 'ar-eg'])).toEqual(untagged);
    });

    it('withholds an astral joining script as one span', async () => {
      // ADLAM SMALL LETTER ALIF... (U+1E922, Joining_Type D) over two runs.
      const pieces = ['\u{1E922}', '\u{1E922}'];
      const tagged = await word(pieces, ['ar-sa', 'fa-ir']);
      expect(tagged.draws.map(draw => draw.slice(0, 2))).toEqual([['\u{1E922}\u{1E922}', 'inherit']]);
    });

    it('withholds only the joined word, keeping its neighbours\' languages', async () => {
      const tagged = await word(['\u0633\u0644\u0627\u0645 \u0643', '\u062a\u0627\u0628 \u0633\u0644\u0645'],
        ['ar-sa', 'fa-ir']);
      const painted = tagged.draws.filter(draw => String(draw[0]).trim() !== '')
        .map(draw => [String(draw[0]).trim(), draw[1]]);
      expect(painted).toEqual(expect.arrayContaining([
        ['\u0633\u0644\u0627\u0645', 'ar-sa'],
        ['\u0643\u062a\u0627\u0628', 'inherit'],
        ['\u0633\u0644\u0645', 'fa-ir'],
      ]));
      expect(painted.length).toBe(3);
    });

    it('keeps the languages apart where ZWNJ breaks the join', async () => {
      const tagged = await word(['\u0628\u200c', '\u0628'], ['ar-sa', 'ar-eg']);
      expect(tagged.draws.map(draw => draw.slice(0, 2))).toEqual([
        ['\u0628', 'ar-eg'], ['\u0628\u200c', 'ar-sa'],
      ]);
    });

    it('skips transparent marks when deciding the join', async () => {
      // BEH + FATHA | BEH: the mark is transparent, BEH-BEH join.
      const pieces = ['\u0628\u064e', '\u0628'];
      expect(await word(pieces, ['ar-sa', 'ar-eg'])).toEqual(await word(pieces, [undefined, undefined]));
    });
  });

  it('breaks Thai across a language seam exactly as the same text without one', async () => {
    const lines = async (runs: DocxTextRun[]) => {
      const { canvas, ctx, draws } = recordingCanvas();
      const ys: number[] = [];
      const fill = ctx.fillText;
      ctx.fillText = function (this: typeof ctx, text: string, x: number, y?: number) {
        ys.push(y ?? 0);
        return fill.call(this, text, x);
      };
      const document = documentOf(runs);
      document.section.pageWidth = 30;
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 30 });
      const byLine = new Map<number, string>();
      draws.forEach((draw, index) => byLine.set(ys[index]!, (byLine.get(ys[index]!) ?? '') + draw.text));
      return [...byLine.entries()].sort(([a], [b]) => a - b).map(([, text]) => text);
    };
    const thaiFontSize = { fontSize: 10 };
    const untagged = await lines([run('xx \u0e20\u0e32\u0e29\u0e32\u0e44\u0e17\u0e22', thaiFontSize)]);
    expect(untagged).toEqual(['xx ', '\u0e20\u0e32\u0e29\u0e32', '\u0e44\u0e17\u0e22']);
    expect(await lines([
      run('xx \u0e20\u0e32', thaiFontSize), run('\u0e29\u0e32\u0e44\u0e17\u0e22', thaiFontSize),
    ])).toEqual(untagged);
    // A seam inside the first dictionary word, and one inside the second.
    expect(await lines([
      run('xx \u0e20\u0e32', { ...thaiFontSize, lang: 'th-th' }),
      run('\u0e29\u0e32\u0e44\u0e17\u0e22', { ...thaiFontSize, lang: 'en-us' }),
    ])).toEqual(untagged);
    expect(await lines([
      run('xx \u0e20\u0e32\u0e29\u0e32\u0e44', { ...thaiFontSize, lang: 'th-th' }),
      run('\u0e17\u0e22', { ...thaiFontSize, lang: 'en-us' }),
    ])).toEqual(untagged);
  });

  /** The page's draw calls at `width`, and its line contents in order. */
  async function laidOut(runs: DocxTextRun[], width: number) {
    const { canvas, ctx, draws } = recordingCanvas();
    const ys: number[] = [];
    const fill = ctx.fillText;
    ctx.fillText = function (this: typeof ctx, text: string, x: number, y?: number) {
      ys.push(y ?? 0);
      return fill.call(this, text, x);
    };
    const document = documentOf(runs);
    document.section.pageWidth = width;
    await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width });
    const byLine = new Map<number, string>();
    draws.forEach((draw, index) => byLine.set(ys[index]!, (byLine.get(ys[index]!) ?? '') + draw.text));
    return {
      lines: [...byLine.entries()].sort(([a], [b]) => a - b).map(([, text]) => text),
      draws: draws.map((draw, index) => [draw.text, draw.x, ys[index]!, draw.lang]),
    };
  }

  it('wraps an unbreakable word across a language seam exactly as the same text without one', async () => {
    // Ten digits fill the 50pt line. The seam must not become a place the
    // emergency wrap treats differently: the follower is fitted with the
    // contiguous text, not retained whole behind a full first piece.
    const size = { fontSize: 10 };
    const digits = ['1234567890', '12345678901234567890'] as const;
    const untagged = (await laidOut([run(digits[0], size), run(digits[1], size)], 50)).lines;
    expect(untagged).toEqual(['1234567890', '1234567890', '1234567890']);
    expect((await laidOut([
      run(digits[0], { ...size, lang: 'th-th' }), run(digits[1], { ...size, lang: 'en-us' }),
    ], 50)).lines).toEqual(untagged);
    // The same on a route whose languages are withheld: identical draws too.
    const face = { ...size, fontFamily: 'Fallback Face' };
    const plain = await laidOut([run(digits[0], face), run(digits[1], face)], 50);
    expect(await laidOut([
      run(digits[0], { ...face, lang: 'th-th' }), run(digits[1], { ...face, lang: 'en-us' }),
    ], 50)).toEqual(plain);
  });

  it('splits a dictionary word wider than the line across a language seam as without one', async () => {
    const size = { fontSize: 10 };
    const untagged = (await laidOut([run('xx ภาษาไทย', size)], 17)).lines;
    expect(untagged).toEqual(['xx ', 'ภาษ', 'า', 'ไทย']);
    expect((await laidOut([
      run('xx ภา', { ...size, lang: 'th-th' }), run('ษาไทย', { ...size, lang: 'en-us' }),
    ], 17)).lines).toEqual(untagged);
    // A seam of w:eastAsia or w:bidi alone is no line-break fact either.
    expect((await laidOut([
      run('xx ภา', { ...size, langEastAsia: 'ja-jp' }), run('ษาไทย', { ...size, langEastAsia: 'zh-cn' }),
    ], 17)).lines).toEqual(untagged);
    expect((await laidOut([
      run('xx ภา', { ...size, langBidi: 'ar-sa' }), run('ษาไทย', { ...size, langBidi: 'he-il' }),
    ], 17)).lines).toEqual(untagged);
  });

  it('draws each applied language of one wrapped piece through its own route', async () => {
    // One Thai phrase, three applied languages: lines break as untagged, and
    // every stretch is drawn in the language it was measured in.
    const size = { fontSize: 10 };
    const text = 'ภาษาไทย';
    const untagged = await laidOut([run(text, size)], 22);
    const tagged = await laidOut([
      run(text.slice(0, 2), { ...size, lang: 'th-th' }), run(text.slice(2, 5), { ...size, lang: 'en-us' }),
      run(text.slice(5), { ...size, lang: 'lo-la' }),
    ], 22);
    expect(tagged.lines).toEqual(untagged.lines);
    expect(tagged.draws.map(([drawn, , , lang]) => [drawn, lang])).toEqual([
      ['ภา', 'th-th'], ['ษา', 'en-us'], ['ไ', 'en-us'], ['ทย', 'lo-la'],
    ]);
    // The stretches of a line abut: each starts where the previous ends.
    expect(tagged.draws.map(([, x]) => x)).toEqual([0, 10, 0, 5]);
  });

  it('fits and places a word by the advances of each applied language', async () => {
    // Serbian forms are narrower in the recording face (4pt against 5pt).
    const size = { fontSize: 10 };
    const runs = [run('xx abc', { ...size, lang: 'sr-rs' }), run('def', { ...size, lang: 'en-us' })];
    // 'xx ' 12 + 'abc' 12 + 'def' 15 = 39: the word fits a 40pt line whole,
    // each stretch drawn where the previous one's measured advance ends.
    expect((await laidOut(runs, 40)).draws.map(([text, x, , lang]) => [text, x, lang])).toEqual([
      ['xx ', 0, 'sr-rs'], ['abc', 12, 'sr-rs'], ['def', 24, 'en-us'],
    ]);
    // At 38pt it does not, and moves down as one word.
    const wrapped = await laidOut(runs, 38);
    expect(wrapped.lines).toEqual(['xx ', 'abcdef']);
    expect(wrapped.draws.map(([text, x, , lang]) => [text, x, lang])).toEqual([
      ['xx ', 0, 'sr-rs'], ['abc', 0, 'sr-rs'], ['def', 12, 'en-us'],
    ]);
  });

  it('charges a word-boundary kerning pair only where the joined probe shapes in both pieces\' states', async () => {
    // The recording face's advances are additive in every language, so
    // kerning (w:kern) moves no word: a seam inside the next word must not
    // turn the language difference of its later stretch into a pair.
    const size = { fontSize: 10, kerning: 1 };
    const placed = async (runs: DocxTextRun[]) =>
      (await laidOut(runs, 600)).draws.map(([text, x, , lang]) => [text, x, lang]);
    expect(await placed([run('a b', { ...size, lang: 'ru-ru' }), run('c', { ...size, lang: 'sr-rs' })])).toEqual([
      ['a ', 0, 'ru-ru'], ['b', 10, 'ru-ru'], ['c', 15, 'sr-rs'],
    ]);
    // The reverse order: the Serbian first piece, the Russian later stretch.
    expect(await placed([run('a b', { ...size, lang: 'sr-rs' }), run('c', { ...size, lang: 'ru-ru' })])).toEqual([
      ['a ', 0, 'sr-rs'], ['b', 8, 'sr-rs'], ['c', 12, 'ru-ru'],
    ]);
    // A withheld later stretch ('ж', which only a fallback draws) shapes
    // untagged in the joined probe too, not in the first piece's Serbian.
    expect(await placed([run('a b', { ...size, lang: 'sr-rs' }), run('ж', { ...size, lang: 'ru-ru' })])).toEqual([
      ['a ', 0, 'sr-rs'], ['b', 8, 'sr-rs'], ['ж', 12, 'inherit'],
    ]);
  });

  it('keeps a word-boundary kerning pair between a withheld language and untagged text', async () => {
    // A face kerning the 'a␣' + 'b' boundary by −2 pt, on a route whose
    // named families draw nothing: sr-rs is withheld there, so both pieces
    // paint in 'inherit' and the pair is that of untagged text.
    const placed = async (runs: DocxTextRun[]) => {
      const { canvas, ctx, draws } = recordingCanvas();
      const measure = ctx.measureText;
      ctx.measureText = function (this: typeof ctx, s: string) {
        const metrics = measure.call(this, s);
        const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(this.font)?.[1] ?? String(FONT_PX));
        const pairs = this.fontKerning === 'none' ? 0 : s.split(/ [b\u0436]/).length - 1;
        return { ...metrics, width: metrics.width - pairs * 0.2 * p } as TextMetrics;
      };
      const document = documentOf(runs);
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 600 });
      return draws.map(draw => [draw.text, draw.x, draw.lang]);
    };
    const face = { fontSize: 10, kerning: 1, fontFamily: 'Fallback Face' };
    stretchListReads.joinedRequests = 0;
    const untagged = await placed([run('a ', face), run('b', face)]);
    // Untagged pieces build the joined request directly, as before languages:
    // one request literal per probe (the adapter spreads the first piece's
    // request once; the helper that joins tagged pieces is never entered).
    expect(stretchListReads.joinedRequests).toBe(0);
    expect(untagged).toEqual([['a ', 0, 'inherit'], ['b', 8, 'inherit']]);
    // A withheld language on either side of the seam, the other untagged.
    expect(await placed([run('a ', { ...face, lang: 'sr-rs' }), run('b', face)])).toEqual(untagged);
    expect(await placed([run('a ', face), run('b', { ...face, lang: 'sr-rs' })])).toEqual(untagged);
    // The tagged piece's retained decisions elsewhere in the probe stay its
    // own: 'ж' (which only a fallback draws) is withheld at the seam, the
    // later Serbian 'c' of the same piece admitted (narrower forms).
    const admitting = { fontSize: 10, kerning: 1 };
    expect(await placed([run('a ', admitting), run('\u0436', { ...admitting, lang: 'ru-ru' }),
      run('c', { ...admitting, lang: 'sr-rs' })]))
      .toEqual([['a ', 0, 'inherit'], ['\u0436', 8, 'inherit'], ['c', 13, 'sr-rs']]);
    // An admitted language beside untagged text: the joined probe cannot
    // carry both states, so no pair is charged in either order.
    expect(await placed([run('a ', { ...admitting, lang: 'sr-rs' }), run('b', admitting)]))
      .toEqual([['a ', 0, 'sr-rs'], ['b', 8, 'inherit']]);
    expect(await placed([run('a ', admitting), run('b', { ...admitting, lang: 'sr-rs' })]))
      .toEqual([['a ', 0, 'inherit'], ['b', 10, 'sr-rs']]);
  });

  it('breaks lines across admitted language seams as untagged text in every layout mode', async () => {
    // Justified, right-to-left, vertical, character-grid and condensed
    // paragraphs each place and measure a line's text their own way; the
    // seam stays outside all of it until the line is closed.
    const modes: ReadonlyArray<Readonly<{
      name: string; paragraph?: Record<string, unknown>; section?: Record<string, unknown>; facts?: Record<string, unknown>;
    }>> = [
      { name: 'justified', paragraph: { alignment: 'both' } },
      { name: 'rtl paragraph', paragraph: { bidi: true } },
      { name: 'vertical', section: { textDirection: 'tbRl' } },
      { name: 'snapToChars', section: { docGridType: 'snapToChars', docGridLinePitch: 18, docGridCharSpace: 0 } },
      { name: 'linesAndChars', section: { docGridType: 'linesAndChars', docGridLinePitch: 18, docGridCharSpace: 1024 } },
      { name: 'condensed', facts: { charSpacing: -2 } },
      { name: 'expanded', facts: { charSpacing: 1.5 } },
      { name: 'scaled', facts: { charScale: 0.8 } },
    ];
    const western = { axis: 'lang', tags: ['th-th', 'en-us', 'lo-la'] };
    const samples: ReadonlyArray<Readonly<{ text: string; axis: string; tags: string[]; facts?: Record<string, unknown> }>> = [
      { text: 'ocean tides 1234567890123456789012345 wrap-around words', ...western },
      { text: 'xx ภาษาไทยภาษาไทย yy', ...western },
      { text: 'ab日本語の文字cd あいう', ...western },
      // Forced complex-script Arabic, by w:bidi (one digit class throughout).
      { text: 'سلام عليكم ورحمة الله وبركاته',
        axis: 'langBidi', tags: ['ar-sa', 'ar-eg', 'fa-ir'], facts: { cs: true, rtl: true } },
    ];
    const content = async (mode: (typeof modes)[number], runs: DocxTextRun[], width: number) => {
      const { canvas, draws } = recordingCanvas();
      const document = documentOf(runs);
      Object.assign(document.body[0] as unknown as Record<string, unknown>, mode.paragraph);
      const vertical = mode.section?.textDirection !== undefined;
      Object.assign(document.section, vertical
        ? { pageWidth: 600, pageHeight: width } : { pageWidth: width, pageHeight: 600 }, mode.section);
      const positions: string[] = [];
      const ctx = canvas.getContext('2d') as unknown as { fillText: (text: string, x: number, y: number) => void };
      const fill = ctx.fillText;
      ctx.fillText = function (this: unknown, text: string, x: number, y: number) {
        // (The recording context applies no transform: `y` is the line's
        // baseline, of a column too.)
        positions.push(y.toFixed(3));
        return fill.call(this, text, x, y);
      };
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: vertical ? 600 : width });
      // The characters of each line.
      const byLine = new Map<string, string>();
      draws.forEach((draw, index) => byLine.set(positions[index]!, (byLine.get(positions[index]!) ?? '') + draw.text));
      return [...byLine.entries()].map(([place, text]) => `${place}:${[...text].sort().join('')}`);
    };
    for (const mode of modes) {
      for (const { text, axis, tags, facts } of samples) {
        for (const cut of [2, 5, 9, 14]) {
          const size = { fontSize: 10, ...facts, ...mode.facts };
          const pieces = [text.slice(0, cut), text.slice(cut, cut + 3), text.slice(cut + 3)];
          const untagged = await content(mode, pieces.map((piece) => run(piece, size)), 40);
          const tagged = await content(mode, pieces.map((piece, index) => run(piece, { ...size, [axis]: tags[index] })), 40);
          // (A scaled run is drawn under a transform, which the recording
          // context does not apply: its lines share one baseline here.)
          if (mode.facts?.charScale === undefined) expect(untagged.length, mode.name).toBeGreaterThan(1);
          expect(tagged, `${mode.name}: ${JSON.stringify(pieces)}`).toEqual(untagged);
        }
      }
    }
  }, 30000);

  it('lays out a paragraph with a language seam inside every word in linear language work', async () => {
    // Every word crosses one seam, so every piece carries the sequence's
    // language ranges. The work per piece must follow the ranges it crosses,
    // never all ranges of the paragraph: tag calls and measured text grow
    // with the paragraph, not with its square.
    const work = async (words: number) => {
      const { canvas, measures } = recordingCanvas();
      const document = documentOf(Array.from({ length: words }, (_, index) => run(
        index % 2 ? 'ไทย ' : 'ภาษา',
        { fontSize: 10, lang: ['th-th', 'lo-la', 'en-us'][index % 3] },
      )));
      Object.assign(document.section, { pageWidth: 200, pageHeight: 100000 });
      langHelperCalls.tagCalls = 0;
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 200 });
      return { tags: langHelperCalls.tagCalls, measured: measures.reduce((sum, call) => sum + call.text.length, 0) };
    };
    const small = await work(200);
    const large = await work(800);
    expect(small.tags).toBeGreaterThan(0);
    expect(large.tags).toBeLessThan(small.tags * 5);
    expect(large.measured).toBeLessThan(Math.max(small.measured, 1) * 5);
  }, 30000);

  it('admits overflow punctuation of untagged text from the segment\'s own facts, with no range lookup', async () => {
    const lookups = async (runs: DocxTextRun[]) => {
      const { canvas } = recordingCanvas();
      const document = documentOf(runs);
      Object.assign(document.section, { pageWidth: 100, pageHeight: 10000 });
      stretchListReads.punctuationRanges = 0;
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 100 });
      return stretchListReads.punctuationRanges;
    };
    const text = '\u6f22\u5b57\u3001\u6f22\u5b57\u3002'.repeat(8);
    expect(await lookups([run(text)])).toBe(0);
    expect(await lookups([run(text, { langEastAsia: 'ja-jp' })])).toBe(0);
    // A segment crossing ranges resolves the mark's own range.
    expect(await lookups([run(text, { langEastAsia: 'ja-jp' }),
      run(text, { langEastAsia: 'ja-jp', langEastAsiaAutomatic: true })])).toBeGreaterThan(0);
  });

  it('slices a line\'s punctuation adjustments per language stretch in linear work', async () => {
    // One wide line of `漢、` runs alternating an explicit and an automatic
    // w:eastAsia of one value: one segment, one adjustment and one applied
    // language stretch per run. Each stretch reads only its own adjustments.
    // A last ideograph crosses the line end by 2pt, which every mark shares
    // (WORD_LINE_END_PUNCTUATION_OVERHANG).
    const work = async (count: number) => {
      const { canvas, ctx } = recordingCanvas();
      // Tight ink: the comma's trailing half cell is removable whitespace.
      const measure = ctx.measureText;
      ctx.measureText = function (this: typeof ctx, text: string) {
        const metrics = measure.call(this, text);
        return { ...metrics, actualBoundingBoxLeft: 0,
          actualBoundingBoxRight: text === '\u3001' ? metrics.width / 2 : metrics.width } as TextMetrics;
      };
      const document = documentOf(Array.from({ length: count + 1 }, (_, index) => run(index < count ? '\u6f22\u3001' : '\u6f22', {
        langEastAsia: 'ja-jp', ...(index % 2 ? { langEastAsiaAutomatic: true } : {}),
      })));
      (document as unknown as { settings: unknown }).settings = { characterSpacingControl: 'compressPunctuation' };
      Object.assign(document.section, { pageWidth: (2 * count + 1) * FONT_PX / 2 - 2, pageHeight: 1000 });
      stretchListReads.count = 0;
      stretchListReads.splits = 0;
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: document.section.pageWidth });
      return { reads: stretchListReads.count, splits: stretchListReads.splits };
    };
    const small = await work(100);
    const large = await work(400);
    expect(small.splits).toBe(1);
    expect(small.reads).toBeGreaterThan(100);
    // About a constant number of reads per adjustment (against 10,000 and
    // 160,000 for the whole list filtered per stretch).
    expect(large.reads).toBeLessThan(small.reads * 6);
    expect(large.reads).toBeLessThan(400 * 16);
  }, 30000);

  it('keeps a forced complex-script word whole across a seam that changes no digit class', async () => {
    // w:bidi classes this run's digits AN on one side of the seam only; the
    // word holds no digit, so nothing is cut and the joining survives.
    const face = { cs: true, fontFamily: 'Fallback Face', fontFamilyCs: 'Fallback Face' };
    const untagged = await laidOut([run('سل', face), run('ام', face)], 600);
    expect(untagged.draws.map(([text]) => text)).toEqual(['سلام']);
    expect(await laidOut([
      run('سل', { ...face, langBidi: 'ar-sa' }), run('ام', { ...face, langBidi: 'en-us' }),
    ], 600)).toEqual(untagged);
  });

  it('lays out text with language-only seams on a withholding route exactly as untagged text', async () => {
    // Property: on a route whose named families draw nothing (every language
    // is withheld), seams of §17.3.2.20 languages alone change no line and
    // no draw call, wherever they fall and whatever they name.
    let seed = 0x2121;
    const random = () => {
      seed = (seed + 0x6d2b79f5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    const pick = <T,>(values: readonly T[]): T => values[Math.floor(random() * values.length)]!;
    const western = [undefined, 'th-th', 'en-us', 'sr-rs', 'ar-sa', 'x-none'] as const;
    const samples: ReadonlyArray<Readonly<{
      text: string; facts?: Record<string, unknown>; axes: ReadonlyArray<'lang' | 'langEastAsia' | 'langBidi'>;
      tags?: readonly (string | undefined)[];
    }>> = [
      { text: 'office files 1234567890123456789012345 wrap-around words', axes: ['lang'] },
      { text: 'xx ภาษาไทยภาษาไทย yy', axes: ['lang', 'langEastAsia', 'langBidi'] },
      { text: 'ab日本語の文字cd あいう', axes: ['lang'] },
      { text: 'سلام عليكم سلام', facts: { cs: true, fontFamilyCs: 'Fallback Face' },
        axes: ['lang', 'langEastAsia', 'langBidi'], tags: [undefined, 'ar-sa', 'ar-eg', 'fa-ir'] },
    ];
    for (const sample of samples) {
      const base = { fontSize: 10, fontFamily: 'Fallback Face', ...sample.facts };
      for (let round = 0; round < 6; round += 1) {
        const cuts = new Set<number>();
        const count = 1 + Math.floor(random() * 4);
        while (cuts.size < count) cuts.add(1 + Math.floor(random() * (sample.text.length - 1)));
        const bounds = [0, ...[...cuts].sort((a, b) => a - b), sample.text.length];
        const pieces = bounds.slice(0, -1).map((from, index) => sample.text.slice(from, bounds[index + 1]!));
        const tagged = pieces.map((piece) => run(piece, {
          ...base,
          ...Object.fromEntries(sample.axes.map((axis) => [axis, pick(sample.tags ?? western)])
            .filter(([, tag]) => tag !== undefined)),
        }));
        for (const width of [17, 33, 50, 120]) {
          const untagged = await laidOut(pieces.map((piece) => run(piece, base)), width);
          expect(await laidOut(tagged, width), `${JSON.stringify(pieces)} at ${width}`).toEqual(untagged);
        }
      }
    }
  }, 30000);

  it('breaks text with seams of admitted languages exactly as untagged text', async () => {
    // The applied languages differ here, so the draw calls do; the lines do
    // not: break opportunities and emergency fits are those of the
    // contiguous text. (The recording face is as wide in each language used,
    // and the samples hold no 'fi' ligature for a seam to shape apart.)
    const size = { fontSize: 10 };
    const samples = [
      'ocean tides 1234567890123456789012345 wrap-around words',
      'xx ภาษาไทยภาษาไทย yy',
    ];
    const tags = ['th-th', 'en-us', 'lo-la', undefined];
    for (const text of samples) {
      // (Every second seam of the long sample keeps the test quick.)
      for (let cut = 1; cut < text.length; cut += text.length > 30 ? 2 : 1) {
        const pieces = [text.slice(0, cut), text.slice(cut)];
        for (const width of [17, 50]) {
          const untagged = (await laidOut(pieces.map((piece) => run(piece, size)), width)).lines;
          const tagged = await laidOut(pieces.map((piece, index) => run(piece, {
            ...size, ...(tags[(cut + index) % tags.length] ? { lang: tags[(cut + index) % tags.length] } : {}),
          })), width);
          expect(tagged.lines, `${JSON.stringify(pieces)} at ${width}`).toEqual(untagged);
        }
      }
    }
  }, 30000);

  it('fits admitted text by its admitted advances, which may differ from the untagged ones', async () => {
    // The invariant (language-parts.ts): break opportunities are those of
    // the untagged text; lines are the untagged ones wherever the shaped
    // advances agree; where admitted languages shape different advances,
    // fitting uses those advances. Canvas shapes a string in one language,
    // so no ligature crosses a seam between two admitted languages.
    const size = { fontSize: 10 };
    // Untagged 'office' takes its 'fi' ligature: 5.5 ems = 27.5pt fits.
    expect((await laidOut([run('off', size), run('ice', size)], 27.5)).lines).toEqual(['office']);
    // Admitted en-US and th-TH shape 'off' and 'ice' apart (30pt): the word
    // is wider than the line and is cut by the emergency fit, by design.
    const admitted = await laidOut([run('off', { ...size, lang: 'en-us' }), run('ice', { ...size, lang: 'th-th' })], 27.5);
    expect(admitted.lines).toEqual(['offic', 'e']);
    expect(admitted.draws.map(([text, , , lang]) => [text, lang]))
      .toEqual([['off', 'en-us'], ['ic', 'th-th'], ['e', 'th-th']]);
    // Where the admitted advances are the untagged ones (no ligature for the
    // seam to shape apart), the lines are the untagged lines.
    for (const width of [27.5, 30, 40]) {
      const untagged = (await laidOut([run('ocean', size), run('tide', size)], width)).lines;
      expect((await laidOut([run('ocean', { ...size, lang: 'en-us' }), run('tide', { ...size, lang: 'th-th' })], width)).lines)
        .toEqual(untagged);
    }
  });

  it('takes the direct path for untagged text: no language access, no helper call', async () => {
    const { canvas, ctx, draws } = recordingCanvas();
    // The recording double reads `lang` inside measureText and fillText; any
    // other access is the renderer's.
    let inDouble = false;
    let accesses = 0;
    let value = 'inherit';
    Object.defineProperty(ctx, 'lang', {
      get: () => { if (!inDouble) accesses += 1; return value; },
      set: (next: string) => { accesses += 1; value = next; },
    });
    for (const name of ['measureText', 'fillText'] as const) {
      const original = ctx[name] as (...args: never[]) => unknown;
      (ctx as Record<string, unknown>)[name] = function (this: unknown, ...args: never[]) {
        inDouble = true;
        try { return original.apply(this, args); } finally { inDouble = false; }
      };
    }
    langHelperCalls.count = 0;
    langHelperCalls.tagCalls = 0;
    // Several runs of one sequence, the case that keys each run's languages.
    await renderDocumentToCanvas(documentOf([
      run('plain text'), run(' more', { bold: true }), run(' and'), run(' more'),
    ]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.length).toBeGreaterThan(0);
    expect(accesses).toBe(0);
    expect(langHelperCalls.count).toBe(0);
    expect(langHelperCalls.tagCalls).toBe(0);
    // A tagged run does use them.
    await renderDocumentToCanvas(documentOf([run('tagged', { lang: 'sr-rs' })]), canvas, 0, { dpr: 1, width: 600 });
    expect(langHelperCalls.count).toBeGreaterThan(0);
  });

  it('takes the direct path for an untagged ruby base and guide: no helper call', async () => {
    const { canvas, draws } = recordingCanvas();
    langHelperCalls.count = 0;
    await renderDocumentToCanvas(documentOf([run('base', {
      ruby: { text: 'abcde', fontSizePt: FONT_PX / 2 },
    })]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.some(draw => draw.text.includes('a'))).toBe(true);
    expect(langHelperCalls.count).toBe(0);
  });

  it('builds no language key part for untagged intrinsic pieces', () => {
    const context: ParagraphLayoutContext = {
      lineGrid: { active: false, pitchPt: null },
      characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
      rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
      physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0,
      lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0, baseRtl: false,
      isJustified: false, stretchLastLine: false, tabStops: [], hasRuby: false, hasEastAsianText: false,
      kinsoku: { enabled: true, lineStartForbidden: new Set(), lineEndForbidden: new Set() }, defaultTabPt: 36,
    };
    const measure = (runs: DocxTextRun[]) => {
      const { ctx } = recordingCanvas();
      const document = documentOf(runs);
      const services = createLayoutServices(document, { measureContext: ctx as unknown as CanvasRenderingContext2D });
      langHelperCalls.tagCalls = 0;
      measureParagraphIntrinsicWidths(
        document.body[0] as unknown as Parameters<typeof measureParagraphIntrinsicWidths>[0], context, 1000,
        { context: ctx as unknown as CanvasRenderingContext2D, fontFamilyClasses: {} }, {
          pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
          documentHasEastAsianText: false, compat: compatProfile({ compatibilityMode: 15 }),
          layoutServices: services,
        },
      );
      return langHelperCalls.tagCalls;
    };
    const untagged = measure([run('plain'), run(' text', { bold: true }), run(' more')]);
    const tagged = measure([run('plain', { lang: 'sr-rs' }), run(' text', { lang: 'sr-rs', bold: true })]);
    expect(untagged).toBe(0);
    expect(tagged).toBeGreaterThan(untagged);
  });

  it('takes the direct path for untagged vertical text: no helper call', async () => {
    const { canvas, draws } = recordingCanvas();
    const document = documentOf([run('\u304b')]);
    (document.section as unknown as Record<string, unknown>).textDirection = 'tbRl';
    langHelperCalls.count = 0;
    await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 600 });
    expect(draws.length).toBeGreaterThan(0);
    expect(langHelperCalls.count).toBe(0);
  });

  it('measures overlay slices in the run language', () => {
    const calls: Array<[string, string | undefined]> = [];
    const measureForFont = (font: string, lang?: string) => {
      calls.push([font, lang]);
      return (s: string) => s.length;
    };
    const base = { text: 'где', x: 0, y: 0, w: 1, h: 1, fontSize: 10, font: '10px A' };
    runOverlayMeasure({ ...base, lang: 'sr-rs' }, measureForFont);
    runOverlayMeasure({ ...base, lang: 'sr-rs', referenceFont: { font: '64px A', scale: 0.25 } }, measureForFont);
    runOverlayMeasure(base, measureForFont);
    expect(calls).toEqual([['10px A', 'sr-rs'], ['64px A', 'sr-rs'], ['10px A', undefined]]);
  });

  it('calls the measurer factory with the font alone for untagged runs', () => {
    const argumentCounts: number[] = [];
    const measureForFont = function (_font: string, _lang?: string) {
      argumentCounts.push(arguments.length);
      return (s: string) => s.length;
    };
    const base = { text: 'abc', x: 0, y: 0, w: 1, h: 1, fontSize: 10, font: '10px A' };
    runOverlayMeasure(base, measureForFont);
    runOverlayMeasure({ ...base, referenceFont: { font: '64px A', scale: 0.25 } }, measureForFont);
    runOverlayMeasure({ ...base, lang: 'sr-rs' }, measureForFont);
    expect(argumentCounts).toEqual([1, 1, 2]);
  });

  it('measures every fragment of a wrapped piece in the language it is painted with', async () => {
    const { canvas, draws, measures } = recordingCanvas();
    // The piece contains text no named family draws, so it is untagged as a
    // whole; its fragments must not regain the language when re-measured.
    await renderDocumentToCanvas(documentOf([
      run('гдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдегдеж', { lang: 'sr-rs' }),
    ]), canvas, 0, { dpr: 1, width: 200 });
    expect(draws.length).toBeGreaterThan(1);
    expect(new Set(draws.map(draw => draw.lang))).toEqual(new Set(['inherit']));
    expect(measures.filter(measure => measure.text.includes('г')).every(measure => measure.lang === 'inherit')).toBe(true);
  });

  it('resolves fragments of text without a language for their own text, as before languages', async () => {
    const keys = async (extra: Record<string, unknown>) => {
      const { canvas, draws } = recordingCanvas();
      const stringify = JSON.stringify;
      let pieceFaces = 0;
      const spy = vi.spyOn(JSON, 'stringify').mockImplementation((...args: Parameters<typeof JSON.stringify>) => {
        const out = stringify(...args);
        if (out?.includes('"faceText"')) pieceFaces += 1;
        return out;
      });
      try {
        await renderDocumentToCanvas(documentOf([
          run('где'.repeat(90), extra),
        ]), canvas, 0, { dpr: 1, width: 200 });
      } finally {
        spy.mockRestore();
      }
      expect(draws.length).toBeGreaterThan(1);
      return pieceFaces;
    };
    // Only a piece that retains a route language resolves its fragments for
    // the whole piece; untagged text has no such request or key.
    expect(await keys({})).toBe(0);
    expect(await keys({ lang: 'x-none' })).toBe(0);
    expect(await keys({ lang: 'sr-rs' })).toBeGreaterThan(0);
  });

  it('keeps the measured language on text drawn inside a save/restore pair', async () => {
    const { canvas, ctx, draws } = recordingCanvas();
    // Chrome resets the active state's lang on save(); restore() brings back
    // the saved one (core saveCanvasState).
    const stack: string[] = [];
    ctx.save = function (this: { lang: string }) { stack.push(this.lang); this.lang = 'inherit'; };
    ctx.restore = function (this: { lang: string }) { this.lang = stack.pop() ?? this.lang; };
    await renderDocumentToCanvas(documentOf([
      run('где', { lang: 'sr-rs', charScale: 150 }),
    ]), canvas, 0, { dpr: 1, width: 600 });
    // Scaled glyphs are drawn one by one, each inside its own save/restore.
    expect(draws.map(draw => [draw.text, draw.lang])).toEqual([['г', 'sr-rs'], ['д', 'sr-rs'], ['е', 'sr-rs']]);
    expect(ctx.lang).toBe('inherit');
  });
  it('plans reference-em advances in a caller context\'s ambient language', async () => {
    // A caller canvas set to ja-jp whose double grid-fits small sizes only in
    // that language (HTML canvas text styles: lang is caller state).
    const planned = async (extra: Record<string, unknown>) => {
      const { canvas, ctx } = recordingCanvas();
      const target = ctx as unknown as Record<PropertyKey, unknown>;
      let lang = 'ja-jp';
      const accesses: string[] = [];
      const measuredFonts: string[] = [];
      Object.defineProperty(target, 'lang', {
        get: () => { accesses.push('get'); return lang; },
        set: (value: string) => { accesses.push('set'); lang = value; },
      });
      // The double's own recording of drawn languages is not an access.
      target.fillText = () => {};
      target.measureText = (s: string) => {
        const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(ctx.font)?.[1] ?? String(FONT_PX));
        if (s === 'ab') measuredFonts.push(ctx.font);
        const half = lang === 'ja-jp' && p < 64 ? Math.floor(p / 2 + 0.5) : p / 2;
        return {
          width: [...s].length * half,
          fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
          actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
        } as TextMetrics;
      };
      const proxy = new Proxy(target, {
        has(object, key) {
          if (key === 'lang') accesses.push('has');
          return Reflect.has(object, key);
        },
      });
      (canvas as unknown as { getContext: () => unknown }).getContext = () => proxy;
      // 8.25pt = 11px: grid-fitted in the ambient ja-jp state.
      await renderDocumentToCanvas(documentOf([run('ab', { fontSize: 8.25, italic: false, ...extra })]),
        canvas, 0, { dpr: 1, width: 600 });
      expect(lang).toBe('ja-jp');
      return { accesses: accesses.length, measuredFonts };
    };
    const untagged = await planned({});
    // The reference em (core reference-advances.ts) is chosen, as before
    // languages, with no access to the caller's language.
    expect(untagged.measuredFonts.length).toBeGreaterThan(0);
    expect(untagged.measuredFonts.every(font => font.includes('256px'))).toBe(true);
    expect(untagged.accesses).toBe(0);
    // A run language does not change the per-font decision.
    const tagged = await planned({ lang: 'sr-rs' });
    expect(tagged.measuredFonts.length).toBeGreaterThan(0);
    expect(tagged.measuredFonts.every(font => font.includes('256px'))).toBe(true);
  });

  it('paints untagged text with plain save() and no Canvas language access', async () => {
    const paintAccesses = async (extra: Record<string, unknown>) => {
      const { canvas, ctx } = recordingCanvas();
      const events: string[] = [];
      const target = ctx as unknown as Record<PropertyKey, unknown>;
      target.fillText = () => { events.push('fill'); };
      target.save = () => { events.push('save'); };
      const proxy = new Proxy(target, {
        has(object, key) {
          if (key === 'lang') events.push('lang');
          return Reflect.has(object, key);
        },
        get(object, key) {
          if (key === 'lang') events.push('lang');
          return Reflect.get(object, key);
        },
        set(object, key, value) {
          if (key === 'lang') events.push('lang');
          return Reflect.set(object, key, value);
        },
      });
      (canvas as unknown as { getContext: () => unknown }).getContext = () => proxy;
      // Scaled glyphs are drawn one by one, each inside its own save().
      await renderDocumentToCanvas(documentOf([
        run('где', { charScale: 150, ...extra }),
      ]), canvas, 0, { dpr: 1, width: 600 });
      const painted = events.slice(events.indexOf('fill') === -1 ? events.length : events.lastIndexOf('save', events.indexOf('fill')));
      expect(painted.filter(event => event === 'fill')).toHaveLength(3);
      return painted.filter(event => event === 'lang').length;
    };
    expect(await paintAccesses({})).toBe(0);
    expect(await paintAccesses({ lang: 'x-none' })).toBe(0);
    // The tagged control: the route language is selected and kept per save.
    expect(await paintAccesses({ lang: 'sr-rs' })).toBeGreaterThan(0);
  });

  it('does not merge AutoFit intrinsic pieces painted in different language states', () => {
    const context: ParagraphLayoutContext = {
      lineGrid: { active: false, pitchPt: null },
      characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
      rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
      physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0,
      lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0, baseRtl: false,
      isJustified: false, stretchLastLine: false, tabStops: [], hasRuby: false, hasEastAsianText: false,
      kinsoku: { enabled: true, lineStartForbidden: new Set(), lineEndForbidden: new Set() }, defaultTabPt: 36,
    };
    const maxContent = (runs: DocxTextRun[]) => {
      const { ctx } = recordingCanvas();
      const document = documentOf(runs);
      return measureParagraphIntrinsicWidths(
        document.body[0] as unknown as Parameters<typeof measureParagraphIntrinsicWidths>[0], context, 1000,
        { context: ctx as unknown as CanvasRenderingContext2D, fontFamilyClasses: {} }, {
          pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
          documentHasEastAsianText: false, compat: compatProfile({ compatibilityMode: 15 }),
          layoutServices: createLayoutServices(document, { measureContext: ctx as unknown as CanvasRenderingContext2D }),
        },
      ).maxWidthPt;
    };
    const serbian = 0.4 * FONT_PX;
    const other = 0.5 * FONT_PX;
    // One language: one merged string, as before.
    expect(maxContent([run('гдегде', { lang: 'sr-rs' }), run('гдегде', { lang: 'sr-rs' })])).toBeCloseTo(12 * serbian, 6);
    // Serbian then Russian: each piece is measured in the language it paints in.
    expect(maxContent([run('гдегде', { lang: 'sr-rs' }), run('гдегде', { lang: 'ru-ru' })]))
      .toBeCloseTo(6 * serbian + 6 * other, 6);
    // Accepted then withheld (text no named family draws) in one language.
    expect(maxContent([run('гдегде', { lang: 'sr-rs', bold: true }), run('гдеж', { lang: 'sr-rs' })]))
      .toBeCloseTo(6 * serbian + 4 * other, 6);
    // Tagged-but-withheld next to untagged text is one state: still merged.
    expect(maxContent([run('гдеж', { lang: 'sr-rs' }), run('гдеж')])).toBeCloseTo(8 * other, 6);
    // A ligature across a language seam: 'ж' (highAnsi, drawn only by a
    // fallback) and 'f'/'i' (ascii) are separate slot spans. Different
    // authored languages are separate sequences, so 'f' and 'i' are shaped
    // apart, each in its own admitted language, and never form 'fi'.
    expect(maxContent([run('жf', { lang: 'sr-rs' }), run('iж', { lang: 'ru-ru' })]))
      .toBeCloseTo(other + serbian + other + other, 6);
    // One language: one sequence, one 'fi' span with its ligature.
    expect(maxContent([run('жf', { lang: 'sr-rs' }), run('iж', { lang: 'sr-rs' })]))
      .toBeCloseTo(other + 1.5 * serbian + other, 6);
    // Both languages withheld (no named family draws the route): one applied
    // state, so one piece with its ligature, as paint draws it.
    const fallback = { fontFamily: 'Fallback Face' };
    expect(maxContent([run('f', { lang: 'sr-rs', ...fallback }), run('i', { lang: 'ru-ru', ...fallback })]))
      .toBeCloseTo(1.5 * other, 6);
    expect(maxContent([run('f', { lang: 'sr-rs', ...fallback }), run('i', { lang: 'sr-rs', ...fallback })]))
      .toBeCloseTo(1.5 * other, 6);
  });

  it('declines a kashida whose elongated text the route language was not admitted for', async () => {
    const beh = '\u0628';
    const paragraphOf = (extra: Record<string, unknown>) => {
      const document = documentOf([run(`${beh.repeat(4)} ${beh.repeat(4)} ${'w'.repeat(28)}`, { italic: false, ...extra })]);
      (document.body[0] as DocParagraph).alignment = 'lowKashida' as DocParagraph['alignment'];
      (document.section as SectionProps).pageWidth = 30 * 0.5 * FONT_PX;
      return document;
    };
    const tatweels = async (extra: Record<string, unknown>) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(paragraphOf(extra), canvas, 0, { dpr: 1, width: 30 * 0.5 * FONT_PX });
      return draws.filter(draw => draw.text.includes('\u0640')).map(draw => draw.lang);
    };
    // Untagged text is elongated as before.
    expect((await tatweels({})).length).toBeGreaterThan(0);
    // The language was admitted for the authored text. Named families of this
    // route do not draw U+0640, so the elongation is declined rather than
    // drawn by a fallback face in that language.
    expect(await tatweels({ lang: 'ar-sa' })).toEqual([]);
    // Where they draw it, the elongated text keeps the piece's language.
    const kept = await tatweels({ lang: 'ar-sa', fontFamily: 'Kashida Face' });
    expect(kept.length).toBeGreaterThan(0);
    expect(new Set(kept)).toEqual(new Set(['ar-sa']));
  });

  it('draws a ruby guide without a language over a tagged base', async () => {
    const { canvas, draws } = recordingCanvas();
    await renderDocumentToCanvas(documentOf([run('ab', {
      lang: 'sr-rs',
      ruby: { text: 'гд', fontSizePt: FONT_PX / 2 },
    })]), canvas, 0, { dpr: 1, width: 600 });
    expect(draws.filter(draw => draw.text === 'ab').map(draw => draw.lang)).toEqual(['sr-rs']);
    expect([...new Set(draws.filter(draw => /[гд]/u.test(draw.text)).map(draw => draw.lang))]).toEqual(['inherit']);
  });

  it('measures and draws a ruby guide whole in the language of its first run', async () => {
    const guideRun = (text: string, extra: Record<string, unknown> = {}) => ({
      text, fontFamily: null, fontSizePt: FONT_PX / 2, bold: false, italic: true, color: null, ...extra,
    });
    // hpsRaise absent: the line reserve is taken from the guide's own ink.
    const absent = { status: 'absent', raw: null, value: null };
    for (const raise of [absent, { status: 'valid', raw: '20', value: 10 }]) {
      const { canvas, draws, measures } = recordingCanvas();
      await renderDocumentToCanvas(documentOf([run('ab', {
        lang: 'ru-ru',
        ruby: { text: 'гдлп', fontSizePt: FONT_PX / 2 },
        __typographyAcquisition: { ruby: {
          align: absent, baseFontSizePt: absent, raisePt: raise, language: absent,
          guideRuns: [guideRun(''), guideRun('гд', { lang: 'sr-rs' }), guideRun('лп', { lang: 'mk-mk' })],
        } },
      })]), canvas, 0, { dpr: 1, width: 600 });
      const languagesOf = (records: Array<{ text: string; lang: string }>, letters: RegExp) =>
        [...new Set(records.filter(record => letters.test(record.text)).map(record => record.lang))];
      for (const records of [draws, measures]) {
        expect(languagesOf(records, /[гдлп]/u)).toEqual(['sr-rs']);
        expect(languagesOf(records, /^ab$/u)).toEqual(['ru-ru']);
      }
      // One language, one face: shaped as one string across the run boundary.
      expect(measures.map(measure => measure.text)).toContain('гдлп');
    }
  });

  it('proves a vertical guide\'s language for the presentation forms it paints', async () => {
    const absent = { status: 'absent', raw: null, value: null };
    const guideLanguages = async (text: string) => {
      const { canvas, draws } = recordingCanvas();
      await renderDocumentToCanvas(documentOf([run('ab', {
        ruby: { text, fontSizePt: FONT_PX / 2 },
        __typographyAcquisition: { ruby: {
          align: { status: 'valid', raw: 'rightVertical', value: 'rightVertical' },
          baseFontSizePt: absent, raisePt: absent, language: absent,
          guideRuns: [{ text, fontFamily: null, fontSizePt: FONT_PX / 2, bold: false, italic: true, color: null,
            langEastAsia: 'ja-jp' }],
        } },
      })]), canvas, 0, { dpr: 1, width: 600 });
      return draws.filter(draw => draw.text !== 'ab').map(draw => [draw.text, draw.lang]);
    };
    expect(await guideLanguages('か')).toEqual([['か', 'ja-jp']]);
    // No named family draws U+FE41, the vertical form of U+300C.
    expect(await guideLanguages('\u300c')).toEqual([['\ufe41', 'inherit']]);
  });

  it('keys a vertical guide apart from the same horizontal text', () => {
    const vertical = createTextLayoutService({
      fonts: createFontResolver([{ requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' }]),
      measurer: { fingerprint: 'vertical-guide', namedFamiliesDraw: ({ text }) => !text.includes('\ufe41'),
        measure: () => ({ advancePt: 5, ascentPt: 8, descentPt: 2 }) },
    });
    const guide = { text: '\u300c', fontSizePt: 10, fonts: { eastAsia: 'Face' }, canvasEastAsiaLanguage: 'ja-jp',
      clusterGeometry: false as const };
    expect(vertical.shape(guide).spans[0]!.fontRoute.lang).toBe('ja-jp');
    expect(vertical.shape({ ...guide, verticalForms: true }).spans[0]!.fontRoute.lang).toBeUndefined();
  });

  it('draws a numbered note reference in the language of its own run', async () => {
    const { canvas, draws } = recordingCanvas();
    const document = documentOf([
      run('гг', { lang: 'ru-ru' }),
      run('1', { lang: 'sr-rs', vertAlign: 'super', noteRef: { kind: 'footnote', id: '1' } }),
      run('пп', { lang: 'ru-ru' }),
    ]);
    (document as unknown as { footnotes: unknown }).footnotes = [{ id: '1', text: 'n', content: [] }];
    (document as unknown as { __noteLayoutSettings: unknown }).__noteLayoutSettings = { footnoteNumberFormat: 'russianLower' };
    await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 600 });
    expect(draws.slice(0, 3).map(draw => [draw.text, draw.lang]))
      .toEqual([['гг', 'ru-ru'], ['а', 'sr-rs'], ['пп', 'ru-ru']]);
  });
  it('probes punctuation compression and width balance in the acquired language state', async () => {
    const settings = { characterSpacingControl: 'compressPunctuation', balanceSingleByteDoubleByteWidth: true };
    const rendered = async (runs: DocxTextRun[]) => {
      const { canvas, measures, draws } = recordingCanvas();
      const document = documentOf(runs);
      (document as unknown as { settings: unknown }).settings = settings;
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 600 });
      return { measures, draws };
    };
    // The piece is withheld as a whole ('〓'): its punctuation, which a named
    // family does draw, is not probed in the language on its own.
    const withheld = await rendered([run('漢、〓', { langEastAsia: 'ja-jp' })]);
    expect(withheld.measures.filter(measure => measure.lang !== 'inherit')).toEqual([]);
    expect(new Set(withheld.draws.map(draw => draw.lang))).toEqual(new Set(['inherit']));
    // An admitted piece probes it in the piece's language.
    const admitted = await rendered([run('漢、漢', { langEastAsia: 'ja-jp' })]);
    expect(new Set(admitted.measures.filter(measure => measure.text === '、').map(measure => measure.lang)))
      .toEqual(new Set(['ja-jp']));
    // Width balance: the half ideographic cell of a space sequence is probed
    // in the run's own East Asian language, whatever an earlier run cached.
    const gap = (draws: Array<{ text: string; x: number }>, from: string, to: string) =>
      draws.find(draw => draw.text.startsWith(to))!.x - draws.find(draw => draw.text.startsWith(from))!.x;
    const alone = await rendered([run('c  d', { langEastAsia: 'ru-ru' })]);
    const after = await rendered([run('a  b ', { langEastAsia: 'sr-rs' }), run('c  d', { langEastAsia: 'ru-ru' })]);
    expect(gap(after.draws, 'a', 'b')).not.toBeCloseTo(gap(alone.draws, 'c', 'd'), 6);
    expect(gap(after.draws, 'c', 'd')).toBeCloseTo(gap(alone.draws, 'c', 'd'), 6);
    // An automatic w:eastAsia keeps its regional tag but shapes untagged:
    // its half cell is not the explicitly tagged run's, in either order.
    const automatic = { langEastAsia: 'sr-rs', langEastAsiaAutomatic: true } as Partial<DocxTextRun>;
    const explicit = { langEastAsia: 'sr-rs' } as Partial<DocxTextRun>;
    const automaticAlone = gap((await rendered([run('c  d', automatic)])).draws, 'c', 'd');
    const explicitAlone = gap((await rendered([run('a  b', explicit)])).draws, 'a', 'b');
    expect(automaticAlone).not.toBeCloseTo(explicitAlone, 6);
    const explicitFirst = await rendered([run('a  b ', explicit), run('c  d', automatic)]);
    expect(gap(explicitFirst.draws, 'a', 'b')).toBeCloseTo(explicitAlone, 6);
    expect(gap(explicitFirst.draws, 'c', 'd')).toBeCloseTo(automaticAlone, 6);
    const automaticFirst = await rendered([run('c  d ', automatic), run('a  b', explicit)]);
    expect(gap(automaticFirst.draws, 'c', 'd')).toBeCloseTo(automaticAlone, 6);
    expect(gap(automaticFirst.draws, 'a', 'b')).toBeCloseTo(explicitAlone, 6);
    // A seam before the spaces: they take the cell of their own range, not
    // that of the segment's first character (whose Latin glyph shapes alike).
    const serbianAlone = await rendered([run('c  d', { langEastAsia: 'sr-rs' })]);
    const russianSpaces = await rendered([run('c', { langEastAsia: 'sr-rs' }), run('  d', { langEastAsia: 'ru-ru' })]);
    expect(gap(russianSpaces.draws, 'c', 'd')).toBeCloseTo(gap(alone.draws, 'c', 'd'), 6);
    const serbianSpaces = await rendered([run('c', { langEastAsia: 'ru-ru' }), run('  d', { langEastAsia: 'sr-rs' })]);
    expect(gap(serbianSpaces.draws, 'c', 'd')).toBeCloseTo(gap(serbianAlone.draws, 'c', 'd'), 6);
    // A seam between the spaces: the first space's range supplies the
    // target half cell, but each space replaces its own natural advance
    // (Serbian spaces are narrower), as a colour seam between the same runs
    // makes each space do in its own segment.
    const fixedCell = { langEastAsia: 'ru-ru' };
    const position = (draws: Array<{ text: string; x: number }>, text: string) =>
      draws.find(draw => draw.text.startsWith(text))!.x;
    const seamed = await rendered([run('c ', { ...fixedCell, lang: 'sr-rs' }), run(' d', { ...fixedCell, lang: 'ru-ru' })]);
    const coloured = await rendered([run('c ', { ...fixedCell, lang: 'sr-rs' }),
      run(' d', { ...fixedCell, lang: 'ru-ru', color: '#ff0000' })]);
    expect(position(seamed.draws, 'd')).toBeCloseTo(position(coloured.draws, 'd'), 6);
    // 'c' (8) and two half cells (5 each).
    expect(position(coloured.draws, 'd')).toBeCloseTo(18, 6);
  });

  it('measures a kinsoku-retracted suffix\'s balanced spaces at the suffix\'s own ranges', async () => {
    // Width balance on a fixed Russian East Asian axis, a Serbian-to-Russian
    // seam between the two trailing spaces of 'a b␣␣', and '）', which may
    // not begin a line after spaces and cannot hang: the production
    // cross-run retraction moves the word 'b␣␣' down with it (both fit a
    // line, WORD_KINSOKU_TABLES). Each space replaces its own range's
    // natural advance, read at the suffix's offset in the run context.
    const fixedCell = { langEastAsia: 'ru-ru', fontSize: 10 };
    const tails = async (forbidden: DocxTextRun) => {
      kinsokuTails.tails.length = 0;
      const { canvas } = recordingCanvas();
      const document = documentOf([run('a b ', { ...fixedCell, lang: 'sr-rs' }), run(' ', { ...fixedCell, lang: 'ru-ru' }), forbidden]);
      document.section.pageWidth = 20;
      (document.body[0] as unknown as { overflowPunct: boolean }).overflowPunct = false;
      (document as unknown as { settings: unknown }).settings = { balanceSingleByteDoubleByteWidth: true };
      await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 12 });
      return kinsokuTails.tails.map(({ text, measuredWidth }) => [text, measuredWidth]);
    };
    // 'b' (Serbian, 4) and two half cells (2.5 each).
    expect(await tails(run('\uff09\u6f22', { ...fixedCell, color: '#ff0000' }))).toEqual([['b  ', 9]]);
    expect(await tails(run('\uff09\u6f22', fixedCell))).toEqual([['b  ', 9]]);
  });
});
