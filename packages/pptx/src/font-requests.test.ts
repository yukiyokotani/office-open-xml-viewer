import { describe, expect, it } from 'vitest';
import { fontSubstituteScriptClusterClass } from '@silurus/ooxml-core';
import { FONT_SUBSTITUTE_SCRIPTS, fontFamilyKey, normalizeFontDemand } from '@silurus/ooxml-core/internal/font-sources';
import { pptxFontDemand } from './font-source-load';
import {
  PptxFontPreloadAccumulator,
  mayProveSubstituteScript,
  pptxSlideCjkFallback,
  pptxSlideFaceFamilies,
} from './font-requests';
import type { Presentation, Slide } from './types';

// DrawingML a:cs is an independently authored font slot (ECMA-376
// §21.1.2.3.1), already consumed by run segmentation. Loading must preserve
// its resolved face just as it preserves a:latin, a:ea and a:sym.
describe('PPTX complex-script slot loading', () => {
  const textBody = {
    defaultBold: true, defaultItalic: true,
    paragraphs: [{ bullet: { type: 'none' },
      runs: [{ type: 'text', text: 'שלום', lang: 'he-IL',
        fontFamily: 'Arial', fontFamilyCs: 'Calibri' }],
    }],
  };

  it.each(['shape', 'table'] as const)('retains authored CS faces in %s preload names', (kind) => {
    const slide = { elements: [kind === 'shape'
      ? { type: 'shape', textBody }
      : { type: 'table', rows: [{ cells: [{ textBody }] }] },
    ] } as unknown as Slide;
    const accumulator = new PptxFontPreloadAccumulator(null, null);
    accumulator.addSlide(slide);
    expect(accumulator.names()).toContain('Calibri');
    expect(pptxSlideFaceFamilies(slide, null, null)).toContain('Calibri');
  });
});

describe('PPTX slide face families', () => {
  it('does not pin a theme font when no run or inherited style names a face', () => {
    const slide = {
      elements: [{ type: 'shape', textBody: { paragraphs: [{
        defFontFamily: null, bullet: { type: 'none' },
        runs: [{ type: 'text', text: 'unstyled', fontFamily: null }],
      }] } }],
    } as unknown as Slide;
    expect(pptxSlideFaceFamilies(slide, 'Calibri Light', 'Calibri')).toEqual([]);
  });

  it('resolves theme, paragraph, and run style for every authored face', () => {
    const slide = {
      elements: [{ type: 'shape', textBody: {
        defaultBold: false, defaultItalic: false,
        paragraphs: [{
          defFontFamily: '+mn-lt', defBold: false, defItalic: false,
          bullet: { type: 'none' },
          runs: [
            { type: 'text', text: 'regular', fontFamily: null, bold: null, italic: null },
            { type: 'text', text: 'bold', fontFamily: null, bold: true, italic: null },
            { type: 'text', text: 'other', fontFamily: 'Arial', bold: true, italic: true },
          ],
        }],
      } }],
    } as unknown as Slide;
    // Every authored face is probed (no family-name gate), so line metrics
    // are measured only for faces proven present.
    expect(pptxSlideFaceFamilies(slide, 'Cambria', 'Calibri')).toEqual(['Calibri', 'Arial']);
  });

  it('requests the face actually used by character and auto-number markers', () => {
    const slide = {
      elements: [{ type: 'shape', textBody: { paragraphs: [
        { defBold: true, defItalic: true, bullet: { type: 'char', char: '•', fontFamily: 'Calibri' }, runs: [] },
        { defBold: true, defItalic: true, bullet: { type: 'autoNum', numType: 'arabicPeriod', fontFamily: null },
          runs: [{ type: 'text', text: 'Item', fontFamily: 'Calibri', bold: true, italic: true }] },
      ] } }],
    } as unknown as Slide;
    expect(pptxSlideFaceFamilies(slide, null, 'Calibri')).toEqual(['Calibri']);
  });
});

describe('PPTX slide face families of repeated faces', () => {
  const runs = (...families: string[]): Slide => ({ elements: [{ type: 'shape', textBody: { paragraphs: [{
    bullet: { type: 'none' }, runs: families.map((fontFamily) => ({ type: 'text', text: 'x', fontFamily })),
  }] } }] }) as unknown as Slide;

  it('keeps the spelling of the last run that names a face, however often a tuple repeats', () => {
    expect(pptxSlideFaceFamilies(runs('Arial', 'arial', 'Arial'), null, null)).toEqual(['Arial']);
    expect(pptxSlideFaceFamilies(runs('Arial', 'Arial', 'arial'), null, null)).toEqual(['arial']);
  });

  it('keeps every face whose name reads like a composite key', () => {
    // A typeface is any string (ST_TextTypeface); every face is its own entry.
    const names = ['presence:X:400:normal', 'X:400:normal:400:normal', 'presence:presence:X'];
    expect(pptxSlideFaceFamilies(runs(...names), null, null)).toEqual(names);
    const accumulator = new PptxFontPreloadAccumulator(null, null, undefined, undefined, undefined, undefined, true);
    accumulator.addSlide(runs(...names));
    expect(accumulator.names().slice(0, accumulator.demandFacts()!.familyCount)).toEqual(names);
  });

  it('names each face once and no CSS generic family', () => {
    expect(pptxSlideFaceFamilies(runs('Arial', 'Calibri', 'Arial', 'serif', '+mn-lt'), null, 'Calibri'))
      .toEqual(['Arial', 'Calibri']);
  });
});

describe('PPTX font-source demand of case-variant spellings', () => {
  // Faces named only by end-of-paragraph properties, so the demand path (not
  // the run-family path) contributes them.
  const endMarks = (...marks: { fontFamily: string; bold: boolean }[]): Slide => ({ elements: [{
    type: 'shape', textBody: { paragraphs: marks.map((endRunProperties) => ({
      bullet: { type: 'none' }, runs: [], endRunProperties,
    })) },
  }] }) as unknown as Slide;
  const demand = (slide: Slide) => {
    const accumulator = new PptxFontPreloadAccumulator(null, null, undefined, undefined, undefined, undefined, true);
    accumulator.addSlide(slide);
    const names = accumulator.names();
    const facts = accumulator.demandFacts()!;
    return { names, facts, families: names.slice(0, facts.familyCount) };
  };
  const keys = (families: readonly (string | null)[]) => [...new Set(families.map((family) => fontFamilyKey(family!)))];

  it('demands each face once, by the spelling of its family-presence probe', () => {
    // Regular and bold marks name one face; the presence probe keeps the
    // last spelling, and so does the demand.
    const slide = endMarks({ fontFamily: 'Calibri Light', bold: false }, { fontFamily: 'CALIBRI LIGHT', bold: true });
    expect(pptxSlideFaceFamilies(slide, null, null)).toEqual(['CALIBRI LIGHT']);
    const { names, facts, families } = demand(slide);
    expect(families).toEqual(['CALIBRI LIGHT']);
    const session = normalizeFontDemand(pptxFontDemand(names, facts, 'all', new Map()));
    expect(session.names.map((name) => name.name)).toEqual(['CALIBRI LIGHT']);
  });

  it('demands the same faces as the presence probe, one spelling each', () => {
    // The demand keeps one spelling per face, so its mandatory projection
    // never grows, and names the same faces the presence probe names.
    const slide = endMarks({ fontFamily: 'Arial', bold: false }, { fontFamily: 'ARIAL', bold: true });
    const probed = pptxSlideFaceFamilies(slide, null, null);
    expect(probed).toEqual(['ARIAL']);
    const { families } = demand(slide);
    expect(families).toEqual(['ARIAL']);
    expect(keys(families)).toEqual(keys(probed));
    // A face a run already names in another case adds no second spelling.
    const named = endMarks({ fontFamily: 'TAHOMA', bold: false });
    (named.elements[0] as unknown as { textBody: { paragraphs: { runs: unknown[] }[] } })
      .textBody.paragraphs[0].runs.push({ type: 'text', text: 'x', fontFamily: 'Tahoma' });
    expect(demand(named).families).toEqual(['Tahoma']);
  });
});

describe('scoped-substitute script prefilter', () => {
  it('admits every character that can prove a script', () => {
    // A text proves a script only by a cluster whose base is a proof
    // character (core fontSubstituteScriptScope): none may be filtered out.
    const missed: string[] = [];
    for (const script of FONT_SUBSTITUTE_SCRIPTS) {
      for (let cp = 0; cp <= 0x10ffff; cp += 1) {
        if (cp >= 0xd800 && cp <= 0xdfff) continue;
        const character = String.fromCodePoint(cp);
        if (!mayProveSubstituteScript(character) && fontSubstituteScriptClusterClass(script, character) === 'proof') {
          missed.push(`${script} U+${cp.toString(16)}`);
        }
      }
    }
    expect(missed).toEqual([]);
    expect(mayProveSubstituteScript('Latin 123, 漢字')).toBe(false);
    expect(mayProveSubstituteScript('')).toBe(false);
    expect(mayProveSubstituteScript('abc ع')).toBe(true);
  });

  it('proves the same scripts as without the prefilter', () => {
    const facts = (text: string, bullet: unknown = { type: 'none' }) => {
      const accumulator = new PptxFontPreloadAccumulator(null, null, undefined, undefined, undefined, undefined, true);
      accumulator.addSlide({ elements: [{ type: 'shape', textBody: { paragraphs: [{ bullet,
        runs: [{ type: 'text', text, fontFamily: 'Sakkal Majalla', fontFamilyCs: 'Arial,sans-serif' }] }] } }] } as unknown as Slide);
      return accumulator.demandFacts()?.substituteScripts;
    };
    expect(facts('Latin')).toEqual({});
    expect(facts('')).toEqual({});
    // Digits and the Arabic comma belong to the script but never prove it.
    expect(facts('\u0661\u0662\u060c')).toEqual({});
    expect(facts('abc \u0639')).toEqual({ 'sakkal majalla': ['arabic'], arial: ['arabic'] });
    expect(facts('x', { type: 'char', char: '\u0639', fontFamily: 'Tahoma' })).toEqual({ tahoma: ['arabic'] });
    expect(facts('x', { type: 'autoNum', numType: 'arabicPeriod', fontFamily: 'Tahoma' })).toEqual({});
    expect(facts('x', { type: 'autoNum', numType: 'arabic1Minus', fontFamily: 'Tahoma' })).toEqual({ tahoma: ['arabic'] });
  });

  it('requests a face for the script of the list numbers', () => {
    const names = (numType: string) => {
      const accumulator = new PptxFontPreloadAccumulator('Arial', 'Arial');
      accumulator.addSlide({ elements: [{ type: 'shape', textBody: { paragraphs: [{ bullet: { type: 'autoNum', numType },
        runs: [{ type: 'text', text: 'Latin', fontFamily: 'Arial' }] }] } }] } as unknown as Slide);
      return accumulator.names();
    };
    const latin = names('arabicPeriod');
    expect(names('thaiNumPeriod')).toEqual([...latin, 'Noto Sans Thai']);
    expect(names('hebrew2Minus').length).toBeGreaterThan(latin.length);
  });
});

describe('PPTX font request names', () => {
  it('includes slide-local paragraph and run families, not only the first theme fonts', () => {
    const slide = {
      index: 0,
      slideNumber: 1,
      background: null,
      elements: [{
        type: 'shape',
        textBody: {
          paragraphs: [{
            defFontFamily: 'Franklin Gothic Medium',
            runs: [{
              type: 'text',
              text: 'Title',
              fontFamily: null,
              fontFamilyEa: 'Yu Gothic',
              fontFamilySym: null,
            }],
          }],
        },
      }],
    } as unknown as Slide;
    const accumulator = new PptxFontPreloadAccumulator('Aptos Display', 'Aptos');
    accumulator.addSlide(slide);

    expect(accumulator.names()).toEqual(expect.arrayContaining([
      'Aptos Display',
      'Aptos',
      'Franklin Gothic Medium',
      'Yu Gothic',
    ]));
  });
});

describe('PptxFontPreloadAccumulator', () => {
  it('preserves full-presentation shape, table, and chart text semantics incrementally', () => {
    const slide = {
      index: 0,
      slideNumber: 1,
      background: null,
      elements: [
        { type: 'shape', textBody: { paragraphs: [{ runs: [{ type: 'text', text: '日本語' }] }] } },
        { type: 'table', rows: [{ cells: [{ textBody: { paragraphs: [{ runs: [{ type: 'text', text: 'العربية' }] }] } }] }] },
        {
          type: 'chart',
          chart: {
            title: 'Заголовок',
            categories: ['หมวด'],
            series: [{ name: 'סדרה' }],
          },
        },
      ],
    } as unknown as Slide;
    const pres: Presentation = {
      slideWidth: 1,
      slideHeight: 1,
      slides: [slide],
      defaultTextColor: null,
      majorFont: 'Yu Gothic',
      minorFont: 'Aptos',
    };
    const incremental = new PptxFontPreloadAccumulator(pres.majorFont, pres.minorFont);
    incremental.addSlide(slide);
    expect(incremental.names()).toEqual([
      'Yu Gothic', 'Aptos',
      'Noto Sans JP', 'Noto Serif JP',
      'Noto Sans', 'Noto Serif',
      'Noto Naskh Arabic', 'Noto Sans Arabic',
      'Noto Sans Thai',
      'Noto Sans Hebrew', 'Noto Serif Hebrew',
    ]);
  });
});


it('preloads the CJK face a slot charset leads the paint stack with, for Kana too', () => {
  // ea charset -122 (0x86, GB2312) puts the SC chain first in the run's
  // stack, so SC paints this Kana-only run and must be fetched.
  const slide = { elements: [{ type: 'shape', textBody: { paragraphs: [{ runs: [{
    type: 'text', text: 'かな', fontFamilyEa: 'Example EA',
    characterChildAttributes: { ea: { typeface: 'Example EA', charset: '-122' } },
  }] }] } }] } as unknown as Slide;
  const fonts = new PptxFontPreloadAccumulator('Calibri', 'Calibri', undefined, undefined, 'jp');
  fonts.addSlide(slide);
  // JP follows, for a source that does not serve SC.
  expect(fonts.names()).toEqual(['Calibri', 'Example EA', 'Noto Sans SC', 'Noto Serif SC', 'Noto Sans JP', 'Noto Serif JP']);
});

it('keeps the union of stable per-slide preferences during progressive preflight', () => {
  const slideWith = (text: string) => ({ elements: [{ type: 'shape', textBody: {
    paragraphs: [{ runs: [{ type: 'text', text }] }],
  } }] } as Slide);
  const han = slideWith('漢字');
  const kana = slideWith('漢字かな');
  const korean = slideWith('漢字한글');
  const fonts = new PptxFontPreloadAccumulator('Calibri', 'Calibri', undefined, undefined, 'sc');
  fonts.addSlide(han);
  expect(fonts.names()).toContain('Noto Sans SC');
  const next = fonts.withSlide(kana);
  expect(next.names()).toContain('Noto Sans SC');
  expect(next.names()).toContain('Noto Sans JP');
  expect(fonts.names()).not.toContain('Noto Sans JP');
  expect(pptxSlideCjkFallback(han, 'Calibri', 'Calibri', 'sc')).toBe('sc');
  expect(pptxSlideCjkFallback(kana, 'Calibri', 'Calibri', 'sc')).toBe('jp');
  expect(pptxSlideCjkFallback(korean, 'Calibri', 'Calibri', 'sc')).toBe('kr');
});

it.each(['shape', 'table'])('preloads override defaults and %s equation preview fonts in both render modes', (type) => {
  const slide = {
    theme: { majorFont: 'Override Heading', minorFont: 'Override Body', defaultTextColor: null, hlinkColor: null },
    elements: [{ type, textBody: null, rows: [], mathFallback: { before: 0, after: 0,
      elements: [{ type: 'shape', textBody: { paragraphs: [{ bullet: { type: 'none' },
        runs: [{ type: 'text', text: 'Preview', fontFamily: 'Calibri', bold: true }] }] } }],
    } }],
  } as unknown as Slide;
  const accumulator = new PptxFontPreloadAccumulator('Parent Heading', 'Parent Body');
  accumulator.addSlide(slide);
  expect(accumulator.names()).toEqual(expect.arrayContaining(['Override Heading', 'Override Body', 'Calibri']));
  expect(pptxSlideFaceFamilies(slide, 'Parent Heading', 'Parent Body')).toEqual(['Calibri']);
});

it('preloads script fonts present only in an inline equation branch preview', () => {
  const slide = { elements: [{ type: 'shape', textBody: { paragraphs: [{ runs: [],
    mathFallbacks: [{ start: 0, end: 2, text: '漢字かな' }],
  }] } }] } as unknown as Slide;
  const fonts = new PptxFontPreloadAccumulator('Calibri', 'Calibri');
  fonts.addSlide(slide);
  expect(fonts.names()).toContain('Noto Sans JP');
});
