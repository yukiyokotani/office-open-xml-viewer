import { describe, expect, it } from 'vitest';
import type { TextRunData } from '@silurus/ooxml-core';
import { FontDemandScalarCollector, collectFontDemandScalars } from '@silurus/ooxml-core/internal/font-scalar-demand';
import { collectSlideFontDemand } from './font-preload-demand.js';
import { formatAutoNum } from '@silurus/ooxml-core/internal/drawingml-text';
import { PresentationPreflightBuilder, normalizePresentationPreflight } from './presentation-preflight.js';
import type { Slide } from './types';
import type { PresentationBootstrap } from './worker-protocol.js';

function slide(text: string, run: Partial<TextRunData> = {}): Slide {
  return { index: 0, slideNumber: 27, background: null, elements: [{ type: 'shape', textBody: {
    vert: 'horz', paragraphs: [{ bullet: { type: 'inherit' }, runs: [{ type: 'text', text, ...run }] }],
  } }] } as Slide;
}
function picture(imagePath: string, mimeType: string) {
  return { type: 'picture', imagePath, mimeType, x: 0, y: 0, width: 1, height: 1, rotation: 0, flipH: false, flipV: false, stroke: null };
}
const bootstrap = { slideCount: 2, slideWidth: 100, slideHeight: 100, defaultTextColor: null,
  majorFont: null, minorFont: null, hlinkColor: null, folHlinkColor: null, embeddedFonts: [],
  slides: [{ index: 0 }, { index: 1 }] } as PresentationBootstrap;

describe('complete conservative PPTX paint demand', () => {
  it('applies exactly the shared core scalar rules to its painted texts', () => {
    // One plain run paints its stored text (preparedPowerPointText is the
    // identity here), so the PPTX traversal must agree with the shared
    // collector on that text for every scalar rule and budget edge.
    const committed = new Set([0x41]);
    for (const text of ['AB漢', 'e\u0301', 'א', '\uf0a7', '\u0378', 'ABCDEFG', '']) {
      for (const budget of [1, 2, 12, 10000]) {
        expect(collectSlideFontDemand(slide(text), committed, budget), `${JSON.stringify(text)} @${budget}`)
          .toEqual(collectFontDemandScalars([text, text], { budget, committed }));
      }
    }
  });

  it('includes caps expansion, actual slide number, unchanged language text and measurement sentinels', () => {
    expect(collectSlideFontDemand(slide('§ß\\', { caps: 'all', lang: 'ja-JP' }), new Set(), 10000))
      .toEqual(expect.arrayContaining([0xa7, 0xdf, 0x53, 0x5c, 0x4d, 0x69, 0x20]));
    expect(collectSlideFontDemand(slide('stored', { fieldType: 'slidenum' }), new Set(), 10000))
      .toEqual(expect.arrayContaining([0x32, 0x37]));
  });

  it('demands the canonical closure of decomposable text instead of every subset', () => {
    // core canonical-closure.ts: the spelled, decomposed and composed forms.
    expect(collectSlideFontDemand(slide('e\u0301\u304c'), new Set(), 10000))
      .toEqual(expect.arrayContaining([0x65, 0x301, 0xe9, 0x304c, 0x304b, 0x3099]));
  });

  it('declines malformed or unknown text and generated or unmodelled paint paths', () => {
    for (const run of [{ text: '\ud800' }, { text: '\u0378' }, { text: '\uf0a7' }, { text: '\uf0a7', fontFamilySym: 'Segoe UI Symbol' }]) {
      expect(collectSlideFontDemand(slide(run.text, run), new Set(), 10000)).toBe('all');
    }
    for (const patch of [
      { parseError: 'broken' },
      { elements: [{ type: 'unknown' }] },
      { elements: [{ type: 'chart', chart: { chartType: 'regionMap', series: [] } }] },
      { elements: [picture('ppt/media/image1.pict', 'image/x-pict')] },
      { elements: [picture('ppt/media/image1.bin', 'application/octet-stream')] },
    ]) {
      expect(collectSlideFontDemand({ ...slide('A'), ...patch } as Slide, new Set(), 10000), JSON.stringify(patch)).toBe('all');
    }
    const body = (value: Slide) => (value.elements[0] as unknown as { textBody: Record<string, unknown> & { paragraphs: Array<Record<string, unknown>> } }).textBody;
    const unknownVert = slide('A');
    body(unknownVert).vert = 'diagonal';
    expect(collectSlideFontDemand(unknownVert, new Set(), 10000)).toBe('all');
  });

  it('demands what a failed equation paints: its MCE preview, stored fallback text or placeholder', () => {
    const body = (value: Slide) => (value.elements[0] as unknown as { textBody: Record<string, unknown> & { paragraphs: Array<Record<string, unknown>> } }).textBody;
    const equation = slide('A');
    body(equation).paragraphs[0].runs = [{ type: 'math', nodes: [], display: false, fallbackText: 'πr²\uF061' }];
    body(equation).paragraphs[0].mathFallbacks = [{ start: 0, end: 1, text: '∑α\uF062' }];
    const demand = collectSlideFontDemand(equation, new Set(), 10000);
    expect(demand).not.toBe('all');
    // Painted as spelled: private-use codes are demanded as themselves.
    expect(demand).toEqual(expect.arrayContaining([...'πr²∑α\uF061\uF062'].map((ch) => ch.codePointAt(0)!)));
  });

  it('demands nothing for text-free images and media posters', () => {
    const plain = collectSlideFontDemand(slide('A'), new Set(), 10000);
    for (const patch of [
      { elements: [...slide('A').elements, picture('ppt/media/image1.png', 'image/png'), picture('ppt/media/image2.svg', 'image/svg+xml'), picture('ppt/media/image3.JPG', 'image/jpeg')] },
      { elements: [...slide('A').elements, { type: 'media', posterPath: 'ppt/media/poster.png', posterMimeType: 'image/png', mediaPath: 'ppt/media/m.mp4', mimeType: 'video/mp4' }] },
      { elements: [...slide('A').elements, { type: 'media', posterPath: '', posterMimeType: '', mediaPath: 'ppt/media/m.mp3', mimeType: 'audio/mpeg' }] },
      { background: { fillType: 'image', imagePath: 'ppt/media/bg.gif', mimeType: 'image/gif' } },
      // Metafiles demand their text records' scalars when they play.
      { elements: [...slide('A').elements, picture('ppt/media/image1.emf', 'image/emf'), picture('ppt/media/image1.wmf', 'application/octet-stream')] },
      { background: { fillType: 'image', imagePath: 'ppt/media/bg.emf', mimeType: 'image/emf' } },
      { elements: [...slide('A').elements, { type: 'media', posterPath: 'ppt/media/poster.wmf', posterMimeType: 'image/wmf', mediaPath: 'ppt/media/m.mp4', mimeType: 'video/mp4' }] },
    ]) {
      expect(collectSlideFontDemand({ ...slide('A'), ...patch } as Slide, new Set(), 10000), JSON.stringify(patch)).toEqual(plain);
    }
    const marker = slide('A');
    (marker.elements[0] as unknown as { textBody: { paragraphs: Array<{ bullet: unknown }> } }).textBody.paragraphs[0].bullet =
      { type: 'blip', imagePath: 'ppt/media/image3.png', mimeType: 'image/png' };
    expect(collectSlideFontDemand(marker, new Set(), 10000)).toEqual(plain);
  });

  it('finds an image path at any depth of an element, through arrays and null entries', () => {
    const plain = collectSlideFontDemand(slide('A'), new Set(), 10000);
    const nested = (image: unknown): Slide => ({ ...slide('A'), elements: [...slide('A').elements,
      { type: 'shape', textBody: null, fill: { layers: [null, 3, 'text', [{ stops: [{ tile: image }] }]] } }] } as unknown as Slide);
    expect(collectSlideFontDemand(nested({ imagePath: 'ppt/media/a.png', mimeType: 'image/png' }), new Set(), 10000)).toEqual(plain);
    expect(collectSlideFontDemand(nested({ imagePath: 'ppt/media/a.bin', mimeType: 'application/octet-stream' }), new Set(), 10000)).toBe('all');
    expect(collectSlideFontDemand(nested({ imagePath: '', mimeType: null }), new Set(), 10000)).toBe('all');
    expect(collectSlideFontDemand(nested({ posterPath: 'ppt/media/p.bin', posterMimeType: 'application/octet-stream' }), new Set(), 10000)).toBe('all');
    expect(collectSlideFontDemand(nested({ posterPath: '', posterMimeType: '' }), new Set(), 10000)).toEqual(plain);
    // Not a path: only a string under the key names an image part.
    expect(collectSlideFontDemand(nested({ imagePath: { mimeType: 'image/emf' } }), new Set(), 10000)).toEqual(plain);
  });

  it('collects a text repeated on a slide once for plain faces and again for a symbol-encoded face', () => {
    const runs = (...list: Array<Partial<TextRunData>>): Slide => ({ index: 0, slideNumber: 1, background: null, elements: [{ type: 'shape', textBody: {
      vert: 'horz', paragraphs: [{ bullet: { type: 'inherit' }, runs: list.map((run) => ({ type: 'text', ...run })) }],
    } }] } as Slide);
    const repeated = collectSlideFontDemand(
      runs({ text: 'l' }, { text: 'l', fontFamily: 'Arial' }, { text: 'l', fontFamily: 'Wingdings' }, { text: 'l' }), new Set(), 10000);
    expect(repeated).toEqual(collectSlideFontDemand(runs({ text: 'l' }, { text: 'l', fontFamily: 'Wingdings' }), new Set(), 10000));
    expect(repeated).toEqual(expect.arrayContaining([0x6c, 0xf06c, 0x25cf]));
    // The symbol test is per authored name: the same name in either slot.
    expect(collectSlideFontDemand(runs({ text: 'l' }, { text: 'l', fontFamilySym: 'Wingdings' }), new Set(), 10000)).toEqual(repeated);
    // A repeated text that declines still declines.
    expect(collectSlideFontDemand(runs({ text: 'A' }, { text: 'A' }, { text: '\uf0a7' }), new Set(), 10000)).toBe('all');

    // Exactly the shared collector's answer for the same texts, each added
    // every time it occurs: the same scalars in the same order, under any
    // budget and committed set. Leading combining marks (closed with every
    // starter at the end), marks after a starter, decomposable text, Arabic
    // letters and mirrored characters all keep state in the collector.
    const committed = new Set([0x41, 0x301]);
    for (const texts of [
      ['\u0301', 'a', '\u0301', 'a', '\u0301'],
      ['\u3099', '\u304b', '\u3099', '\u304b\u3099', '\u304c', '\u304b'],
      ['e\u0301', 'e', '\u0301', 'e\u0301', '\u00e9'],
      ['\u0639', '(', '\u0639', ')', '(', '\u0644\u0627', '\u0639'],
      ['AB', 'AB', 'A', 'B', '', '', 'AB'],
    ]) {
      for (const budget of [2, 9, 14, 40, 10000]) {
        for (const prior of [new Set<number>(), committed]) {
          const expected = new FontDemandScalarCollector({ budget, committed: prior });
          for (const text of texts) if (!expected.add(text)) break;
          expect(collectSlideFontDemand(runs(...texts.map((text) => ({ text }))), prior, budget),
            `${JSON.stringify(texts)} @${budget}`).toEqual(expected.result());
        }
      }
    }

    // A run without a face paints in the theme's minor face, whatever its
    // (absent or empty) a:sym slot: symbol-encoded here, plain otherwise.
    const themed = (minorFont: string, ...list: Array<Partial<TextRunData>>): Slide =>
      ({ ...runs(...list), theme: { majorFont: 'Arial', minorFont } }) as Slide;
    for (const sym of [undefined, null, '']) {
      const list = [{ text: 'l', fontFamilySym: sym }, { text: 'l', fontFamily: null, fontFamilySym: sym },
        { text: 'l', fontFamily: '+mj-lt', fontFamilySym: sym }] as unknown as Array<Partial<TextRunData>>;
      const symbol = new FontDemandScalarCollector({ budget: 10000 });
      symbol.addSymbolText('l', ['Wingdings', sym]);
      symbol.addSymbolText('l', ['Wingdings', sym]);
      symbol.addSymbolText('l', ['Arial', sym]);
      expect(collectSlideFontDemand(themed('Wingdings', ...list), new Set(), 10000)).toEqual(symbol.result());
      expect(collectSlideFontDemand(themed('Calibri', ...list), new Set(), 10000))
        .toEqual(collectFontDemandScalars(['l'], { budget: 10000 }));
    }
  });

  it('demands every label an auto-number scheme can paint, in its marker face', () => {
    const numbered = (numType: string, fontFamily: string | null = null) => {
      const value = slide('A');
      (value.elements[0] as unknown as { textBody: { paragraphs: Array<{ bullet: unknown }> } }).textBody.paragraphs[0].bullet =
        { type: 'autoNum', numType, startAt: 3, color: null, fontFamily };
      const demand = collectSlideFontDemand(value, new Set(), 10000);
      expect(demand, numType).not.toBe('all');
      return new Set(demand as number[]);
    };
    const has = (set: Set<number>, text: string) => [...text].every((ch) => set.has(ch.codePointAt(0)!));
    expect(has(numbered('arabicPeriod'), '0123456789.-')).toBe(true);
    expect(has(numbered('arabicParenBoth'), '()0123456789')).toBe(true);
    expect(has(numbered('alphaLcParenR'), 'abcdefghijklmnopqrstuvwxyz)0123456789')).toBe(true);
    expect(has(numbered('alphaUcPeriod'), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ.')).toBe(true);
    expect(has(numbered('romanUcPeriod'), 'MDCLXVI.')).toBe(true);
    expect(has(numbered('romanLcPlain'), 'mdclxvi')).toBe(true);
    expect(has(numbered('arabicDbPeriod'), '０１２３４５６７８９.')).toBe(true);
    // Every label of every counter is inside its scheme's demand.
    for (const numType of ['arabicPlain', 'arabicPeriod', 'arabicParenR', 'arabicParenBoth', 'arabicDbPlain', 'arabicDbPeriod', 'alphaLcPlain', 'alphaLcPeriod', 'alphaLcParenR', 'alphaLcParenBoth', 'alphaUcPlain', 'alphaUcPeriod', 'alphaUcParenR', 'alphaUcParenBoth', 'romanLcPlain', 'romanLcPeriod', 'romanLcParenR', 'romanLcParenBoth', 'romanUcPlain', 'romanUcPeriod', 'romanUcParenR', 'romanUcParenBoth', 'circleNumDbPlain']) {
      const demand = numbered(numType);
      for (const counter of [-42, 0, ...Array.from({ length: 200 }, (_, i) => i + 1), 999, 3999, 4000, 12345, 1_000_000]) {
        expect(has(demand, formatAutoNum(counter, numType)), `${numType} ${counter}`).toBe(true);
      }
    }
    // An unknown scheme formats as arabicPeriod.
    expect(has(numbered('thaiAlphaPeriod'), '0123456789.')).toBe(true);
    // A symbol-encoded marker face demands its conversions too.
    expect(has(numbered('arabicPeriod', 'Wingdings'), '\uf030')).toBe(true);
  });

  it('demands rotated and vertical bodies, including eaVert, mongolianVert and stacked vertical forms', () => {
    const vertical = (vert: string, text: string) => {
      const value = slide(text);
      (value.elements[0] as unknown as { textBody: { vert: string } }).textBody.vert = vert;
      return collectSlideFontDemand(value, new Set(), 10000);
    };
    for (const vert of ['vert', 'vert270']) {
      expect(vertical(vert, 'Ab、「')).toEqual(collectSlideFontDemand(slide('Ab、「'), new Set(), 10000));
    }
    // 、 → U+FE11, 「 → U+FE41, （ → U+FE35 (core vertical-orientation).
    for (const vert of ['eaVert', 'mongolianVert', 'wordArtVert', 'wordArtVertRtl']) {
      expect(vertical(vert, 'あ、「（'), vert).toEqual(expect.arrayContaining([0x3042, 0x3001, 0xfe11, 0x300c, 0xfe41, 0xff08, 0xfe35]));
    }
  });

  it('demands a warped body like its flat text', () => {
    const warped = slide('Arched title');
    (warped.elements[0] as unknown as { textBody: Record<string, unknown> }).textBody.textWarp = { preset: 'textArchUp', adj: [] };
    expect(collectSlideFontDemand(warped, new Set(), 10000)).toEqual(collectSlideFontDemand(slide('Arched title'), new Set(), 10000));
  });

  it('demands every field\'s painted text', () => {
    expect(collectSlideFontDemand(slide('11/14/2026', { fieldType: 'datetime1' }), new Set(), 10000))
      .toEqual(collectSlideFontDemand(slide('11/14/2026'), new Set(), 10000));
    expect(collectSlideFontDemand(slide('Fußnote', { fieldType: 'unknown', caps: 'all' }), new Set(), 10000))
      .toEqual(expect.arrayContaining([0xdf, 0x53]));
  });

  it('demands what char markers and symbol-encoded faces may paint, not every subset', () => {
    const bulleted = (char: string, fontFamily: string | null) => {
      const value = slide('A');
      (value.elements[0] as { textBody: { paragraphs: Array<{ bullet: unknown }> } }).textBody.paragraphs[0].bullet =
        { type: 'char', char, fontFamily, color: null, sizePct: null };
      return collectSlideFontDemand(value, new Set(), 10000);
    };
    expect(bulleted('•', null)).toEqual(expect.arrayContaining([0x2022, 0x41]));
    // A Symbol bullet: the authored code and its conversion (U+2022) only.
    const symbol = bulleted('\uf0b7', 'Symbol');
    expect(symbol).toEqual(expect.arrayContaining([0xf0b7, 0x2022]));
    expect((symbol as number[]).length).toBeLessThan(8);
    // A symbol-encoded run face and an a:sym face: authored, F0-shifted and converted forms.
    expect(collectSlideFontDemand(slide('l', { fontFamily: 'Wingdings' }), new Set(), 10000))
      .toEqual(expect.arrayContaining([0x6c, 0xf06c, 0x25cf]));
    expect(collectSlideFontDemand(slide('\uf0e0', { fontFamilySym: 'Wingdings' }), new Set(), 10000))
      .toEqual(expect.arrayContaining([0xf0e0, 0x2192]));
    // The family the renderer paints: a ",<generic>" hint dropped, a theme reference resolved.
    expect(bulleted('l', 'Wingdings,Sans-Serif')).toEqual(expect.arrayContaining([0x25cf]));
    const themed = { ...slide('l', { fontFamily: '+mn-lt' }), theme: { minorFont: 'Wingdings' } } as Slide;
    expect(collectSlideFontDemand(themed, new Set(), 10000)).toEqual(expect.arrayContaining([0x25cf]));
    // A char marker without a typeface follows the text (buFontTx,
    // §21.1.2.4.7): a Wingdings first run converts the marker code too.
    const followed = slide('x', { fontFamily: 'Wingdings' });
    (followed.elements[0] as { textBody: { paragraphs: Array<{ bullet: unknown }> } }).textBody.paragraphs[0].bullet =
      { type: 'char', char: 'l', fontFamily: null, color: null, sizePct: null };
    expect(collectSlideFontDemand(followed, new Set(), 10000)).toEqual(expect.arrayContaining([0x6c, 0x25cf]));
    // The byte budget still applies to the symbol scalars.
    const tight = slide('A');
    (tight.elements[0] as { textBody: { paragraphs: Array<{ bullet: unknown }> } }).textBody.paragraphs[0].bullet =
      { type: 'char', char: '\uf0b7', fontFamily: 'Symbol', color: null, sizePct: null };
    expect(collectSlideFontDemand(tight, new Set(), 20)).toBe('all');
  });

  it('demands mirrored partners of right-to-left text and preserves the no-source preflight', () => {
    const rtl = slide('(');
    (rtl.elements[0] as { textBody: { paragraphs: Array<{ rtl?: boolean }> } }).textBody.paragraphs[0].rtl = true;
    expect(collectSlideFontDemand(rtl, new Set(), 10000)).toEqual(expect.arrayContaining([0x28, 0x29]));
    expect(collectSlideFontDemand(slide('א«'), new Set(), 10000)).toEqual(expect.arrayContaining([0x5d0, 0xab, 0xbb]));
    expect(collectSlideFontDemand(slide('\u202e['), new Set(), 10000)).toEqual(expect.arrayContaining([0x202e, 0x5b, 0x5d]));
    // A symbol conversion's target mirrors too (Symbol U+F0A3 → ≤, mirrored ≥).
    const symbol = slide('\uf0a3', { fontFamily: 'Symbol' });
    expect(collectSlideFontDemand(symbol, new Set(), 10000)).toEqual(expect.arrayContaining([0x2264, 0x2265]));
    const ordinary = new PresentationPreflightBuilder(bootstrap);
    ordinary.addSlide(slide('A'));
    ordinary.addSlide({ ...slide('B'), index: 1 });
    expect(ordinary.finish()).not.toHaveProperty('fontPreloadDemand');
  });

  it('commits only new scalar deltas and rolls back both scalars and all transitions', () => {
    const builder = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: collectSlideFontDemand });
    builder.addSlide(slide('A'));
    expect(builder.currentFontPreloadDemandDelta).toEqual(expect.arrayContaining([65]));
    builder.prepareSlide({ ...slide('B'), index: 1 }).rollback();
    builder.prepareSlide({ ...slide('e\u0301'), index: 1 }).rollback();
    builder.addSlide({ ...slide('C'), index: 1 });
    expect(builder.currentFontPreloadDemandDelta).toEqual([67]);
    const full = builder.finish();
    expect(full.fontPreloadDemand).toEqual(expect.arrayContaining([65, 67]));
    expect(full.fontPreloadDemand).not.toContain(66);
    expect(normalizePresentationPreflight(full).fontPreloadDemand).toEqual(full.fontPreloadDemand);
    expect(() => normalizePresentationPreflight({ ...full, fontPreloadDemand: [0xd800] })).toThrow('font demand');
  });

  it('collapses optional demand growth before exceeding the retained projection allowance', () => {
    expect(collectSlideFontDemand(slide('ABCDEFG'), new Set(), 3)).toBe('all');
    const baseline = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: collectSlideFontDemand });
    const first = baseline.prepareSlide(slide('漢'));
    const firstPeak = first.projectedBytes;
    first.commit();
    const second = baseline.prepareSlide({ ...slide('字'), index: 1 });
    const limit = Math.max(firstPeak, second.projectedBytes) + 10;
    second.commit();
    const builder = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: collectSlideFontDemand, maxProjectionBytes: limit });
    builder.addSlide(slide(Array.from({ length: 300 }, (_, i) => String.fromCodePoint(0x4e00 + i)).join('')));
    builder.addSlide({ ...slide('字'), index: 1 });
    expect(builder.projectedBytes).toBeLessThanOrEqual(limit);
    expect(builder.finish().fontPreloadDemand).toBeUndefined();
  });
});


it('evicts optional precision under metadata pressure without rejecting or retaining a rollback copy', () => {
  const firstSlide = slide('A');
  const secondSlide = { ...slide('B'), index: 1, notes: 'n'.repeat(200) };
  // Mandatory font-source facts are charged whenever demand is collected; a
  // collector that always declines to 'all' retains no optional precision.
  const ordinary = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: () => 'all' });
  ordinary.addSlide(firstSlide);
  const required = ordinary.prepareSlide(secondSlide);
  const limit = required.projectedBytes;
  required.rollback();
  const builder = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: collectSlideFontDemand, maxProjectionBytes: limit });
  builder.addSlide(firstSlide);
  expect(builder.currentFontPreloadDemandDelta).toEqual(expect.arrayContaining([65]));
  const prepared = builder.prepareSlide(secondSlide);
  expect(prepared.projectedBytes).toBeLessThanOrEqual(limit);
  prepared.rollback();
  expect(builder.acceptedSlideCount).toBe(1);
  expect(builder.snapshot().slides[0].notes).toBeNull();
  expect(builder.currentFontPreloadDemandDelta).toBe('all');
  builder.addSlide(secondSlide);
  expect(builder.finish().fontPreloadDemand).toBeUndefined();
});


it('does not repair a saturated mandatory projection by subtracting optional cache bytes', () => {
  const ordinary = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: () => 'all' });
  ordinary.addSlide(slide('A'));
  const second = { ...slide('B'), index: 1, notes: 'n'.repeat(100) };
  const probe = ordinary.prepareSlide(second);
  const limit = probe.projectedBytes;
  probe.rollback();
  const builder = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: collectSlideFontDemand, maxProjectionBytes: limit });
  builder.addSlide(slide('A'));
  const prior = builder.currentFontPreloadDemandDelta;
  expect(() => builder.prepareSlide({ ...second, notes: 'n'.repeat(1000) })).toThrow('hard limit');
  expect(builder.acceptedSlideCount).toBe(1);
  expect(builder.currentFontPreloadDemandDelta).toEqual(prior);
});

it.each([0, 1])('falls back to all when an empty delta array cannot fit its two-byte JSON representation (%i bytes free)', (remaining) => {
  const first = slide('A');
  const second = { ...slide('A'), index: 1, notes: 'n'.repeat(200) };
  const probe = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: collectSlideFontDemand });
  probe.addSlide(first);
  const prepared = probe.prepareSlide(second);
  const limit = prepared.projectedBytes - 2 + remaining;
  prepared.rollback();
  const ordinary = new PresentationPreflightBuilder(bootstrap, { maxProjectionBytes: limit });
  ordinary.addSlide(first);
  ordinary.addSlide(second);
  const filtered = new PresentationPreflightBuilder(bootstrap, { collectFontDemand: collectSlideFontDemand, maxProjectionBytes: limit });
  filtered.addSlide(first);
  expect(() => filtered.addSlide(second)).not.toThrow();
  expect(filtered.finish().fontPreloadDemand).toBeUndefined();
});
