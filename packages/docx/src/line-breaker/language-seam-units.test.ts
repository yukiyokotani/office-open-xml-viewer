import { describe, expect, it } from 'vitest';
import { createFontResolver } from '../layout/font-service.js';
import { createTextLayoutService, type TextLayoutService } from '../layout/text.js';
import type { TextPlacement } from '../layout/types.js';
import { buildSegments, layoutLines, type LineLayoutEnvironment, type LayoutTextSeg } from '../line-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { layoutDocument } from '../document-layout.js';
import type { DocRun, DocxDocumentModel } from '../types.js';

// The line-break invariant of language-parts.ts at the joins the text
// service makes across §17.3.2.26 font slots: a registered-slot join
// (one physical Latin face over ascii and highAnsi) and a scoped merge (one
// script-scoped face over several slots). Text without languages joins
// there into one span and so one segment; different applied languages keep
// the stretches' shaping apart (Canvas shapes one string in one `lang`), but
// must not make the joined text two segments, which the line breaker would
// fit and split differently.

// Advances per glyph: `widths` by the applied Canvas language (6pt otherwise).
function lineFixture(service: (widths: Record<string, number>) => TextLayoutService, family: string) {
  const run = (text: string, extra: Record<string, unknown> = {}): DocRun => ({ type: 'text', text,
    fontFamily: family, fontFamilyHighAnsi: family, fontFamilyEastAsia: family, fontSize: 10,
    bold: false, italic: false, underline: false, strikethrough: false, color: null, isLink: false,
    background: null, vertAlign: null, hyperlink: null, kerning: 1, ...extra } as DocRun);
  const context = { font: '', fontKerning: 'none', letterSpacing: '0px', lang: 'inherit',
    measureText: (text: string) => ({ width: [...text].length * 6, actualBoundingBoxAscent: 9,
      actualBoundingBoxDescent: 0, fontBoundingBoxAscent: 9, fontBoundingBoxDescent: 0 }),
  } as unknown as CanvasRenderingContext2D;
  const segmentsOf = (runs: DocRun[], widths: Record<string, number> = {}) => buildSegments(runs, {
    pageIndex: 0, totalPages: 1, characterGridActive: false, paragraphRtl: false,
    layoutServices: { text: service(widths) } as LineLayoutEnvironment['layoutServices'],
  }).filter((s): s is LayoutTextSeg => 'text' in s);
  const lines = (runs: DocRun[], width: number, widths: Record<string, number> = {}) =>
    layoutLines(context, segmentsOf(runs, widths), width, 0, 1)
      .map(line => line.segments.filter((s): s is LayoutTextSeg => 'text' in s).map(s => s.text).join(''));
  // Retained placements: each paint op with the language it is drawn in.
  const painted = (runs: DocRun[], width: number, widths: Record<string, number> = {}) => {
    const doc = { section: { pageWidth: 144 + width, pageHeight: 792, marginTop: 72, marginRight: 72,
      marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
      settings: { compatibilityMode: 15 }, body: [{ type: 'paragraph', alignment: 'left',
        indentLeft: 0, indentRight: 0, indentFirst: 0, spaceBefore: 0, spaceAfter: 0,
        lineSpacing: null, numbering: null, tabStops: [], runs }],
      headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
    } as unknown as DocxDocumentModel;
    const services = Object.freeze({ ...createLayoutServices(doc, { measureContext: context }), text: service(widths) });
    const paragraph = layoutDocument(doc, services, { currentDateMs: 0 }).pages[0]!.layers.body
      .find(node => node.kind === 'paragraph');
    if (!paragraph || paragraph.kind !== 'paragraph') throw new Error('Expected a paragraph');
    return paragraph.lines.map(line => line.placements.filter((p): p is TextPlacement => p.kind === 'text')
      .map(p => [p.paintOps.map(op => op.text).join(''), p.fontRoute?.lang, p.advancePt]));
  };
  return { run, segmentsOf, lines, painted };
}

describe('registered-slot join across a language seam', () => {
  const identity = 'embedded:public-latin-language';
  const { run, segmentsOf, lines, painted } = lineFixture((widths) => createTextLayoutService({
    fonts: createFontResolver([{ requestedFamily: 'Test Face', resolvedFamily: 'Test Resource',
      resourceIdentity: identity, source: 'embedded', weight: 400, style: 'normal' }]),
    // One face covering ASCII and high ANSI.
    fontMetrics: { one: { family: 'Test Resource', sourceIdentity: identity, weight: 400,
      style: 'normal', unicodeRanges: [[0x20, 0x7a], [0xe9, 0xef], [0x301, 0x301]] } },
    measurer: { fingerprint: `registered-language-${JSON.stringify(widths)}`, namedFamiliesDraw: () => true,
      measure: ({ text, fontRoute }) => ({
        advancePt: [...text].length * (widths[fontRoute.lang ?? ''] ?? 6), ascentPt: 9, descentPt: 0 }) },
  }), 'Test Face');

  it('wraps as untagged text where the applied languages of the joined word differ', () => {
    const untagged = lines([run('abc'), run('éééé')], 18);
    expect(untagged).toEqual(['abc', 'ééé', 'é']);
    expect(lines([run('abc', { lang: 'en-US' }), run('éééé', { lang: 'en-US' })], 18)).toEqual(untagged);
    expect(lines([run('abc'), run('éééé', { lang: 'fr-FR' })], 18)).toEqual(untagged);
    expect(lines([run('abc', { lang: 'en-US' }), run('éééé', { lang: 'fr-FR' })], 18)).toEqual(untagged);
    // One segment holding both stretches, its slots those of the joined text.
    const [joined, ...rest] = segmentsOf([run('abc', { lang: 'en-US' }), run('éééé', { lang: 'fr-FR' })]);
    expect(rest).toEqual([]);
    expect(joined!.semanticSlotSpans?.map(slot => [slot.start, slot.end, slot.script]))
      .toEqual([[0, 3, 'ascii'], [3, 7, 'highAnsi']]);
    expect(joined!.textShapeRequest?.canvasLanguagePin?.parts?.map(part => part.lang)).toEqual(['en-us', 'fr-fr']);
    // Each stretch is drawn in its own language.
    expect(painted([run('abc', { lang: 'en-US' }), run('éééé', { lang: 'fr-FR' })], 18))
      .toEqual([[['abc', 'en-us', 18]], [['ééé', 'fr-fr', 18]], [['é', 'fr-fr', 6]]]);
  });

  it('breaks at every language seam of joined words exactly as untagged text', () => {
    const text = 'abcéééé ab';
    for (let cut = 1; cut < text.length; cut += 1) {
      for (const width of [12, 18, 24, 30]) {
        const untagged = lines([run(text.slice(0, cut)), run(text.slice(cut))], width);
        for (const [first, second] of [[undefined, 'fr-FR'], ['en-US', 'fr-FR'], ['fr-FR', undefined]]) {
          expect(lines([run(text.slice(0, cut), first ? { lang: first } : {}),
            run(text.slice(cut), second ? { lang: second } : {})], width), `${cut} ${width} ${first} ${second}`)
            .toEqual(untagged);
        }
      }
    }
  });

  it('keeps a registered grapheme joined across a language seam inside it', () => {
    // The cluster takes its base's language (text-sequence.ts) and the word
    // its separator: one segment, as without the seam, drawn per language.
    const untagged = segmentsOf([run('T'), run('\u0301 ab')]);
    const tagged = segmentsOf([run('T', { lang: 'en-US' }), run('\u0301 ab', { lang: 'fr-FR' })]);
    expect(tagged.map(s => [s.text, s.semanticSlotSpans?.length])).toEqual(untagged.map(s => [s.text, s.semanticSlotSpans?.length]));
    expect(painted([run('T', { lang: 'en-US' }), run('\u0301 ab', { lang: 'fr-FR' })], 12).flat().map(([t, lang]) => [t, lang]))
      .toEqual([['T\u0301', 'en-us'], [' ', 'fr-fr'], ['ab', 'fr-fr']]);
  });

  it('fits the joined word by its admitted advances while its opportunities stay those of the untagged text', () => {
    // French forms are narrower here (4pt): abc (18) + éééé (16) = 34.
    const widths = { 'fr-fr': 4 };
    expect(lines([run('abc'), run('éééé')], 30, widths)).toEqual(['abcéé', 'éé']);
    const tagged = [run('abc'), run('éééé', { lang: 'fr-FR' })];
    // The word is still one emergency-split unit: cut where the admitted
    // advances fill the line, not at the seam.
    expect(lines(tagged, 30, widths)).toEqual(['abcééé', 'é']);
    expect(lines(tagged, 34, widths)).toEqual(['abcéééé']);
    expect(painted(tagged, 30, widths)).toEqual([[['abc', undefined, 18], ['ééé', 'fr-fr', 12]], [['é', 'fr-fr', 4]]]);
  });
});

describe('scoped merge across a language seam', () => {
  const { run, segmentsOf, lines, painted } = lineFixture((widths) => createTextLayoutService({
    fonts: createFontResolver([
      { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
    ], { scriptScopedFamilies: { 'scoped face': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } } }),
    measurer: { fingerprint: `scoped-language-${JSON.stringify(widths)}`, namedFamiliesDraw: () => true,
      measure: ({ text, fontRoute }) => ({
        advancePt: [...text].length * (widths[fontRoute.lang ?? ''] ?? 6), ascentPt: 8, descentPt: 2 }) },
  }), 'Scoped Face');
  // BMP Arabic takes the ascii slot and U+10EC3 the East Asian slot
  // (§17.3.2.26), both through the one scoped face.
  const text = 'بب\u{10EC3}\u{10EC3}بب';

  it('keeps one segment where the slots apply different languages', () => {
    const untagged = lines([run(text)], 12);
    expect(untagged).toEqual(['بب', '\u{10EC3}\u{10EC3}', 'بب']);
    const tagged = [run(text, { lang: 'ar-SA', langEastAsia: 'ur-PK' })];
    expect(lines(tagged, 12)).toEqual(untagged);
    expect(segmentsOf(tagged).map(s => s.text)).toEqual([text]);
    // Across runs too.
    expect(lines([run('بب', { lang: 'ar-SA', langEastAsia: 'ur-PK' }),
      run(text.slice(2), { lang: 'ar-EG', langEastAsia: 'ur-PK' })], 12)).toEqual(untagged);
    expect(painted(tagged, 12)).toEqual([[['بب', 'ar-sa', 12]], [['\u{10EC3}\u{10EC3}', 'ur-pk', 12]], [['بب', 'ar-sa', 12]]]);
  });

  it('fits a scoped word by its admitted advances as one unit', () => {
    const widths = { 'ur-pk': 3 };
    const tagged = [run(text, { lang: 'ar-SA', langEastAsia: 'ur-PK' })];
    // 12 + 6 + 12 = 30 fits whole; at 24 the emergency fit cuts inside the
    // word where the admitted advances fill the line.
    expect(lines(tagged, 30, widths)).toEqual([text]);
    expect(lines(tagged, 24, widths)).toEqual(['بب\u{10EC3}\u{10EC3}ب', 'ب']);
  });
});

describe('scoped merge whose kept route cannot carry the admitted language', () => {
  // Two authored families resolve to one scoped substitute with different
  // named fallback lists: the ascii slot's route draws only ب.
  const { run, segmentsOf, lines, painted } = lineFixture((widths) => createTextLayoutService({
    fonts: createFontResolver([
      { requestedFamily: 'Scoped A', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
      { requestedFamily: 'Scoped B', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
    ], {
      scriptScopedFamilies: {
        'scoped a': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] },
        'scoped b': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] },
      },
      nativeFamilyLists: { 'Scoped A': '"Named A", serif', 'Scoped B': '"Named B", serif' },
    }),
    measurer: { fingerprint: `scoped-route-language-${JSON.stringify(widths)}`,
      namedFamiliesDraw: ({ text, fontRoute }) => fontRoute.familyList.includes('"Named A"') ? /^ب+$/u.test(text) : true,
      measure: ({ text, fontRoute }) => ({
        advancePt: [...text].length * (widths[fontRoute.lang ?? ''] ?? 6), ascentPt: 8, descentPt: 2 }) },
  }), 'Scoped A');
  // ب then U+10EC3: the kept route (Named A) does not draw the joined text.
  const text = 'بب\u{10EC3}\u{10EC3}';
  const slots = { fontFamilyEastAsia: 'Scoped B' };

  it('joins as untagged text with the language withheld, so lines and draws equal untagged', () => {
    // Arabic forms would be narrower (3pt); withheld, every advance is 6pt.
    const widths = { ar: 3 };
    for (const width of [12, 18, 24]) {
      const untagged = lines([run(text, slots)], width, widths);
      const tagged = [run(text, { ...slots, lang: 'ar', langEastAsia: 'ar' })];
      expect(lines(tagged, width, widths), `${width}`).toEqual(untagged);
      // Across a run seam too, as the same two runs without languages
      // (where the admitted advances agree: the second run's languages
      // are carried, which may fit differently by design).
      expect(lines([run(text.slice(0, 2), { ...slots, lang: 'ar', langEastAsia: 'ar' }),
        run(text.slice(2), { ...slots, lang: 'ar-EG', langEastAsia: 'ar' })], width))
        .toEqual(lines([run(text.slice(0, 2), slots), run(text.slice(2), slots)], width));
      expect(painted(tagged, width, widths)).toEqual(painted([run(text, slots)], width, widths));
    }
    const [segment, ...rest] = segmentsOf([run(text, { ...slots, lang: 'ar', langEastAsia: 'ar' })], widths);
    expect(rest).toEqual([]);
    expect(segment!.fontRoute?.lang).toBeUndefined();
    expect(painted([run(text, { ...slots, lang: 'ar', langEastAsia: 'ar' })], 24, widths))
      .toEqual([[[text, undefined, 24]]]);
  });
});
