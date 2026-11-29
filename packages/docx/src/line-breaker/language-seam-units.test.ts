import { describe, expect, it } from 'vitest';
import { createFontResolver } from '../layout/font-service.js';
import { createTextLayoutService, type TextLayoutService } from '../layout/text.js';
import type { TextPlacement } from '../layout/types.js';
import { buildSegments, layoutLines, type LineLayoutEnvironment, type LayoutTextSeg } from '../line-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { layoutDocument } from '../document-layout.js';
import type { DocRun, DocxDocumentModel } from '../types.js';
import { measureParagraphIntrinsicWidths } from '../layout/intrinsic-width.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import { compatProfile } from '../test-support/compat-environment.test-support.js';

// The line-break invariant of language-parts.ts at the joins the text
// service makes across §17.3.2.26 font slots: a registered-slot join
// (one physical Latin face over ascii and highAnsi). Text without languages joins
// there into one span and so one segment; a joined word crossing a
// requested-language seam carries no Canvas language (bounded policy), so it
// is exactly that untagged span, never two segments the line breaker would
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
  // AutoFit intrinsic widths, as measureParagraphIntrinsicWidths sizes them.
  const intrinsic = (runs: DocRun[], widths: Record<string, number> = {}) => {
    const doc = { section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
      marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
      settings: { compatibilityMode: 15 }, body: [{ type: 'paragraph', runs }],
      headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
    } as unknown as DocxDocumentModel;
    const layoutContext: ParagraphLayoutContext = {
      lineGrid: { active: false, pitchPt: null },
      characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
      rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
      physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0,
      lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0, baseRtl: false,
      isJustified: false, stretchLastLine: false, tabStops: [], hasRuby: false, hasEastAsianText: false,
      kinsoku: { enabled: true, lineStartForbidden: new Set(), lineEndForbidden: new Set() }, defaultTabPt: 36,
    };
    const services = Object.freeze({ ...createLayoutServices(doc, { measureContext: context }), text: service(widths) });
    const { minWidthPt, maxWidthPt } = measureParagraphIntrinsicWidths(
      doc.body[0] as unknown as Parameters<typeof measureParagraphIntrinsicWidths>[0], layoutContext, 1000,
      { context, fontFamilyClasses: {} }, {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: false, compat: compatProfile({ compatibilityMode: 15 }), layoutServices: services,
      });
    return [minWidthPt, maxWidthPt];
  };
  return { run, segmentsOf, lines, painted, intrinsic };
}

// Bounded policy (language-parts.ts): a registered-slot word that crosses a
// requested-language seam carries no Canvas language. Such a word is one
// span, laid out, kerned and painted (lang inherit) exactly as the same
// text without languages; a join requesting one language is proved once
// over the whole word.
describe('registered-slot join across a language seam', () => {
  const identity = 'embedded:public-latin-language';
  const registeredService = (widths: Record<string, number>) => createTextLayoutService({
    fonts: createFontResolver([{ requestedFamily: 'Test Face', resolvedFamily: 'Test Resource',
      resourceIdentity: identity, source: 'embedded', weight: 400, style: 'normal' }]),
    // One face covering ASCII and high ANSI.
    fontMetrics: { one: { family: 'Test Resource', sourceIdentity: identity, weight: 400,
      style: 'normal', unicodeRanges: [[0x20, 0x7a], [0xe9, 0xef], [0x301, 0x301]] } },
    // The named families draw every text but one holding `z`.
    measurer: { fingerprint: `registered-language-${JSON.stringify(widths)}`, namedFamiliesDraw: ({ text }) => !text.includes('z'),
      // A kerned ` b` pair is 2pt tighter.
      measure: ({ text, fontRoute, kerning }) => ({
        advancePt: [...text].length * (widths[fontRoute.lang ?? ''] ?? 6)
          - (kerning === true ? 2 * (text.match(/ b/gu)?.length ?? 0) : 0), ascentPt: 9, descentPt: 0 }) },
  });
  const registered = lineFixture(registeredService, 'Test Face');
  const { run, segmentsOf, lines, painted, intrinsic } = registered;
  // Admitted forms are narrower here, so an applied language would show.
  const narrow = { 'en-us': 5, 'fr-fr': 4, sr: 4, ru: 4 };
  const expectUntagged = (fixture: typeof registered, tagged: DocRun[], untagged: DocRun[], label: string,
    widths: Record<string, number> = narrow) => {
    expect(fixture.intrinsic(tagged, widths), label)
      .toEqual(fixture.intrinsic(untagged, widths));
    for (const width of [12, 16, 18, 22, 22.5, 24, 30, 100]) {
      expect(fixture.lines(tagged, width, widths), `${label} ${width}`).toEqual(fixture.lines(untagged, width, widths));
      const drawn = fixture.painted(tagged, width, widths);
      expect(drawn, `${label} ${width}`).toEqual(fixture.painted(untagged, width, widths));
      expect(drawn.flat().every(([, lang]) => lang === undefined), `${label} ${width}`).toBe(true);
    }
  };

  it('lays out a word crossing a requested-language seam exactly as untagged text', () => {
    const text = 'abcéééé';
    for (let cut = 1; cut < text.length; cut += 1) {
      const untagged = [run(text.slice(0, cut)), run(text.slice(cut))];
      for (const [first, second] of [['en-US', 'fr-FR'], ['sr', 'ru'], [undefined, 'fr-FR'], ['fr-FR', undefined]]) {
        expectUntagged(registered, [run(text.slice(0, cut), first ? { lang: first } : {}),
          run(text.slice(cut), second ? { lang: second } : {})], untagged, `${cut} ${first} ${second}`);
      }
    }
    // One segment, one span over both slots, drawn as one inherit string.
    const [joined, ...rest] = segmentsOf([run('abc', { lang: 'en-US' }), run('éééé', { lang: 'fr-FR' })], narrow);
    expect(rest).toEqual([]);
    expect(joined!.semanticSlotSpans?.map(slot => [slot.start, slot.end, slot.script]))
      .toEqual([[0, 3, 'ascii'], [3, 7, 'highAnsi']]);
    expect(joined!.textShapeRequest?.canvasLanguagePin?.parts).toBeUndefined();
    expect(painted([run('abc', { lang: 'en-US' }), run('éééé', { lang: 'fr-FR' })], 100, narrow))
      .toEqual([[['abcéééé', undefined, 42]]]);
  });

  it('withholds the language of a word whose ranges request different languages, before any range join', () => {
    // ru / sr / ru: the two `z` ranges withhold alike, but the word still
    // crosses a requested-language seam.
    const tagged = [run('é', { lang: 'ru' }), run('z', { lang: 'sr' }), run('z', { lang: 'ru' })];
    const untagged = [run('é'), run('z'), run('z')];
    expect(painted(tagged, 100, narrow)).toEqual([[['ézz', undefined, 18]]]);
    expectUntagged(registered, tagged, untagged, 'ézz');
  });

  it('kerns the next word boundary as untagged text', () => {
    // 6pt glyphs in every language: `éa ` crosses the seam (withheld), and
    // `bz` is withheld by the oracle, so the ` b` pair is that of untagged text.
    for (const [first, second, tags] of [['é', 'a bz', ['sr', 'ru']], ['az bz', 'é', ['ru', 'sr']]] as const) {
      const untagged = [run(first), run(second)];
      const tagged = [run(first, { lang: tags[0] }), run(second, { lang: tags[1] })];
      expect(intrinsic(untagged)[1]).toBe(6 * (first + second).length - 2);
      expectUntagged(registered, tagged, untagged, `${first}|${second}`, {});
    }
  });

  it('keeps a combining mark joined to its base across a language seam', () => {
    for (const [first, second] of [['e\u0301', 'é'], ['T', '\u0301é'], ['e\u0301', 'éé']]) {
      const untagged = [run(first), run(second)];
      for (const tags of [['sr', 'ru'], ['en-US', 'fr-FR']]) {
        expectUntagged(registered, [run(first, { lang: tags[0] }), run(second, { lang: tags[1] })], untagged,
          `${first}|${second} ${tags}`, {});
      }
    }
  });

  it('keeps a combining mark joined to its base across a language seam on an ordinary route', () => {
    // A local face without registered cmap proof: no slot join, the mark's
    // span continues its base (breakBefore false) and a language unit
    // shaped again as its own piece keeps that protection.
    const ordinary = lineFixture(() => createTextLayoutService({
      fonts: createFontResolver([{ requestedFamily: 'Local Face', resolvedFamily: 'Local Face', source: 'local' }]),
      measurer: { fingerprint: 'ordinary-mark-language', namedFamiliesDraw: () => true,
        measure: ({ text }) => ({ advancePt: [...text].length * 6, ascentPt: 9, descentPt: 0 }) },
    }), 'Local Face');
    for (const [first, second] of [['e\u0301', 'é'], ['é', 'é'], ['e\u0301', 'éé']]) {
      const untagged = [ordinary.run(first), ordinary.run(second)];
      for (const tags of [['sr', 'ru'], ['ru', 'sr']]) {
        const tagged = [ordinary.run(first, { lang: tags[0] }), ordinary.run(second, { lang: tags[1] })];
        const label = `${first}|${second} ${tags}`;
        expect(ordinary.intrinsic(tagged), label).toEqual(ordinary.intrinsic(untagged));
        for (const width of [6, 12, 18, 24, 100]) {
          expect(ordinary.lines(tagged, width), `${label} ${width}`).toEqual(ordinary.lines(untagged, width));
        }
      }
    }
    expect(ordinary.lines([ordinary.run('e\u0301', { lang: 'sr' }), ordinary.run('é', { lang: 'ru' })], 12))
      .toEqual(['e\u0301', 'é']);
  });

  it('joins a word of any number of language stretches as one withheld span without a spread call', () => {
    // 135,000 one-character stretches alternating en-US and fr-FR: more than
    // one spread call can pass as arguments on a default stack.
    const count = 135_000;
    const text = 'a'.repeat(count / 2) + 'é'.repeat(count / 2);
    const languageRanges = Array.from({ length: count }, (_, index) => ({
      end: index + 1, language: index % 2 === 0 ? 'en-US' : 'fr-FR' }));
    const shaped = registeredService({}).shape({
      text, fontSizePt: 10, fonts: { ascii: 'Test Face', highAnsi: 'Test Face' }, kerning: true,
      joinRegisteredLatinSlots: true, measure: false, clusterGeometry: false,
      substituteContext: { text, offset: 0 }, languageRanges,
    });
    expect(shaped.spans.map(span => [span.text.length, span.fontRoute.lang, span.semanticSlotSpans?.length]))
      .toEqual([[count, undefined, 2]]);
  });

  it('proves a word requesting one language once, admitted or withheld as one', () => {
    // Admitted: one French string over both slots.
    expect(painted([run('abc', { lang: 'fr-FR' }), run('éééé', { lang: 'fr-FR' })], 100, narrow))
      .toEqual([[['abcéééé', 'fr-fr', 28]]]);
    // Withheld by its `z`, whatever w:bidi (unused by these slots) each run names.
    const widths = { sr: 4 };
    for (const [first, second] of [['z', 'é'], ['é', 'z']] as const) {
      const same = painted([run(first, { lang: 'sr', langBidi: 'he' }), run(second, { lang: 'sr', langBidi: 'he' })], 100, widths);
      expect(same).toEqual([[[first + second, undefined, 12]]]);
      for (const bidi of [['he', 'ar'], ['ar', 'he']]) {
        expect(painted([run(first, { lang: 'sr', langBidi: bidi[0] }), run(second, { lang: 'sr', langBidi: bidi[1] })], 100, widths),
          `${first}${second} ${bidi}`).toEqual(same);
      }
    }
    // Three runs, `z` in each position, under every w:bidi assignment: the
    // draws and intrinsic widths of the uniform-w:bidi control.
    for (const texts of [['é', 'é', 'z'], ['é', 'z', 'é'], ['z', 'é', 'é']]) {
      const runs = (bidi: readonly string[]) => texts.map((text, index) => run(text, { lang: 'sr', langBidi: bidi[index] }));
      const control = runs(['he', 'he', 'he']);
      const drawn = painted(control, 100, widths);
      const sized = intrinsic(control, widths);
      // One slot seam joins (one draw, proved with its `z`); `ézé` has two
      // seams and keeps its slots apart (registeredLatinSingleSeamCandidate).
      if (texts[1] !== 'z') {
        expect(drawn).toEqual([[[texts.join(''), undefined, 18]]]);
        expect(sized).toEqual([18, 18]);
      }
      for (const bidi of [['he', 'ar', 'he'], ['ar', 'he', 'he'], ['he', 'he', 'ar'], ['ar', 'ar', 'he'],
        ['ar', 'he', 'ar'], ['he', 'ar', 'ar']]) {
        const label = `${texts.join('')} ${bidi}`;
        expect(painted(runs(bidi), 100, widths), label).toEqual(drawn);
        expect(intrinsic(runs(bidi), widths), label).toEqual(sized);
      }
    }
  });
});

// Scoped substitute routes carry no Canvas language (language-parts.ts
// bounded policies): scoped text with any §17.3.2.20 languages is the same
// text without them, in its spans, segments, lines, intrinsic widths and
// draws (lang inherit), on one route or across routes.
function scopedFixture(lists: Record<string, string>, draws: (text: string, familyList: string) => boolean) {
  return lineFixture((widths) => createTextLayoutService({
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
    measurer: { fingerprint: `scoped-language-${JSON.stringify([lists, widths])}`,
      namedFamiliesDraw: ({ text, fontRoute }) => draws(text, fontRoute.familyList),
      measure: ({ text, fontRoute }) => ({
        advancePt: [...text].length * (widths[fontRoute.lang ?? ''] ?? 6), ascentPt: 8, descentPt: 2 }) },
  }), 'Scoped A');
}

describe('scoped substitute routes carry no Canvas language', () => {
  // Admitted languages would be narrower; scoped text never takes them.
  const widths = { 'ar-sa': 3, 'ur-pk': 3, ar: 3, 'ar-eg': 3, 'fa-ir': 3 };
  const fixtures = {
    // One scoped route over every slot.
    oneRoute: scopedFixture({}, () => true),
    // Two authored families resolve to one scoped substitute with different
    // named fallback lists: the ascii slot's route draws only ب.
    twoRoutes: scopedFixture({ 'Scoped A': '"Named A", serif', 'Scoped B': '"Named B", serif' },
      (text, list) => list.includes('"Named A"') ? /^ب+$/u.test(text) : true),
  };
  // BMP Arabic takes the ascii slot and U+10EC3 the East Asian slot
  // (§17.3.2.26), both through the one scoped face.
  const texts = ['بب\u{10EC3}\u{10EC3}بب', 'بب\u{10EC3}\u{10EC3}', 'بب\u{10EC3}\u{10EC3}بب بب\u{10EC3}\u{10EC3}بب'];
  const tagSets: Record<string, unknown>[] = [
    { lang: 'ar-SA', langEastAsia: 'ur-PK' },
    { langEastAsia: 'ur-PK' },
    { lang: 'ar-SA' },
    { langBidi: 'fa-IR' },
    { lang: 'ar', langEastAsia: 'ar' },
    { lang: 'ar-SA', langEastAsia: 'ur-PK', langBidi: 'ar-EG' },
  ];
  const segmentFacts = (segments: LayoutTextSeg[]) => segments.map(s => [s.text, s.fontRoute, s.substituteScope,
    s.breakBefore, s.semanticSlotSpans, s.textShapeRequest?.canvasLanguagePin]);

  for (const [name, { run, segmentsOf, lines, painted, intrinsic }] of Object.entries(fixtures)) {
    const slots = name === 'twoRoutes' ? { fontFamilyEastAsia: 'Scoped B' } : {};
    it(`shapes, segments, breaks, sizes and paints as untagged text (${name})`, () => {
      for (const text of texts) {
        const untaggedRuns = [run(text, slots)];
        // Two runs split inside the word, as two untagged runs.
        const untaggedSplit = [run(text.slice(0, 2), slots), run(text.slice(2), slots)];
        for (const tags of tagSets) {
          const label = `${text} ${JSON.stringify(tags)}`;
          const tagged = [run(text, { ...slots, ...tags })];
          const split = [run(text.slice(0, 2), { ...slots, ...tags }),
            run(text.slice(2), { ...slots, ...tags, ...(tags.lang ? { lang: 'ar-EG' } : {}) })];
          expect(segmentFacts(segmentsOf(tagged, widths)), label).toEqual(segmentFacts(segmentsOf(untaggedRuns, widths)));
          expect(intrinsic(tagged, widths), label).toEqual(intrinsic(untaggedRuns, widths));
          expect(intrinsic(split, widths), label).toEqual(intrinsic(untaggedSplit, widths));
          for (const width of [12, 18, 24, 30, 100]) {
            expect(lines(tagged, width, widths), `${label} ${width}`).toEqual(lines(untaggedRuns, width, widths));
            expect(lines(split, width, widths), `${label} ${width}`).toEqual(lines(untaggedSplit, width, widths));
            const drawn = painted(tagged, width, widths);
            expect(drawn, `${label} ${width}`).toEqual(painted(untaggedRuns, width, widths));
            expect(drawn.flat().every(([, lang]) => lang === undefined)).toBe(true);
            expect(painted(split, width, widths), `${label} ${width}`).toEqual(painted(untaggedSplit, width, widths));
          }
        }
      }
    }, 30_000);
  }

  it('reproduces the reviewer cases as untagged', () => {
    const { run, lines, painted, intrinsic } = fixtures.oneRoute;
    const text = 'بب\u{10EC3}\u{10EC3}بب';
    // A scoped word that fits on one line is one inherit draw.
    for (const tags of [{ lang: 'ar-SA', langEastAsia: 'ur-PK' }, { langEastAsia: 'ur-PK' }]) {
      expect(painted([run(text, tags)], 100, widths)).toEqual([[[text, undefined, 36]]]);
    }
    // Two copies separated by a space: widths as untagged (6pt per glyph).
    const twice = `${text} ${text}`;
    expect(intrinsic([run(twice, { lang: 'ar-SA', langEastAsia: 'ur-PK' })], widths))
      .toEqual(intrinsic([run(twice)], widths));
    // The two-route word wrapped at 12pt paints every stretch as untagged.
    const two = fixtures.twoRoutes;
    const slots = { fontFamilyEastAsia: 'Scoped B' };
    expect(two.painted([two.run(text, { ...slots, lang: 'ar-SA', langEastAsia: 'ur-PK' })], 12, widths))
      .toEqual(two.painted([two.run(text, slots)], 12, widths));
    expect(lines([run(text, { lang: 'ar-SA', langEastAsia: 'ur-PK' })], 12, widths)).toEqual(['بب', '\u{10EC3}\u{10EC3}', 'بب']);
  });
});

// The intrinsic run merge (intrinsic-width.ts mergeCompatibleTextSegments)
// reads the applied Canvas language state, not the raw §17.3.2.20 fields:
// pieces whose applied language is the same (withheld alike, by a scoped
// route or by the oracle) merge exactly as untagged text, so a contextual
// pair across the space is charged as it is without the seam.
describe('intrinsic merge by the applied language state', () => {
  // 6pt per glyph, less 2pt for each contextual pair `x x` across a space.
  const contextual = (pair: RegExp) => ({ text, fontRoute }: { text: string; fontRoute: { lang?: string } }) => ({
    advancePt: [...text].length * (fontRoute.lang === 'admitted-narrow' ? 5 : 6) - 2 * (text.match(pair)?.length ?? 0),
    ascentPt: 8, descentPt: 2 });
  const scoped = lineFixture(() => createTextLayoutService({
    fonts: createFontResolver([
      { requestedFamily: 'Scoped A', resolvedFamily: 'Arabic Substitute', source: 'substitute', script: 'arabic' },
    ], { scriptScopedFamilies: { 'scoped a': { script: 'arabic', substituteFamilies: ['Arabic Substitute'] } } }),
    measurer: { fingerprint: 'intrinsic-scoped-contextual', namedFamiliesDraw: () => true,
      measure: contextual(/ب ب/gu) },
  }), 'Scoped A');
  let admits = false;
  const ordinary = lineFixture(() => createTextLayoutService({
    fonts: createFontResolver([{ requestedFamily: 'Face', resolvedFamily: 'Face', source: 'local' }]),
    measurer: { fingerprint: `intrinsic-ordinary-contextual-${admits}`, namedFamiliesDraw: () => admits,
      measure: contextual(/a a/gu) },
  }), 'Face');
  const plain = { kerning: null };

  it('merges scoped pieces whose Canvas language is withheld exactly as untagged', () => {
    const { run, intrinsic } = scoped;
    expect(intrinsic([run('ب', plain), run('ب بب', plain)])).toEqual([12, 28]);
    expect(intrinsic([run('ب', { ...plain, lang: 'ar' }), run('ب بب', { ...plain, lang: 'ur' })])).toEqual([12, 28]);
    expect(intrinsic([run('ب', { ...plain, lang: 'ar' }), run('ب بب', { ...plain, lang: 'ar' })])).toEqual([12, 28]);
    expect(intrinsic([run('ب', { ...plain, lang: 'ar' }), run('ب بب', plain)])).toEqual([12, 28]);
  });

  it('merges ordinary pieces whose Canvas language the oracle withholds exactly as untagged', () => {
    const { run, intrinsic } = ordinary;
    admits = false;
    expect(intrinsic([run('a', plain), run('a aa', plain)])).toEqual([12, 28]);
    expect(intrinsic([run('a', { ...plain, lang: 'sr-RS' }), run('a aa', { ...plain, lang: 'ru-RU' })])).toEqual([12, 28]);
    expect(intrinsic([run('a', { ...plain, lang: 'sr-RS' }), run('a aa', plain)])).toEqual([12, 28]);
  });

  it('keeps pieces apart whose admitted Canvas languages differ', () => {
    const { run, intrinsic } = ordinary;
    admits = true;
    try {
      // Canvas shapes one string in one `lang`: no pair crosses the seam.
      expect(intrinsic([run('a', { ...plain, lang: 'sr-RS' }), run('a aa', { ...plain, lang: 'ru-RU' })])).toEqual([12, 30]);
      // One admitted language: merged as untagged text.
      expect(intrinsic([run('a', { ...plain, lang: 'sr-RS' }), run('a aa', { ...plain, lang: 'sr-RS' })])).toEqual([12, 28]);
    } finally {
      admits = false;
    }
  });
});
