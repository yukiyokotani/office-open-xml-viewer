import { describe, expect, it, vi } from 'vitest';
// Text records the capability walk visits (it classifies every record it
// visits with this predicate).
const walkedTextRecords = vi.hoisted(() => ({ count: 0, classifiedRuns: 0, paragraphFacts: 0 }));
vi.mock('./run-language-capability.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./run-language-capability.js')>();
  return {
    ...original,
    isLanguageRunRecord: (record: Record<string, unknown>) => {
      if (record.type === 'text') walkedTextRecords.count += 1;
      return original.isLanguageRunRecord(record);
    },
    // Acquisition-side classification: one call per run, made in the
    // adapter's own iteration over a paragraph's runs; the paragraph-level
    // predicate reads no run.
    runNamesLanguage: (run: unknown) => {
      walkedTextRecords.classifiedRuns += 1;
      return original.runNamesLanguage(run);
    },
    paragraphFactsNameRunLanguage: (source: object) => {
      walkedTextRecords.paragraphFacts += 1;
      return original.paragraphFactsNameRunLanguage(source);
    },
  };
});
import { documentRenderCapabilities } from './vertical-render-capability.js';
import { layoutSourceModelAdapter, layoutSourceModelAdapterFromOwnedModel } from './layout-source-model-adapter.js';
import { paragraphFactsNameRunLanguage } from './run-language-capability.js';
import type { DocxDocumentModel } from './types.js';

const model = (value: unknown) => value as DocxDocumentModel;
const documentCarriesRunLanguage = (document: DocxDocumentModel) =>
  documentRenderCapabilities(document).carriesRunLanguage;

describe('run-language capability', () => {
  it('scans a very wide untagged model without exhausting the stack', () => {
    const body = Array.from({ length: 150_000 }, () => ({ type: 'paragraph', runs: [{ type: 'text', text: 'a' }] }));
    expect(documentCarriesRunLanguage(model({ body }))).toBe(false);
    body[149_999]!.runs.push({ type: 'text', text: 'b', lang: 'sr-rs' } as never);
    expect(documentCarriesRunLanguage(model({ body }))).toBe(true);
  });

  it('ignores x-none and tags shaping does not admit', () => {
    expect(documentCarriesRunLanguage(model({ body: [{ runs: [{ type: 'text', lang: 'x-none' }] }] }))).toBe(false);
    // A tag shaping would not admit (unmapped extlang, ill-formed) names no language here either.
    expect(documentCarriesRunLanguage(model({ body: [{ runs: [{ type: 'text', lang: 'ar-arz' }, { type: 'text', langEastAsia: 'en-a' }] }] })))
      .toBe(false);
  });

  it('takes the language of a ruby guide, in every realm', () => {
    const paragraph = (guide: Record<string, unknown>) => ({
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
      runs: [{ type: 'text', text: '漢', bold: false, italic: false, underline: false, strikethrough: false,
        fontSize: 10, color: null, fontFamily: 'Times New Roman', isLink: false,
        background: null, vertAlign: null, hyperlink: null, ruby: { text: 'a', fontSizePt: 5 },
        // §17.3.3.14 w:lid is the guide's language too; this library does not apply it.
        __typographyAcquisition: { ruby: { language: { status: 'valid', value: 'ja-jp' }, guideRuns: [{ text: 'a', ...guide }] } } }],
    });
    const document = (guide: Record<string, unknown>, vertical: boolean) => model({
      section: { pageWidth: 600, pageHeight: 600, marginTop: 0, marginRight: 0, marginBottom: 0,
        marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [paragraph(guide), ...(vertical ? [{ type: 'sectionBreak', kind: 'nextPage', textDirection: 'tbRl' }] : [])],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
    });
    // A later guide run's language draws nothing (WORD_RUBY_GUIDE_LANGUAGE).
    const later = document({}, false) as unknown as { body: [{ runs: [{ __typographyAcquisition: { ruby: { guideRuns: unknown[] } } }] }] };
    later.body[0].runs[0].__typographyAcquisition.ruby.guideRuns.push({ text: 'b', lang: 'sr-rs' });
    expect(documentCarriesRunLanguage(later as unknown as DocxDocumentModel)).toBe(false);
    for (const [guide, expected] of [
      [{ lang: 'sr-rs' }, true], [{}, false], [{ langEastAsia: 'ja-jp', langEastAsiaAutomatic: true }, false],
    ] as const) {
      // Worker: the wire model walk. Main: the model walk or, after the
      // vertical early exit, acquisition.
      expect(documentCarriesRunLanguage(document(guide, false))).toBe(expected);
      for (const vertical of [false, true]) {
        expect(layoutSourceModelAdapter(document(guide, vertical)).source.carriesRunLanguage).toBe(expected);
      }
    }
  });

  it('does not read a property named lang outside a run as a run language', () => {
    expect(documentCarriesRunLanguage(model({ body: [], fontFamilyClasses: { lang: 'roman' } }))).toBe(false);
    expect(documentCarriesRunLanguage(model({ body: [{ runs: [{ type: 'text', text: 'a', langBidi: 'ar-sa' }] }] })))
      .toBe(true);
    expect(documentCarriesRunLanguage(model({ body: [{ runs: [], paragraphMarkFontFacts: { lang: 'sr-rs' } }] })))
      .toBe(true);
    expect(documentCarriesRunLanguage(model({ body: [{ runs: [], numbering: { fontFacts: { langEastAsia: 'ja-jp' } } }] })))
      .toBe(true);
  });

  it('applies the shaping rules to script-class precedence and automatic axes', () => {
    const only = (run: Record<string, unknown>) => documentCarriesRunLanguage(model({ body: [{ runs: [{ type: 'text', ...run }] }] }));
    expect(only({ langScriptClass: '', langEastAsia: 'ja-jp', lang: 'en-us' })).toBe(false);
    expect(only({ langScriptClass: 'ja-jp' })).toBe(true);
    expect(only({ langEastAsia: 'ja-jp', langEastAsiaAutomatic: true })).toBe(false);
    expect(only({ langBidi: 'ar-sa', langBidiAutomatic: true })).toBe(false);
    expect(only({ langEastAsia: 'ja-jp', langEastAsiaAutomatic: true, lang: 'en-us' })).toBe(true);
    expect(only({ langEastAsia: 'x-none', langBidi: 'ar-arz' })).toBe(false);
    const facts = (value: Record<string, unknown>) =>
      documentCarriesRunLanguage(model({ body: [{ runs: [], paragraphMarkFontFacts: value }] }));
    expect(facts({ langScriptClass: '', langEastAsia: 'ja-jp' })).toBe(false);
    expect(facts({ langBidi: 'ar-sa', langBidiAutomatic: true })).toBe(false);
    expect(facts({ langBidi: 'ar-sa' })).toBe(true);
  });

  it('reads language properties only on runs and run facts', () => {
    let reads = 0;
    const counted = () => Object.defineProperty({ type: 'paragraph', runs: [{ type: 'image' }] }, 'lang', {
      enumerable: true, get: () => { reads += 1; return 'sr-rs'; },
    });
    const body = Array.from({ length: 100 }, counted);
    expect(documentCarriesRunLanguage(model({ body, fontFamilyClasses: { lang: 'roman' } }))).toBe(false);
    // Only the walk's own enumeration touches the value, never the predicate's keyed reads.
    expect(reads).toBe(100);
  });

  it('keeps the early vertical exit of main-thread acquisition and takes the language from acquired paragraphs', () => {
    const paragraph = (runs: unknown[]) => ({
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs, defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
    });
    const text = (extra: Record<string, unknown> = {}) => ({
      type: 'text', text: 'a', bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'Times New Roman', isLink: false,
      background: null, vertAlign: null, hyperlink: null, ...extra,
    });
    // The depth-first walk pops the last body block (the vertical section
    // transition) first, as the vertical-only walk did before languages.
    const document = (last: Record<string, unknown>) => model({
      section: { pageWidth: 600, pageHeight: 600, marginTop: 0, marginRight: 0, marginBottom: 0,
        marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [
        ...Array.from({ length: 10_000 }, () => paragraph([text()])),
        paragraph([last]),
        { type: 'sectionBreak', kind: 'nextPage', textDirection: 'tbRl' },
      ],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
    });
    const reset = () => Object.assign(walkedTextRecords, { count: 0, classifiedRuns: 0, paragraphFacts: 0 });
    reset();
    const untagged = layoutSourceModelAdapter(document(text())).source;
    expect(untagged.requiresDomVerticalGlyphLayout).toBe(true);
    expect(untagged.carriesRunLanguage).toBe(false);
    // The walker visits no text after the vertical exit, and acquisition
    // classifies each run once, as its iteration over the runs reaches it:
    // no pass over the runs beyond those made before languages.
    expect(walkedTextRecords).toEqual({ count: 0, classifiedRuns: 0, paragraphFacts: 0 });
    reset();
    const tagged = layoutSourceModelAdapter(document(text({ lang: 'sr-rs' }))).source;
    expect(tagged.requiresDomVerticalGlyphLayout).toBe(true);
    expect(tagged.carriesRunLanguage).toBe(true);
    expect(walkedTextRecords.count).toBe(0);
    expect(walkedTextRecords.classifiedRuns).toBe(1);
    // Once the fact holds, no later run is classified.
    reset();
    const first = document(text());
    (first.body[0] as unknown as { runs: unknown[] }).runs = [text({ langBidi: 'ar-sa' }), text()];
    expect(layoutSourceModelAdapter(first).source.carriesRunLanguage).toBe(true);
    expect(walkedTextRecords).toEqual({ count: 0, classifiedRuns: 1, paragraphFacts: 0 });
    // A caller that already holds both facts (the render worker) makes no
    // classification at all: the acquisition iteration is the one before languages.
    reset();
    expect(layoutSourceModelAdapterFromOwnedModel(document(text()), document(text()),
      { requiresDomVerticalGlyphLayout: true, carriesRunLanguage: false }).source.carriesRunLanguage).toBe(false);
    expect(walkedTextRecords).toEqual({ count: 0, classifiedRuns: 0, paragraphFacts: 0 });
    // The paragraph-level predicate reads the mark and numbering facts, never the runs.
    const guarded = Object.defineProperty({ paragraphMarkFontFacts: null, numbering: null }, 'runs', {
      get: () => { throw new Error('runs read'); },
    });
    expect(paragraphFactsNameRunLanguage(guarded)).toBe(false);
  });

  it('takes the language of a formatted note separator mark after the early vertical exit', () => {
    const paragraph = (extra: Record<string, unknown> = {}) => ({
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs: [], defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false, ...extra,
    });
    const document = (mark: Record<string, unknown> | undefined, vertical: boolean) => model({
      section: { pageWidth: 600, pageHeight: 600, marginTop: 0, marginRight: 0, marginBottom: 0,
        marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [paragraph(), ...(vertical ? [{ type: 'sectionBreak', kind: 'nextPage', textDirection: 'tbRl' }] : [])],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
      __noteLayoutSettings: {
        footnoteSeparator: 'short', footnoteContinuationSeparator: 'full',
        footnoteSeparatorParagraph: paragraph(mark ? { paragraphMarkFontFacts: mark } : {}),
      },
    });
    const carries = (mark: Record<string, unknown> | undefined, vertical: boolean) =>
      layoutSourceModelAdapter(document(mark, vertical)).source.carriesRunLanguage;
    // The horizontal control and the vertical case agree.
    expect(carries({ fontSize: 10, lang: 'sr-rs' }, false)).toBe(true);
    expect(carries({ fontSize: 10, lang: 'sr-rs' }, true)).toBe(true);
    expect(carries({ fontSize: 10 }, true)).toBe(false);
    expect(carries(undefined, true)).toBe(false);
  });

  it('agrees across main horizontal, main vertical exit and worker when an inline picture placeholder holds the only language', () => {
    const paragraph = (runs: unknown[]) => ({
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs, defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
    });
    const placeholder = (facts: Record<string, unknown>) => ({
      type: 'unavailableDrawing', resourceKind: 'image', widthPt: 24, heightPt: 12,
      __inlineObjectFontFacts: { fontSize: 10, ...facts },
    });
    const document = (facts: Record<string, unknown>, vertical: boolean) => model({
      section: { pageWidth: 600, pageHeight: 600, marginTop: 0, marginRight: 0, marginBottom: 0,
        marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [paragraph([placeholder(facts)]),
        ...(vertical ? [{ type: 'sectionBreak', kind: 'nextPage', textDirection: 'tbRl' }] : [])],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
    });
    for (const [facts, expected] of [[{ lang: 'sr-rs' }, true], [{}, false]] as const) {
      // Worker: the wire model walk, then the adapter given that answer.
      const worker = documentRenderCapabilities(document(facts, false), { stopOnVerticalLayout: true });
      expect(worker.carriesRunLanguage).toBe(expected);
      expect(layoutSourceModelAdapterFromOwnedModel(document(facts, false), document(facts, false),
        worker as { requiresDomVerticalGlyphLayout: boolean; carriesRunLanguage: boolean }).source.carriesRunLanguage)
        .toBe(expected);
      // Main horizontal: the normalized model walk misses the sidecar; acquisition reads it.
      expect(layoutSourceModelAdapter(document(facts, false)).source.carriesRunLanguage).toBe(expected);
      // Main after the vertical early exit.
      const vertical = layoutSourceModelAdapter(document(facts, true)).source;
      expect(vertical.requiresDomVerticalGlyphLayout).toBe(true);
      expect(vertical.carriesRunLanguage).toBe(expected);
    }
    // An untagged placeholder enters no classifier.
    Object.assign(walkedTextRecords, { count: 0, classifiedRuns: 0, paragraphFacts: 0 });
    layoutSourceModelAdapter(document({}, true));
    expect(walkedTextRecords.classifiedRuns).toBe(0);
  });
});
