import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';

// Host faces of this fixture: the library fallback face of each complex
// script and the browser's generic family. The authored face and the library
// Latin face are absent. Each face draws its own script and the
// script-neutral characters (spaces, ASCII digits and punctuation); the
// generic face draws everything else.
const FACES: Readonly<Record<string, { ascent: number; descent: number; gap: number; script?: RegExp }>> = {
  'Noto Sans Arabic': { ascent: 1.1, descent: 0.6, gap: 0, script: /\p{Script=Arabic}/u },
  // The Arabic face before Noto Sans Arabic in its group; installed only
  // where a test says so (`host.naskh`).
  'Noto Naskh Arabic': { ascent: 1.2, descent: 0.65, gap: 0, script: /\p{Script=Arabic}/u },
  'Noto Sans Hebrew': { ascent: 0.95, descent: 0.45, gap: 0, script: /\p{Script=Hebrew}/u },
  'Noto Sans Thai': { ascent: 1.05, descent: 0.5, gap: 0, script: /\p{Script=Thai}/u },
  'Noto Sans Devanagari': { ascent: 1.2, descent: 0.4, gap: 0, script: /\p{Script=Devanagari}/u },
  'sans-serif': { ascent: 0.6, descent: 0.7, gap: 0 },
  // An authored face the host has installed; it draws every cluster.
  'Present Sans 1843': { ascent: 0.85, descent: 0.3, gap: 0 },
};
const PRESENT_AUTHORED = 'Present Sans 1843';
const HEBREW_FACE = 'Noto Sans Hebrew';
const ARABIC_FACE = 'Noto Sans Arabic';
const NEUTRAL = /^[\s\p{Script=Common}]$/u;
const host = {
  /** The script-neutral characters a face draws, where not all of them. */
  neutrals: new Map<string, RegExp | null>(),
  /** Further scalars Noto Sans Hebrew draws. */
  hebrewExtra: null as RegExp | null,
  naskh: false,
  /** Family lists without an admitted measured line. */
  declined: null as ((list: string) => boolean) | null,
};
const ownedBy = (family: string | undefined, cluster: string): boolean => {
  if (family === PRESENT_AUTHORED) return true;
  const script = family ? FACES[family]?.script : undefined;
  const neutrals = family && host.neutrals.has(family) ? host.neutrals.get(family) : NEUTRAL;
  const extra = family === HEBREW_FACE ? host.hebrewExtra : null;
  if (!script) return false;
  // A script's face draws the combining marks on its own letters.
  const lettered = [...cluster].some((scalar) => script.test(scalar));
  return [...cluster].every((scalar) => script.test(scalar) || (lettered && /\p{Script=Inherited}/u.test(scalar))
    || !!neutrals?.test(scalar) || !!extra?.test(scalar));
};
const ownershipOf = (family: string | undefined, text: string) =>
  Array.from(new Intl.Segmenter().segment(text), ({ segment }) =>
    // A cluster whose face the proof cannot settle (core
    // nativeRouteClusterEvidence): '#' here.
    ({ cluster: segment, owned: segment === '#' ? undefined : ownedBy(family, segment) }));

const familiesOf = (list: string) => list.split(',').map((entry) => entry.trim().replace(/^"(.*)"$/, '$1'));
/** The first host face of a list; `lacking` names faces a realm's Canvas
 * does not see. */
const primaryOf = (list: string, lacking: ReadonlySet<string> = new Set()): string | undefined => familiesOf(list)
  .find((family) => family in FACES && (host.naskh || family !== 'Noto Naskh Arabic') && !lacking.has(family));
/** The families a list names ahead of its generic keyword. */
const aheadOfGeneric = (list: string) => familiesOf(list).slice(0, familiesOf(list).indexOf('sans-serif'));

// The sentinel ownership proof runs only in a browser: here a face owns a
// cluster when it is its script's or a script-neutral character. Every
// layout realm of a test reads the same proof.
vi.mock('@silurus/ooxml-core', async (load) => {
  const core = await load<typeof import('@silurus/ooxml-core')>();
  return {
    ...core,
    localFontMetricCoversText: (metric: ResolvedFontMetric, text: string) =>
      ownedBy(metric.nativeRoutePrimaryFamily?.replace(/^"(.*)"$/, '$1'), text),
    localFontMetricClusterOwnership: (metric: ResolvedFontMetric, text: string) =>
      ownershipOf(metric.nativeRoutePrimaryFamily?.replace(/^"(.*)"$/, '$1'), text),
  };
});

const { createLayoutServices, nativeRouteLineRequests } = await import('./layout-runtime.js');
const { layoutDocument } = await import('./document-layout.js');
const { nativeRouteMetricKey } = await import('./layout/font-service.js');
const { sliceTextShapeRequest } = await import('./layout/text.js');
type ParagraphLayout = import('./layout/types.js').ParagraphLayout;
type DocxDocumentModel = import('./types.js').DocxDocumentModel;
type DocRun = import('./types.js').DocRun;

/** Canvas: every scalar advances half an em; the font box is the first host
 * face of the font string's family list. `realm` describes a layout realm
 * whose Canvas differs where the admitted table does not bind it: faces it
 * does not see (`lacking`), and another box for the generic family. */
interface Realm {
  readonly lacking?: ReadonlySet<string>;
  readonly generic?: { ascent: number; descent: number };
}
function hostContext(realm: Realm = {}): CanvasRenderingContext2D {
  let font = '10px serif';
  const ctx = {
    get font() { return font; }, set font(value: string) { font = value; },
    letterSpacing: '0px', fontKerning: 'auto',
    measureText(text: string) {
      const px = Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
      const list = font.slice(font.indexOf('px') + 2).trim();
      const primary = primaryOf(list, realm.lacking) ?? 'sans-serif';
      const face = primary === 'sans-serif' && realm.generic ? realm.generic : FACES[primary]!;
      return { width: [...text].length * px / 2,
        actualBoundingBoxAscent: px * face.ascent, actualBoundingBoxDescent: px * face.descent,
        fontBoundingBoxAscent: px * face.ascent, fontBoundingBoxDescent: px * face.descent } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

/** An absent authored face the font table records with a Japanese charset:
 * its stack promotes the Arabic faces ahead of the other scripts' faces. */
const ABSENT_JAPANESE = 'Absent Mincho 1843';

function modelOf(runs: DocRun[]): DocxDocumentModel {
  const empty = { default: null, first: null, even: null };
  return {
    section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
      marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
    body: [{ type: 'paragraph', runs, alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: { rule: 'auto', value: 1 }, tabStops: [],
      defaultFontFamily: runs[0]?.type === 'text' ? (runs[0] as { fontFamily?: string }).fontFamily : undefined,
      defaultFontSize: 10, widowControl: false }],
    headers: empty, footers: empty, fontFamilyClasses: {}, fontFamilyCharsets: { [ABSENT_JAPANESE]: '80' },
  } as unknown as DocxDocumentModel;
}

/** The admitted table: the measured normal line of every enumerated list
 * whose first host face is a named face (admitDocxNativeRouteLines). A list
 * whose generic keyword draws first has none. */
function measuredRoutes(model: DocxDocumentModel) {
  const metrics: Record<string, unknown> = {};
  for (const request of nativeRouteLineRequests(model, model)) {
    const primary = primaryOf(request.familyList);
    if (!primary || primary === 'sans-serif' || host.declined?.(request.familyList)) continue;
    const face = FACES[primary]!;
    metrics[nativeRouteMetricKey(request.familyList, request.weight, request.style)] = Object.freeze({
      family: primary, requestedFamily: primary, weight: request.weight, style: request.style,
      requiresGlyphCoverage: true, nativeRoutePrimaryFamily: JSON.stringify(primary),
      lineHeightRatio: face.ascent + face.gap + face.descent,
      designAscentRatio: face.ascent + face.gap, designDescentRatio: face.descent, lineGapRatio: face.gap,
      normalAscentRatio: face.ascent, normalDescentRatio: face.descent, normalLineGapRatio: face.gap,
    });
  }
  return metrics;
}

const run = (text: string, family = 'Absent Sans 1843'): DocRun => ({ type: 'text', text, fontFamily: family,
  fontSize: 10, bold: false, italic: false, underline: false, strikethrough: false, color: null } as DocRun);

function lines(runs: DocRun[], realm?: Realm) {
  const model = modelOf(runs);
  const layout = layoutDocument(model, createLayoutServices(model, {
    measureContext: hostContext(realm), nativeRouteMetrics: measuredRoutes(model) as never,
  }));
  const paragraph = layout.pages[0]!.layers.body.find((node) => node.kind === 'paragraph') as ParagraphLayout;
  const text = runs.map((authored) => (authored as { text?: string }).text ?? '').join('');
  return paragraph.lines.map((line) => ({ advance: line.advancePt, text: text.slice(line.range.start, line.range.end) }));
}

// Advances in points of one 10pt line in each face's box.
const ARABIC = 17;
const HEBREW = 14;
const PRESENT = 11.5;

/** At least one whole line (93 scalars at half an em in 468pt) of `word`. */
const fill = (word: string) => word.repeat(Math.ceil(200 / [...word].length));
const LATIN = 'Latin words ';
const lineOf = (result: ReturnType<typeof lines>, pattern: RegExp) => {
  const matching = result.filter((line) => pattern.test(line.text.trim()));
  expect(matching.length).toBeGreaterThan(0);
  return [...new Set(matching.map((line) => line.advance))];
};
const LATIN_ONLY = /^[A-Za-z ]+$/;
const ARABIC_ONLY = /^[\p{Script=Arabic} ]+$/u;
const HEBREW_ONLY = /^[\p{Script=Hebrew} ]+$/u;
const NEUTRAL_ONLY = /^[0-9, ]+$/;
const SCRIPTS = {
  arabic: { word: 'مرحبا ', face: ARABIC_FACE, only: ARABIC_ONLY },
  hebrew: { word: 'שלום ', face: HEBREW_FACE, only: HEBREW_ONLY },
  thai: { word: 'สวัสดี ', face: 'Noto Sans Thai', only: /^[\p{Script=Thai} ]+$/u },
  devanagari: { word: 'नमस्ते ', face: 'Noto Sans Devanagari', only: /^[\p{Script=Devanagari} ]+$/u },
} as const;
/** The advance of a 10pt line of `script` in a sequence whose paint route's
 * first host face is that of `first`: the script's words take their own
 * face's box; the spaces between left-to-right words are another span (the
 * ASCII slot), which the first face draws and sizes. */
const lineIn = (first: keyof typeof SCRIPTS, script: keyof typeof SCRIPTS) => {
  const [a, b] = [FACES[SCRIPTS[first].face]!, FACES[SCRIPTS[script].face]!];
  // A space between right-to-left words belongs to their span.
  if (script === 'arabic' || script === 'hebrew') return 10 * (b.ascent + b.descent);
  return 10 * (Math.max(a.ascent, b.ascent) + Math.max(a.descent, b.descent));
};
/** A sequence of Hebrew and Arabic with lines of `word` between them: the
 * Hebrew face is the first host face of its paint route. */
const besideHebrewAndArabic = (word: string) =>
  [run(fill(SCRIPTS.hebrew.word) + fill(word) + fill(SCRIPTS.arabic.word))];

describe('line box of the face that paints a span in a mixed-script sequence (#2499)', () => {
  afterEach(() => {
    host.neutrals.clear();
    host.naskh = false;
    host.hebrewExtra = null;
    host.declined = null;
  });

  // The route of a sequence promotes its scripts' faces in the stack's
  // order: the first of each pair below is the first host face.
  it.each([
    ['hebrew', 'arabic'], ['hebrew', 'thai'], ['hebrew', 'devanagari'], ['thai', 'devanagari'],
    ['thai', 'arabic'], ['devanagari', 'arabic'],
  ] as const)('sizes the words of the later script by their own face (%s, %s)', (first, later) => {
    for (const runs of [
      [run(fill(SCRIPTS[first].word) + fill(SCRIPTS[later].word) + fill(SCRIPTS[first].word))],
      // The same sequence across adjacent runs of one formatting.
      [run(fill(SCRIPTS[first].word)), run(fill(SCRIPTS[later].word)), run(fill(SCRIPTS[first].word))],
    ]) {
      const result = lines(runs);
      expect(lineIn(first, later)).not.toBe(lineIn(first, first));
      expect(lineOf(result, SCRIPTS[later].only)).toEqual([lineIn(first, later)]);
      expect(lineOf(result, SCRIPTS[first].only)).toEqual([lineIn(first, first)]);
    }
  });

  it('undoes one promotion at a time until a face draws the words', () => {
    const result = lines([run(Object.values(SCRIPTS).map(({ word }) => fill(word)).join(''))]);
    for (const script of ['hebrew', 'thai', 'devanagari', 'arabic'] as const) {
      expect(lineOf(result, SCRIPTS[script].only)).toEqual([lineIn('hebrew', script)]);
    }
  });

  it('matches the line of a sequence of that script alone', () => {
    expect(new Set(lines([run(fill(SCRIPTS.arabic.word))]).map((line) => line.advance))).toEqual(new Set([ARABIC]));
  });

  it('keeps the paint measurement of a span whose line box differs, in every realm', () => {
    const text = 'שלום مرحبا';
    const model = modelOf([run(text)]);
    const table = measuredRoutes(model);
    // Two layout realms given one admitted table; the Canvas of the second
    // does not see the Arabic face.
    const [seen, unseen] = [{}, { lacking: new Set([ARABIC_FACE]) }].map((realm) => {
      const services = createLayoutServices(model, { measureContext: hostContext(realm), nativeRouteMetrics: table as never });
      // The Arabic fragment of the sequence, as the line breaker shapes it.
      return services.text.shape(sliceTextShapeRequest({ text, fontSizePt: 10, measure: true,
        fonts: { ascii: 'Absent Sans 1843', highAnsi: 'Absent Sans 1843', complexScript: 'Absent Sans 1843' } }, 5, 10));
    });
    for (const shape of [seen!, unseen!]) {
      // The sequence route paints it: its first host face, the Hebrew face,
      // gives ascentPt/descentPt, which paint-space geometry (VML text path,
      // tate-chu-yoko compression) reads.
      expect([shape.spans[0]!.ascentPt, shape.spans[0]!.descentPt]).toEqual([9.5, 4.5]);
      expect([shape.ascentPt, shape.descentPt]).toEqual([9.5, 4.5]);
      // The box a line reserves is the admitted line of the face that draws
      // the clusters, whatever this realm's Canvas measures for its list.
      expect(shape.spans[0]!.lineBox).toEqual({ ascentPt: 11, descentPt: 6 });
      expect(shape.lineBox).toEqual({ ascentPt: 11, descentPt: 6 });
    }
  });

  it('lays out the same lines in two realms given one admitted table', () => {
    const runs = [run(Object.values(SCRIPTS).map(({ word }) => fill(word)).join('') + fill('1234, ') + fill(LATIN))];
    host.neutrals.set(HEBREW_FACE, null);
    const everywhere = lines(runs);
    // Realms that agree on the paint route's first face (the admitted line
    // every realm verified) and differ in what the table does not bind.
    for (const realm of [
      { lacking: new Set([ARABIC_FACE]) }, { lacking: new Set(['Noto Sans Thai', 'Noto Sans Devanagari']) },
      { generic: { ascent: 0.9, descent: 0.2 } },
    ]) expect(lines(runs, realm)).toEqual(everywhere);
  });

  it('decides the box for the text without its language seams', () => {
    // Stretches of one slot naming different §17.3.2.20 languages: a realm
    // that applies them paints two spans, one that cannot paints one. The
    // slot holds both scripts in either, so no span's box leaves the paint
    // route's.
    const text = 'אבمرحبا';
    const model = modelOf([{ ...run('אב'), langBidi: 'he-il' }, { ...run('مرحبا'), langBidi: 'ar-sa' }] as DocRun[]);
    const spans = [false, true].map((languages) => createLayoutServices(model, {
      measureContext: hostContext(), nativeRouteMetrics: measuredRoutes(model) as never,
      ...(languages ? { namedFamilyOracle: { sentinelsApply: true, available: true, draws: () => true } } : {}),
    }).text.shape({ text, fontSizePt: 10, measure: true, complexScript: true, substituteContext: { text, offset: 0 },
      languageRanges: [{ end: 2, complexScriptLanguage: 'he-il' }, { end: 7, complexScriptLanguage: 'ar-sa' }],
      fonts: { ascii: 'Absent Sans 1843', highAnsi: 'Absent Sans 1843', complexScript: 'Absent Sans 1843' } }).spans);
    expect(spans.map((realm) => realm.map((span) => [span.text, span.fontRoute.lang]))).toEqual([
      [[text, undefined]], [['אב', 'he-il'], ['مرحبا', 'ar-sa']],
    ]);
    for (const realm of spans) for (const span of realm) expect(span.lineBoxFont ?? span.lineBox).toBeUndefined();
  });

  it('keeps the box where the list without the promotion draws its generic keyword first', () => {
    // No face is named ahead of the generic keyword once the one promoted
    // script is undone: that list has no admitted line.
    for (const [script, { word }] of Object.entries(SCRIPTS) as [keyof typeof SCRIPTS, { word: string }][]) {
      expect(lineOf(lines([run(fill(LATIN) + fill(word) + fill(LATIN))]), LATIN_ONLY)).toEqual([lineIn(script, script)]);
    }
    // Neither does the list reached after both promotions are undone; the
    // box stays the paint route's, not the Arabic face's.
    expect(lineOf(lines(besideHebrewAndArabic(LATIN)), LATIN_ONLY)).toEqual([HEBREW]);
  });

  it('keeps the box where the list without the promotion has no admitted line', () => {
    host.declined = (list) => primaryOf(list) === ARABIC_FACE && !aheadOfGeneric(list).includes(HEBREW_FACE);
    const runs = [run(fill(SCRIPTS.hebrew.word) + fill(SCRIPTS.arabic.word))];
    expect(lineOf(lines(runs), ARABIC_ONLY)).toEqual([HEBREW]);
    // Whatever the Canvas of a realm measures for that list.
    expect(lineOf(lines(runs, { lacking: new Set([ARABIC_FACE]) }), ARABIC_ONLY)).toEqual([HEBREW]);
  });

  it('gives script-neutral text the box of the face that draws it', () => {
    const runs = besideHebrewAndArabic('1234, ');
    // The first face draws the digits and punctuation: its box.
    expect(lineOf(lines(runs), NEUTRAL_ONLY)).toEqual([HEBREW]);
    // It draws none of them and the Arabic face all: the Arabic box.
    host.neutrals.set(HEBREW_FACE, null);
    expect(lineOf(lines(runs), NEUTRAL_ONLY)).toEqual([ARABIC]);
    // The spaces it draws have no ink to size.
    host.neutrals.set(HEBREW_FACE, / /);
    expect(lineOf(lines(runs), NEUTRAL_ONLY)).toEqual([ARABIC]);
  });

  it('keeps the box of a face that draws part of the line', () => {
    const runs = besideHebrewAndArabic('1234, ');
    // The first face draws the digits, a later face the comma.
    host.neutrals.set(HEBREW_FACE, /[0-9 ]/);
    expect(lineOf(lines(runs), NEUTRAL_ONLY)).toEqual([HEBREW]);
    // The first face draws none; the Arabic face only the digits.
    host.neutrals.set(HEBREW_FACE, null);
    host.neutrals.set(ARABIC_FACE, /[0-9 ]/);
    expect(lineOf(lines(runs), NEUTRAL_ONLY)).toEqual([HEBREW]);
    // No named face draws them.
    host.neutrals.set(ARABIC_FACE, null);
    expect(lineOf(lines(runs), NEUTRAL_ONLY)).toEqual([HEBREW]);
  });

  it('keeps the box where ownership is unknown', () => {
    host.neutrals.set(HEBREW_FACE, null);
    // The fixture's proof cannot settle '#' (as for a presentation-selected
    // cluster in a browser); it settles '1'.
    expect(lineOf(lines(besideHebrewAndArabic('# ')), /^[# ]+$/u)).toEqual([HEBREW]);
    expect(lineOf(lines(besideHebrewAndArabic('1 ')), /^[1 ]+$/u)).toEqual([ARABIC]);
  });

  it('keeps the box of a cluster a later face draws only in part', () => {
    // The Hebrew face draws the Arabic letter alone, not the shadda on it. A
    // later face may draw the whole cluster or only the mark: unsettled.
    const runs = [run(fill(SCRIPTS.hebrew.word) + fill('\u0628\u0651 ') + fill(SCRIPTS.hebrew.word))];
    const arabic = /^[\u0628\u0651 ]+$/u;
    host.hebrewExtra = /\u0628/u;
    expect(lineOf(lines(runs), arabic)).toEqual([HEBREW]);
    // It draws neither alone: the Arabic face draws the cluster.
    host.hebrewExtra = null;
    expect(lineOf(lines(runs), arabic)).toEqual([ARABIC]);
  });

  it('keeps the box where the script\'s other face stays ahead of the generic keyword', () => {
    const runs = [run(fill(SCRIPTS.arabic.word) + fill(SCRIPTS.hebrew.word) + fill(SCRIPTS.arabic.word),
      ABSENT_JAPANESE)];
    // A face of the Far East class reserves 1.3 times the measured box.
    const farEast = (result: ReturnType<typeof lines>, only: RegExp) =>
      lineOf(result, only).map((advance) => Math.round(advance / 1.3 * 1e6) / 1e6);
    // The Arabic face is the only host face of its group, ahead of the
    // Hebrew face: a Hebrew line takes the Hebrew box.
    expect(farEast(lines(runs), ARABIC_ONLY)).toEqual([ARABIC]);
    expect(farEast(lines(runs), HEBREW_ONLY)).toEqual([HEBREW]);
    // Noto Naskh Arabic is first, and Noto Sans Arabic follows it ahead of
    // the Hebrew face: nothing shared says it draws none of the line, which
    // keeps the paint route's Canvas box (Noto Naskh Arabic's).
    host.naskh = true;
    expect(lineOf(lines(runs), HEBREW_ONLY)).toEqual([18.5]);
  });

  it('keeps the box of an authored face present on the host', () => {
    const result = lines([run(fill(LATIN) + fill(SCRIPTS.hebrew.word) + fill(SCRIPTS.arabic.word) + fill('123 '),
      PRESENT_AUTHORED)]);
    expect([...new Set(result.map((line) => line.advance))]).toEqual([PRESENT]);
  });

  it('requests every list a line box takes', () => {
    const runs = [run(fill('مرحبا ') + fill('שלום ') + fill(LATIN) + fill('สวัสดี ') + fill('नमस्ते '))];
    const model = modelOf(runs);
    const enumerated = new Set(nativeRouteLineRequests(model, model)
      .map((request) => nativeRouteMetricKey(request.familyList, request.weight, request.style)));
    const services = createLayoutServices(model, {
      measureContext: hostContext(), nativeRouteMetrics: measuredRoutes(model) as never,
    });
    const text = (runs[0] as { text: string }).text;
    const boxes = new Set<string>();
    for (const word of text.split(' ').filter(Boolean)) {
      const shaped = services.text.shape({ text: word, fontSizePt: 10,
        fonts: { ascii: 'Absent Sans 1843', highAnsi: 'Absent Sans 1843', eastAsia: 'Absent Sans 1843',
          complexScript: 'Absent Sans 1843' },
        weight: 400, style: 'normal', substituteContext: { text, offset: text.indexOf(word) } } as never);
      for (const span of shaped.spans) {
        if (span.lineBoxFont) boxes.add(nativeRouteMetricKey(span.lineBoxFont.route.familyList, 400, 'normal'));
      }
    }
    expect(boxes.size).toBeGreaterThan(0);
    for (const key of boxes) expect(enumerated).toContain(key);
    // Independently of what layout reached: the list of every subset of the
    // sequence's complex scripts, in either text slot.
    const probes = ['ب', 'א', 'ก', 'क'];
    for (let subset = 1; subset < 1 << probes.length; subset += 1) {
      const probe = probes.filter((_, bit) => subset & (1 << bit)).join('');
      for (const slot of ['ascii', 'complexScript'] as const) {
        const resolved = services.text.resolve({ text: probe, fonts: { ascii: 'Absent Sans 1843',
          complexScript: 'Absent Sans 1843' }, slot, weight: 400, style: 'normal' });
        expect(enumerated).toContain(nativeRouteMetricKey(resolved.route.familyList, 400, 'normal'));
      }
    }
  });
});
