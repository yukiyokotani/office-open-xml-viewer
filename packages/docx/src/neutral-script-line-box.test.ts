import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';

// Host faces of this fixture: the library fallback face of each complex
// script and the browser's generic family. The authored face is absent.
// Each face draws its own script and the script-neutral characters (spaces,
// ASCII digits and punctuation); the generic face draws everything else.
const FACES: Readonly<Record<string, { ascent: number; descent: number; gap: number; script?: RegExp }>> = {
  'Noto Sans Arabic': { ascent: 1.1, descent: 0.6, gap: 0, script: /\p{Script=Arabic}/u },
  // The Arabic face before Noto Sans Arabic in the stack; installed only
  // where a test says so (`host.naskh`).
  'Noto Naskh Arabic': { ascent: 1.2, descent: 0.65, gap: 0, script: /\p{Script=Arabic}/u },
  'Noto Sans Hebrew': { ascent: 0.95, descent: 0.45, gap: 0, script: /\p{Script=Hebrew}/u },
  'Noto Sans Thai': { ascent: 1.05, descent: 0.5, gap: 0, script: /\p{Script=Thai}/u },
  'Noto Sans Devanagari': { ascent: 1.2, descent: 0.4, gap: 0, script: /\p{Script=Devanagari}/u },
  // Shallower than the library faces above the baseline, deeper below it,
  // so a union of its box and one of theirs is taller than either.
  'sans-serif': { ascent: 0.6, descent: 0.7, gap: 0 },
  // An authored face the host has installed; it draws every cluster.
  'Present Sans 1843': { ascent: 0.85, descent: 0.3, gap: 0 },
};
const PRESENT_AUTHORED = 'Present Sans 1843';
const NEUTRAL = /^[\s\p{Script=Common}]$/u;
/** The script-neutral characters the library faces draw (Noto Naskh
 * Arabic: `naskhNeutrals`). */
const host = { neutrals: NEUTRAL as RegExp | null, naskhNeutrals: NEUTRAL as RegExp | null, naskh: false,
  /** Further scalars Noto Sans Hebrew draws. */
  hebrewExtra: null as RegExp | null,
  /** Family lists without an admitted measured line. */
  declined: null as RegExp | null,
  /** Library faces the host lacks. */
  absent: new Set<string>() };
const ownedBy = (family: string | undefined, cluster: string): boolean => {
  if (family === PRESENT_AUTHORED) return true;
  // An absent face draws nothing.
  if (family === 'Noto Naskh Arabic' && !host.naskh || family && host.absent.has(family)) return false;
  const script = family ? FACES[family]?.script : undefined;
  const neutrals = family === 'Noto Naskh Arabic' ? host.naskhNeutrals : host.neutrals;
  const extra = family === 'Noto Sans Hebrew' ? host.hebrewExtra : null;
  return !!script && [...cluster].every((scalar) => script.test(scalar) || !!neutrals?.test(scalar)
    || !!extra?.test(scalar));
};
const ownershipOf = (family: string | undefined, text: string) =>
  Array.from(new Intl.Segmenter().segment(text), ({ segment }) =>
    // A cluster whose face the proof cannot settle (core
    // nativeRouteClusterJudged): '#' here.
    ({ cluster: segment, owned: segment === '#' ? undefined : ownedBy(family, segment) }));

const familiesOf = (list: string) => list.split(',').map((entry) => entry.trim().replace(/^"(.*)"$/, '$1'));
/** The first host face of a list; `lacking` names further faces a realm's
 * Canvas does not see. */
const primaryOf = (list: string, lacking: ReadonlySet<string> = new Set()): string | undefined => familiesOf(list)
  .find((family) => family in FACES && (host.naskh || family !== 'Noto Naskh Arabic')
    && !host.absent.has(family) && !lacking.has(family));

// The sentinel ownership proof runs only in a browser: here a face owns a
// cluster when it is its script's or a script-neutral character.
vi.mock('@silurus/ooxml-core', async (load) => {
  const core = await load<typeof import('@silurus/ooxml-core')>();
  return {
    ...core,
    localFontMetricCoversText: (metric: ResolvedFontMetric, text: string) =>
      ownedBy(metric.nativeRoutePrimaryFamily?.replace(/^"(.*)"$/, '$1'), text),
    localFontMetricClusterOwnership: (metric: ResolvedFontMetric, text: string) =>
      ownershipOf(metric.nativeRoutePrimaryFamily?.replace(/^"(.*)"$/, '$1'), text),
    familyClusterOwnership: (family: string, _weight: number, _style: string, text: string) =>
      ownershipOf(family.replace(/^"(.*)"$/, '$1'), text),
  };
});

const { createLayoutServices, nativeRouteLineRequests } = await import('./layout-runtime.js');
const { layoutDocument } = await import('./document-layout.js');
const { nativeRouteGenericFirstKey, nativeRouteMetricKey } = await import('./layout/font-service.js');
const { sliceTextShapeRequest } = await import('./layout/text.js');
type ParagraphLayout = import('./layout/types.js').ParagraphLayout;
type DocxDocumentModel = import('./types.js').DocxDocumentModel;
type DocRun = import('./types.js').DocRun;

/** Canvas: every scalar advances half an em; the font box is the first host
 * face of the font string's family list. */
function hostContext(lacking?: ReadonlySet<string>): CanvasRenderingContext2D {
  let font = '10px serif';
  const ctx = {
    get font() { return font; }, set font(value: string) { font = value; },
    letterSpacing: '0px', fontKerning: 'auto',
    measureText(text: string) {
      const px = Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
      const list = font.slice(font.indexOf('px') + 2).trim();
      const face = FACES[primaryOf(list, lacking) ?? 'sans-serif']!;
      return { width: [...text].length * px / 2,
        actualBoundingBoxAscent: px * face.ascent, actualBoundingBoxDescent: px * face.descent,
        fontBoundingBoxAscent: px * face.ascent, fontBoundingBoxDescent: px * face.descent } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

function modelOf(runs: DocRun[]): DocxDocumentModel {
  const empty = { default: null, first: null, even: null };
  return {
    section: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
      marginBottom: 72, marginLeft: 72, headerDistance: 36, footerDistance: 36 },
    body: [{ type: 'paragraph', runs, alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: { rule: 'auto', value: 1 }, tabStops: [],
      defaultFontFamily: runs[0]?.type === 'text' ? (runs[0] as { fontFamily?: string }).fontFamily : undefined,
      defaultFontSize: 10, widowControl: false }],
    headers: empty, footers: empty, fontFamilyClasses: {},
  } as unknown as DocxDocumentModel;
}

/** The measured normal line of every enumerated list whose first host face
 * is a named face, and the generic-first identification of every list whose
 * generic keyword draws first, as admitDocxNativeRouteLines records them. */
function measuredRoutes(model: DocxDocumentModel) {
  const metrics: Record<string, unknown> = {};
  for (const request of nativeRouteLineRequests(model, model)) {
    const primary = primaryOf(request.familyList);
    // A list this realm did not admit (its measurement declined).
    if (!primary || host.declined?.test(request.familyList)) continue;
    if (primary === 'sans-serif') {
      metrics[nativeRouteGenericFirstKey(request.familyList, request.weight, request.style)] = Object.freeze({
        family: primary, requestedFamily: primary, weight: request.weight, style: request.style,
        nativeRoutePrimaryFamily: primary,
      });
      continue;
    }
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

/** `lacking`: faces this layout realm's Canvas does not see, beside an
 * admitted table measured where they are seen. */
function lines(runs: DocRun[], lacking?: ReadonlySet<string>) {
  const model = modelOf(runs);
  const layout = layoutDocument(model, createLayoutServices(model, {
    measureContext: hostContext(lacking), nativeRouteMetrics: measuredRoutes(model) as never,
  }));
  const paragraph = layout.pages[0]!.layers.body.find((node) => node.kind === 'paragraph') as ParagraphLayout;
  const text = runs.map((authored) => (authored as { text?: string }).text ?? '').join('');
  return paragraph.lines.map((line) => ({ advance: line.advancePt, text: text.slice(line.range.start, line.range.end) }));
}

// Advances in points of one 10pt line in each face's box.
const GENERIC = 13;
const ARABIC = 17;
/** The Arabic face's ascent over the generic face's descent. */
const ARABIC_GENERIC = 18;
const HEBREW = 14;
const THAI = 15.5;
const DEVANAGARI = 16;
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

describe('line box of the faces that paint a span in a mixed-script sequence (#2499)', () => {
  it.each([
    // `mixed`: the face's ascent over the generic face's descent.
    { name: 'Arabic', word: 'مرحبا ', box: ARABIC, mixed: ARABIC_GENERIC, only: /^[\p{Script=Arabic} ]+$/u },
    { name: 'Hebrew', word: 'שלום ', box: HEBREW, mixed: 16.5, only: /^[\p{Script=Hebrew} ]+$/u },
    { name: 'Thai', word: 'สวัสดี ', box: THAI, mixed: 17.5, only: /^[\p{Script=Thai} ]+$/u },
    { name: 'Devanagari', word: 'नमस्ते ', box: DEVANAGARI, mixed: 19, only: /^[\p{Script=Devanagari} ]+$/u },
  ])('sizes a Latin-only line by the face that paints it, beside $name', ({ word, box, mixed, only }) => {
    for (const runs of [
      [run(fill(LATIN) + fill(word) + fill(LATIN))],
      // The same sequence across adjacent runs of one formatting.
      [run(fill(LATIN)), run(fill(word)), run(fill(LATIN))],
    ]) {
      const result = lines(runs);
      expect(lineOf(result, LATIN_ONLY)).toEqual([GENERIC]);
      // A line of the script keeps the face of the script.
      expect(lineOf(result, only)).toEqual([box]);
      // A line holding both takes the taller box of the two.
      expect(Math.max(...result.map((line) => line.advance))).toBe(mixed);
    }
  });

  it('keeps the paint measurement of a span whose line box differs', () => {
    const text = 'Latin مرحبا';
    const model = modelOf([run(text)]);
    const services = createLayoutServices(model, {
      measureContext: hostContext(), nativeRouteMetrics: measuredRoutes(model) as never,
    });
    // The Latin fragment of the sequence, as the line breaker shapes it.
    const shape = services.text.shape(sliceTextShapeRequest({ text, fontSizePt: 10, measure: true,
      fonts: { ascii: 'Absent Sans 1843', highAnsi: 'Absent Sans 1843', complexScript: 'Absent Sans 1843' } }, 0, 5));
    const [latin] = shape.spans;
    // The sequence route paints it: its first host face, the Arabic face,
    // gives ascentPt/descentPt, which paint-space geometry (VML text path,
    // tate-chu-yoko compression) reads.
    expect([latin!.ascentPt, latin!.descentPt]).toEqual([11, 6]);
    expect([shape.ascentPt, shape.descentPt]).toEqual([11, 6]);
    // The face that draws its clusters gives the box a line reserves.
    expect(latin!.lineBox).toEqual({ ascentPt: 6, descentPt: 7 });
    expect(shape.lineBox).toEqual({ ascentPt: 6, descentPt: 7 });
  });

  it('matches the Latin line of a Latin-only sequence', () => {
    expect(new Set(lines([run(fill(LATIN))]).map((line) => line.advance))).toEqual(new Set([GENERIC]));
  });

  it('sizes a mixed line by its taller face', () => {
    const result = lines([run(fill(LATIN) + 'Latin words مرحبا '.repeat(8) + fill(LATIN))]);
    expect(lineOf(result, /Latin.*مرحبا|مرحبا.*Latin/su)).toEqual([ARABIC_GENERIC]);
    expect(lineOf(result, LATIN_ONLY)).toEqual([GENERIC]);
  });

  it('gives script-neutral text the box of the face that draws it', () => {
    const runs = [run(fill('مرحبا ') + fill('1234, ') + fill('مرحبا '))];
    const neutral = /^[0-9, ]+$/;
    try {
      // The Arabic face draws the digits and punctuation: its box.
      expect(lineOf(lines(runs), neutral)).toEqual([ARABIC]);
      // They fall through to the generic face: its box.
      host.neutrals = null;
      expect(lineOf(lines(runs), neutral)).toEqual([GENERIC]);
      // The Arabic face draws the digits, the generic face the comma: the
      // union of both boxes.
      host.neutrals = /[0-9 ]/;
      expect(lineOf(lines(runs), neutral)).toEqual([ARABIC_GENERIC]);
    } finally {
      host.neutrals = NEUTRAL;
    }
  });

  it('gives digits beside Latin letters the box of the face that draws them', () => {
    const runs = [run(fill('مرحبا ') + fill('A1 B2 ') + fill('مرحبا '))];
    const lettered = /^[A-Z0-9 ]+$/;
    try {
      // The Arabic face draws the digits, the generic face the letters.
      expect(lineOf(lines(runs), lettered)).toEqual([ARABIC_GENERIC]);
      // The generic face draws all of them; the spaces the Arabic face
      // draws have no ink to size.
      host.neutrals = / /;
      expect(lineOf(lines(runs), lettered)).toEqual([GENERIC]);
    } finally {
      host.neutrals = NEUTRAL;
    }
  });

  it('keeps the box of a cluster a later face draws only in part', () => {
    // In a sequence of Hebrew and Arabic the Hebrew face comes first; here
    // it draws the Arabic letter alone, not the shadda on it. A later face
    // may draw the whole cluster or only the mark: unsettled.
    const runs = [run(fill('שלום ') + fill('\u0628\u0651 ') + fill('שלום '))];
    const arabic = /^[\u0628\u0651 ]+$/u;
    try {
      host.hebrewExtra = /\u0628/u;
      expect(lineOf(lines(runs), arabic)).toEqual([HEBREW]);
      // It draws neither alone: the Arabic face draws the cluster.
      host.hebrewExtra = null;
      expect(lineOf(lines(runs), arabic)).toEqual([ARABIC]);
    } finally {
      host.hebrewExtra = null;
    }
  });

  it('passes over the Arabic face only installed one before the generic family', () => {
    // Noto Naskh Arabic installed, Noto Sans Arabic absent: the list Noto
    // Sans Arabic heads draws its generic keyword first.
    host.naskh = true;
    host.absent.add('Noto Sans Arabic');
    try {
      const result = lines([run(fill(LATIN) + fill('مرحبا ') + fill(LATIN))]);
      expect(lineOf(result, LATIN_ONLY)).toEqual([GENERIC]);
      expect(lineOf(result, /^[\p{Script=Arabic} ]+$/u)).toEqual([18.5]);
    } finally {
      host.naskh = false;
      host.absent.clear();
    }
  });

  describe('with both faces of the Arabic stack installed', () => {
    const NASKH = 18.5;
    beforeEach(() => { host.naskh = true; });
    afterEach(() => {
      host.naskh = false;
      host.neutrals = NEUTRAL;
      host.naskhNeutrals = NEUTRAL;
      host.declined = null;
    });
    it('sizes a Latin-only line by the face that paints it', () => {
      const result = lines([run(fill(LATIN) + fill('مرحبا ') + fill(LATIN))]);
      expect(lineOf(result, LATIN_ONLY)).toEqual([GENERIC]);
      expect(lineOf(result, /^[\p{Script=Arabic} ]+$/u)).toEqual([NASKH]);
    });
    it('keeps the box when what the host has of the second face is not admitted', () => {
      // No admitted line for the list Noto Sans Arabic heads: whether it
      // draws the Latin text is unsettled in every realm.
      host.declined = /^"Noto Sans Arabic"/;
      const result = lines([run(fill(LATIN) + fill('مرحبا ') + fill(LATIN))]);
      expect(lineOf(result, LATIN_ONLY)).toEqual([NASKH]);
    });
    it('keeps the box when the second face draws what the first does not', () => {
      const runs = [run(fill('مرحبا ') + fill('1234, ') + fill('مرحبا '))];
      host.naskhNeutrals = / /;
      expect(lineOf(lines(runs), /^[0-9, ]+$/)).toEqual([NASKH]);
      // Neither Arabic face draws them: the generic face's box.
      host.neutrals = / /;
      expect(lineOf(lines(runs), /^[0-9, ]+$/)).toEqual([GENERIC]);
    });
  });

  it('keeps the box where ownership is unknown', () => {
    // The fixture's proof cannot settle '#' (as for a presentation-selected
    // cluster in a browser).
    const result = lines([run(fill('مرحبا ') + fill('# ') + fill('مرحبا '))]);
    expect(lineOf(result, /^[# ]+$/u)).toEqual([ARABIC]);
  });

  it('demotes each promoted script the span lacks', () => {
    const runs = [run(fill('مرحبا ') + fill('שלום ') + fill(LATIN) + fill('สวัสดี '))];
    const result = lines(runs);
    expect(lineOf(result, /^[\p{Script=Arabic} ]+$/u)).toEqual([ARABIC]);
    expect(lineOf(result, /^[\p{Script=Hebrew} ]+$/u)).toEqual([HEBREW]);
    expect(lineOf(result, /^[\p{Script=Thai} ]+$/u)).toEqual([THAI]);
    expect(lineOf(result, LATIN_ONLY)).toEqual([GENERIC]);
  });

  it('keeps the box where the demoted route has no shared first face', () => {
    // The list without the Hebrew promotion, whose first face is the Thai
    // face, has no admitted line; a realm whose Canvas lacks the Thai face
    // would otherwise size the Latin line from the generic face, and one
    // that has it from the Thai face.
    host.declined = /^(?:(?!Hebrew)[^])*"Noto Sans Thai"(?:(?!Hebrew)[^])*, sans-serif/;
    try {
      const runs = [run(fill('שלום ') + fill(LATIN) + fill('สวัสดี '))];
      expect(lineOf(lines(runs), LATIN_ONLY)).toEqual([HEBREW]);
      expect(lineOf(lines(runs, new Set(['Noto Sans Thai'])), LATIN_ONLY)).toEqual([HEBREW]);
    } finally {
      host.declined = null;
    }
  });

  it('demotes to the generic face only where the shared table records it first', () => {
    const runs = [run(fill(LATIN) + fill('مرحبا ') + fill(LATIN))];
    // Without the generic-first record a realm may not measure the route.
    host.declined = /^(?:(?!Arabic)[^])*, sans-serif/;
    try {
      expect(lineOf(lines(runs), LATIN_ONLY)).toEqual([ARABIC]);
    } finally {
      host.declined = null;
    }
    expect(lineOf(lines(runs), LATIN_ONLY)).toEqual([GENERIC]);
  });

  it('keeps the box of an authored face present on the host', () => {
    const result = lines([run(fill(LATIN) + fill('مرحبا ') + fill('123 ') + fill(LATIN), PRESENT_AUTHORED)]);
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
