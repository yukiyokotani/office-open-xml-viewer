import { compatProfile } from './test-support/compat-environment.test-support.js';
import { describe, expect, it } from 'vitest';
import { DEFAULT_KINSOKU_RULES, graphemeClusterOffsets } from '@silurus/ooxml-core';
import {
  buildSegments,
  layoutLines,
  segAdvanceWidth,
  type LayoutSeg,
  type LayoutTextSeg,
  type LineLayoutEnvironment,
} from './line-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { LayoutServices } from './layout/types.js';
import { mergeCompatibleTextSegments } from './layout/intrinsic-width.js';
import {
  WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH,
  wordBalancedRunSpacingClass,
  wordBalancedRunSpacingEmWide,
} from './layout/line-compatibility.js';
import type { DocRun, DocxDocumentModel } from './types.js';

// WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH: under §17.15.3.3 a double-width
// character takes the §17.3.2.35 run spacing twice. The synthetic faces
// below are told apart only by their measured advances (no font names reach
// a decision): "Em Face" draws every kana one em wide, "Proportional Face"
// draws kana narrower than the em.
const EM = 10;

function measureContext(): CanvasRenderingContext2D {
  const context = {
    font: '',
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText(text: string) {
      const proportional = context.font.includes('Proportional Face');
      const width = [...text].reduce((sum, character) => {
        const codePoint = character.codePointAt(0)!;
        if (codePoint >= 0x3041 && codePoint <= 0x30ff) return sum + (proportional ? 7 : EM);
        if (character === 'α') return sum + 6; // proportional Greek
        if (character === 'Ω') return sum + EM; // em-wide Greek
        if (codePoint >= 0x2000 && codePoint <= 0x2fff) return sum + EM;
        if (codePoint >= 0x4e00 && codePoint <= 0x9fff) return sum + EM;
        if (codePoint >= 0xff01 && codePoint <= 0xff5e) return sum + 6; // proportional full-width forms
        return sum + 5;
      }, 0);
      return {
        width,
        actualBoundingBoxAscent: 8,
        actualBoundingBoxDescent: 2,
        fontBoundingBoxAscent: 8,
        fontBoundingBoxDescent: 2,
      } as TextMetrics;
    },
  };
  return context as unknown as CanvasRenderingContext2D;
}

// Host font coverage (TextLayoutService.namedFamilyDrawsCluster, core
// NamedFamilyOracle.drawsCluster): the two East Asian faces draw every
// cluster; "Test Latin" draws no kana or other East Asian character (code
// points from U+3000), which then fall back to a face outside the route.
const covers = (familyList: string, cluster: string) => /Em Face|Proportional Face/u.test(familyList)
  || (familyList.includes('Test Latin') && cluster.codePointAt(0)! < 0x3000);

/** Layout services whose text service judges coverage with `draws`. */
function coveredServices(
  context: CanvasRenderingContext2D = measureContext(),
  draws: (familyList: string, cluster: string) => boolean = covers,
): LayoutServices {
  const base = createLayoutServices(model(), { measureContext: context });
  return {
    ...base,
    text: {
      ...base.text,
      namedFamilyDrawsCluster: (request) => draws(request.fontRoute.familyList, request.text),
    },
  };
}

function model(): DocxDocumentModel {
  return {
    section: {},
    body: [],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as unknown as DocxDocumentModel;
}

function textRun(text: string, charSpacing: number, eastAsia = 'Em Face', extra: object = {}): DocRun {
  return {
    type: 'text',
    text,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontSize: EM,
    color: null,
    fontFamily: 'Test Latin',
    fontFamilyEastAsia: eastAsia,
    fontHint: 'eastAsia',
    charSpacing,
    isLink: false,
    background: null,
    vertAlign: null,
    ...extra,
  } as unknown as DocRun;
}

function environment(enabled: boolean, extra: Partial<LineLayoutEnvironment> = {}): LineLayoutEnvironment {
  return {
    pageIndex: 0,
    totalPages: 1,
    compat: compatProfile({ balanceSingleByteDoubleByteWidth: enabled }),
    layoutServices: coveredServices(),
    autoSpaceDE: false,
    autoSpaceDN: false,
    horizontalLineFlow: true,
    ...extra,
  };
}

/** Each grapheme cluster of the text segments with the spacing after it:
 * the segment's uniform `charSpacing` plus its per-cluster adjustment
 * (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH adds the second spacing there).
 * Clusters of equal spacing in a row are joined, so a run reads as parts. */
function clusterSpacing(segments: readonly LayoutSeg[]): [string, number | undefined][] {
  const parts: [string, number | undefined][] = [];
  for (const segment of segments) {
    if (!('text' in segment)) continue;
    const bounds = [0, ...graphemeClusterOffsets(segment.text), segment.text.length];
    for (let index = 0; index + 1 < bounds.length; index += 1) {
      const end = bounds[index + 1]!;
      const extra = (segment.punctuationCompressions ?? [])
        .filter((entry) => entry.end === end).reduce((sum, entry) => sum + entry.adjustmentPt, 0);
      const pitch = segment.charSpacing === undefined && extra === 0 ? undefined : (segment.charSpacing ?? 0) + extra;
      const grapheme = segment.text.slice(bounds[index], end);
      const last = parts.at(-1);
      if (last && last[1] === pitch && index > 0) last[0] += grapheme;
      else parts.push([grapheme, pitch]);
    }
  }
  return parts;
}

function spacing(runs: readonly DocRun[], enabled = true, extra: Partial<LineLayoutEnvironment> = {}): [string, number | undefined][] {
  return clusterSpacing(buildSegments(runs, environment(enabled, extra)));
}

describe('WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH', () => {
  it('records the Windows Word sweep as its evidence', () => {
    expect(WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH.evidence).toEqual({
      kind: 'office-observation',
      syntheticFixtureId: 'balance-run-spacing-character-class-sweep',
      application: 'Microsoft Word',
      version: '16.0.20625',
      platform: 'Windows',
    });
  });

  it('classifies the measured inventory', () => {
    const kind = (character: string) => wordBalancedRunSpacingClass(character.codePointAt(0)!);
    // Always double: ideographs, full-width forms, CJK brackets, U+30FB.
    for (const character of ['永', '仝', 'Ａ', '，', '．', '（', '￥', '「', '】', '・', '゛', 'ㇰ', '｟']) {
      expect(kind(character), character).toBe('double');
    }
    // Double only for an em-wide glyph in an em-kana face.
    for (const character of ['あ', 'ア', 'ー', '、', '。', '　', '々', 'Ω', 'α', 'Я', '─', '→', '※', '—', '‘', '①', 'Ⅲ', '㈱', '㎜', '㐂', '﨑', '𠮷']) {
      expect(kind(character), character).toBe('em-glyph');
    }
    // Single: Latin-1 and other Latin letters, half-width kana, ASCII, U+FF60.
    for (const character of ['A', '1', ' ', '±', '§', '¢', 'Š', '€', 'ｱ', '｠']) {
      expect(kind(character), character).toBe('single');
    }
    // None: the unmodelled U+2010/2020/2021 (issue #2621) and unmeasured ones.
    for (const character of ['‐', '†', '‡', '−', '＂', '가']) {
      expect(kind(character), character).toBeUndefined();
    }
  });

  it('judges one em within half a 2048-unit font unit', () => {
    expect(wordBalancedRunSpacingEmWide(10.5, 10.5)).toBe(true);
    expect(wordBalancedRunSpacingEmWide(10.5 * 2049.5 / 2048, 10.5)).toBe(false);
    expect(wordBalancedRunSpacingEmWide(10.5 * 2074 / 2048, 10.5)).toBe(false);
    expect(wordBalancedRunSpacingEmWide(5.25, 10.5)).toBe(false);
  });

  it('doubles the spacing of ideographs and keeps it single for ASCII', () => {
    expect(spacing([textRun('永永', -0.2), textRun('AB', -0.2, 'Em Face', { fontHint: undefined })])).toEqual([
      ['永永', -0.4],
      ['AB', -0.2],
    ]);
  });

  it('doubles kana only in a face whose kana are all one em wide', () => {
    expect(spacing([textRun('あい', 1)])).toEqual([['あい', 2]]);
    expect(spacing([textRun('あい', 1, 'Proportional Face')])).toEqual([['あい', 1]]);
    // Ideographs and full-width forms double in either face, at any advance.
    expect(spacing([textRun('永Ａ', 1, 'Proportional Face')])).toEqual([['永Ａ', 2]]);
  });

  it('judges symbols by their own glyph in an em-kana face', () => {
    expect(spacing([textRun('ΩαΩ', 1)])).toEqual([
      ['Ω', 2],
      ['α', 1],
      ['Ω', 2],
    ]);
  });

  it('judges a glyph by its own face, not by kana another face draws', () => {
    // "Test Latin" draws the em dash one em wide and no kana: the kana that
    // the route measures one em wide are drawn by a fallback face, so the em
    // dash's face has no em-wide kana and keeps one spacing.
    const latin = (text: string) => textRun(text, 1, 'Test Latin', { fontHint: undefined });
    expect(spacing([latin('Text\u2014text')])).toEqual([['Text', 1], ['\u2014', 1], ['text', 1]]);
    expect(spacing([textRun('\u3042', 1, 'Test Latin')])).toEqual([['\u3042', 1]]);
    // Drawn by an East Asian face whose kana are one em wide, it doubles.
    expect(spacing([textRun('\u2014', 1)])).toEqual([['\u2014', 2]]);
    // Without host coverage no face is established: single spacing.
    expect(spacing([textRun('\u3042\u2014', 1)], true, {
      layoutServices: coveredServices(measureContext(), () => false),
    })).toEqual([['\u3042\u2014', 1]]);
  });

  it('judges a face by the kana it draws, when only part of it is loaded', () => {
    // A served face is loaded in parts: "Em Face" lacks two rare kana here,
    // which a later family or a fallback face outside the route draws.
    const rare = /[\u30ee\u30f5]/u;
    const partly = (faces: RegExp) => ({
      layoutServices: coveredServices(measureContext(), (list, text) => faces.test(list) && !rare.test(text)),
    });
    expect(spacing([textRun('\u3042\u2014', 1)], true, partly(/Em Face/u))).toEqual([['\u3042\u2014', 2]]);
    expect(spacing([textRun('\u3042', 1, 'Proportional Face')], true, partly(/Proportional Face/u)))
      .toEqual([['\u3042', 1]]);
    // The kana it lacks says nothing about it.
    expect(spacing([textRun('\u30ee', 1)], true, partly(/Em Face/u))).toEqual([['\u30ee', 1]]);
  });

  it('does not take a proportional face for an em-wide one by a kana of one em', () => {
    // The first kana of this face is one em wide, the others are narrower.
    const context = measureContext();
    const measureText = context.measureText.bind(context);
    context.measureText = (text: string) => ({ ...measureText(text),
      width: measureText(text).width + 3 * [...text].filter((character) => character === '\u3042').length });
    const services = { layoutServices: coveredServices(context) };
    expect(spacing([textRun('\u3042\u3044\u2014', 1, 'Proportional Face')], true, services))
      .toEqual([['\u3042\u3044\u2014', 1]]);
  });

  it('judges each face once per service, not once per paragraph', () => {
    const base = coveredServices();
    let measured = 0;
    const services: LayoutServices = {
      ...base,
      text: {
        ...base.text,
        routeAdvancePt: (request) => {
          measured += 1;
          return base.text.routeAdvancePt!(request);
        },
      },
    };
    const paragraph = () => spacing([textRun('\u3042\u3089\u304b\u3058\u3081', 1)], true, { layoutServices: services });
    expect(paragraph()).toEqual([['\u3042\u3089\u304b\u3058\u3081', 2]]);
    const first = measured;
    for (let index = 0; index < 50; index += 1) paragraph();
    expect(measured).toBe(first);
  });

  it('keeps U+2010, U+2020 and U+2021 at single spacing (issue #2621)', () => {
    expect(spacing([textRun('永‐†‡永', 1)])).toEqual([
      ['永', 2],
      ['‐†‡', 1],
      ['永', 2],
    ]);
  });

  it('changes nothing without the setting, without spacing or in vertical text', () => {
    expect(spacing([textRun('永あ', 1)], false)).toEqual([['永あ', 1]]);
    expect(spacing([textRun('永あ', 0)])).toEqual([['永あ', 0]]);
    expect(spacing([textRun('永あ', 1)], true, { verticalCJK: true, horizontalLineFlow: undefined })).toEqual([['永あ', 1]]);
  });

  it('judges a symbol by the face that draws it, whatever was judged before', () => {
    // Ω takes the hAnsi face here (no eastAsia hint); the East Asian face
    // the run also names never draws it. One shared service sees both runs.
    const services = coveredServices();
    const shared = (eastAsia: string) => spacing(
      [textRun('Ω', 1, eastAsia, { fontFamily: 'Em Face', fontHint: undefined })],
      true, { layoutServices: services },
    );
    expect(shared('Proportional Face')).toEqual([['Ω', 2]]);
    expect(shared('Em Face')).toEqual([['Ω', 2]]);
    // An em-wide glyph in a face with proportional kana keeps one spacing.
    expect(spacing([textRun('Ω', 1, 'Em Face', { fontFamily: 'Proportional Face', fontHint: undefined })]))
      .toEqual([['Ω', 1]]);
  });

  it('measures each distinct grapheme of a long run once', () => {
    const context = measureContext();
    const measured: number[] = [];
    const counting = {
      get font() { return context.font; },
      set font(value: string) { context.font = value; },
      get letterSpacing() { return context.letterSpacing; },
      set letterSpacing(value: string) { context.letterSpacing = value; },
      get fontKerning() { return context.fontKerning; },
      set fontKerning(value: CanvasFontKerning) { context.fontKerning = value; },
      measureText(text: string) {
        measured.push(text.length);
        return context.measureText(text);
      },
    } as unknown as CanvasRenderingContext2D;
    const units = (length: number) => {
      measured.length = 0;
      const services = coveredServices(counting);
      expect(spacing([textRun('あい'.repeat(length / 2), 1)], true, { layoutServices: services }))
        .toEqual([['あい'.repeat(length / 2), 2]]);
      return measured.reduce((sum, count) => sum + count, 0);
    };
    // Linear in the run: four times the text costs at most about four times
    // the measured UTF-16 units (the fixed kana probe aside).
    const short = units(1000);
    const long = units(4000);
    expect(long).toBeLessThan(5 * short);
  });

  it('keeps single spacing in vertical text, in the automatic gap too', () => {
    const gapAndSpacing = (extra: Partial<LineLayoutEnvironment>) => buildSegments(
      [textRun('永', 1), textRun('H', 1, 'Em Face', { fontHint: undefined })],
      environment(true, { autoSpaceDE: true, ...extra }),
    ).filter((segment): segment is LayoutTextSeg => 'text' in segment)
      .map((segment) => [segment.text, clusterSpacing([segment])[0]![1], segment.autoSpaceBeforePt]);
    // A vertical section, an upright and a rotated vertical frame.
    for (const extra of [
      { verticalCJK: true, horizontalLineFlow: undefined },
      { verticalFrameLines: 'upright' as const, horizontalLineFlow: undefined },
      { verticalFrameLines: 'rotated' as const, horizontalLineFlow: undefined },
    ]) {
      expect(gapAndSpacing(extra), JSON.stringify(extra)).toEqual([['永', 1, undefined], ['H', 1, 2.75]]);
    }
    // Horizontal lines double both.
    expect(gapAndSpacing({})).toEqual([['永', 2, undefined], ['H', 1, 3]]);
  });

  it('measures the doubled spacing after every double-width character', () => {
    const [segment] = buildSegments([textRun('永永永', 1)], environment(true))
      .filter((candidate): candidate is LayoutTextSeg => 'text' in candidate);
    expect(segAdvanceWidth(segment!, 30, undefined, 1)).toBe(36);
  });

  it('counts the spacing after the line\'s last character in line fitting', () => {
    const lineTexts = (width: number) => layoutLines(
      measureContext(),
      buildSegments([textRun('永'.repeat(4), 1)], environment(true))
        .filter((segment): segment is LayoutTextSeg => 'text' in segment),
      width, 0, 1, [], undefined, {}, 0, DEFAULT_KINSOKU_RULES, undefined, 36, width, false,
    ).map((line) => line.segments
      .filter((segment): segment is LayoutTextSeg => 'text' in segment)
      .map((segment) => segment.text).join(''));
    // Four ideographs of 10pt with 2pt after each: 48pt.
    expect(lineTexts(48)).toEqual(['永永永永']);
    expect(lineTexts(47.9)).toEqual(['永永永', '永']);
  });

  it('adds a quarter of the grid delta and the spacing of the character before it to the automatic gap', () => {
    const runs = [textRun('永', 1), textRun('H', 2, 'Em Face', { fontHint: undefined })];
    const gap = (enabled: boolean, extra: Partial<LineLayoutEnvironment> = {}, latinFirst = false) => buildSegments(
      latinFirst ? [...runs].reverse() : runs,
      environment(enabled, { autoSpaceDE: true, ...extra }),
    ).filter((segment): segment is LayoutTextSeg => 'text' in segment)
      .map((segment) => segment.autoSpaceBeforePt);
    // (10 + 2 * 1) / 4 and (10 - 0.5 + 2 * 1) / 4; without the setting the
    // spacing counts once.
    expect(gap(true)).toEqual([undefined, 3]);
    expect(gap(true, { linesAndCharsDeltaPt: -0.5 })).toEqual([undefined, 2.875]);
    expect(gap(false, { linesAndCharsDeltaPt: -0.5 })).toEqual([undefined, 2.625]);
    // After a Latin letter: (10 + 2 * 2) / 4 and (10 + 2) / 4.
    expect(gap(true, {}, true)).toEqual([undefined, 3.5]);
    expect(gap(false, {}, true)).toEqual([undefined, 3]);
  });

  it('gives single-width characters half of the charSpace of a linesAndChars grid', () => {
    // WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA, by the same classes. Every
    // run is ten characters long.
    const grid = { type: 'linesAndChars', linePitchPt: 12, charSpacePt: -1 };
    const width = (text: string, charSpacing = 0, face = 'Em Face', enabled = true, covered = true, extra: Record<string, unknown> = {}) => {
      const segments = buildSegments([textRun(text, charSpacing, face, extra)], environment(enabled, {
        linesAndCharsDeltaPt: -1,
        ...(covered ? {} : { layoutServices: coveredServices(measureContext(), () => false) }),
      })).filter((segment): segment is LayoutTextSeg => 'text' in segment);
      const context = measureContext();
      context.font = face;
      return segments.reduce((sum, segment) =>
        sum + segAdvanceWidth(segment, context.measureText(segment.text).width, grid, 1), 0);
    };
    // Kana of 7 pt beside ideographs of 10 pt, and kana one em wide.
    expect(width('永永永永永あいあいあ', 0, 'Proportional Face')).toBeCloseTo(5 * 9 + 5 * 6.5, 6);
    expect(width('永永永永永あいあいあ')).toBeCloseTo(10 * 9, 6);
    // With run spacing the double-width ones take it twice.
    expect(width('永永永永永あいあいあ', 2, 'Proportional Face')).toBeCloseTo(5 * 13 + 5 * 8.5, 6);
    // Without the setting every character takes the whole.
    expect(width('永永永永永あいあいあ', 0, 'Proportional Face', false)).toBeCloseTo(5 * 9 + 5 * 6, 6);
    // A circled digit one em wide follows the kana of its face.
    expect(width('永①永')).toBeCloseTo(3 * 9, 6);
    expect(width('永①永', 0, 'Proportional Face')).toBeCloseTo(2 * 9 + 9.5, 6);
    // Latin-1 and half-width kana take half in every face.
    expect(width('永±ｱ')).toBeCloseTo(9 + 2 * 4.5, 6);
    // A half-width voicing mark is a character of its own (ｶ and ﾞ).
    expect(width('永ｶﾞ')).toBeCloseTo(9 + 2 * 4.5, 6);
    // Where no family of the route is known to draw them, the kana keep the
    // whole.
    expect(width('永あ', 0, 'Em Face', true, false)).toBeCloseTo(2 * 9, 6);
    // Latin text of the high-ANSI slot takes half, its dash as well: the
    // face that draws them has no kana.
    expect(width('é—é', 0, 'Test Latin', true, true, { fontHint: undefined, fontFamilyEastAsia: 'Test Latin' }))
      .toBeCloseTo(2 * 4.5 + 9.5, 6);
  });

  it('merges the adjustments of compatible runs for AutoFit sizing in linear time', () => {
    // Every run is one ideograph with its own second-spacing entry; the
    // intrinsic probe merges them all into one piece.
    const segments = (count: number) => buildSegments(
      Array.from({ length: count }, (_, index) => textRun('永', 1, 'Em Face', { color: index % 2 ? 'FF0000' : '0000FF' })),
      environment(true),
    );
    const time = (count: number) => {
      const built = segments(count);
      const start = performance.now();
      const merged = mergeCompatibleTextSegments(built, undefined);
      const elapsed = performance.now() - start;
      const [piece] = merged.filter((segment): segment is LayoutTextSeg => 'text' in segment);
      expect(merged).toHaveLength(1);
      expect(piece!.punctuationCompressions).toHaveLength(count);
      expect(piece!.punctuationCompressions!.at(-1)).toEqual({ end: count, adjustmentPt: 1 });
      return elapsed;
    };
    time(1000);
    const small = Math.min(time(4000), time(4000));
    const large = Math.min(time(32000), time(32000));
    // Eight times the runs: linear work about eight times, quadratic 64.
    expect(large / small).toBeLessThan(24);
  }, 120_000);

  it('judges no glyph for the automatic gap of a run without spacing', () => {
    // The gap's spacing term is zero, so the kana probe is never measured.
    const context = measureContext();
    const measured: string[] = [];
    const counting = {
      get font() { return context.font; },
      set font(value: string) { context.font = value; },
      get letterSpacing() { return context.letterSpacing; },
      set letterSpacing(value: string) { context.letterSpacing = value; },
      get fontKerning() { return context.fontKerning; },
      set fontKerning(value: CanvasFontKerning) { context.fontKerning = value; },
      measureText(text: string) {
        measured.push(text);
        return context.measureText(text);
      },
    } as unknown as CanvasRenderingContext2D;
    const segments = buildSegments(
      [textRun('あ', 0), textRun('A', 0, 'Em Face', { fontHint: undefined })],
      environment(true, { autoSpaceDE: true, layoutServices: coveredServices(counting) }),
    ).filter((segment): segment is LayoutTextSeg => 'text' in segment);
    expect(segments.map((segment) => segment.autoSpaceBeforePt)).toEqual([undefined, 2.5]);
    expect(measured.filter((text) => text.length > 20)).toEqual([]);
  });
});
