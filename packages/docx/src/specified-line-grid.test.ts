import { describe, expect, it } from 'vitest';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, DocSettings, DocxDocumentModel, LineSpacing, SectionProps } from './types';

// The height of a line with authored spacing and the place of its text in it
// (ECMA-376 §17.3.1.33, §17.18.48, §17.6.5; WORD_GRID_SPECIFIED_LINE_CELLS,
// WORD_AT_LEAST_LINE_LEADING_BEFORE).

// Single line 1.2 em: 10 pt fits one 18 pt cell, 20 pt takes two.
const ASCENT = 0.95, DESCENT = 0.25;
const FACE: ResolvedFontMetric = {
  family: 'Own Face', requestedFamily: 'Own Face', sourceIdentity: 'test-resource:own-face',
  farEastCodePage: false, lineHeightRatio: ASCENT + DESCENT, designAscentRatio: ASCENT, designDescentRatio: DESCENT,
};

function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = (): number => Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText: (text: string) => ({
      width: [...text].length * px() * 0.5,
      fontBoundingBoxAscent: px() * ASCENT, fontBoundingBoxDescent: px() * DESCENT,
      actualBoundingBoxAscent: px() * ASCENT, actualBoundingBoxDescent: px() * DESCENT,
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

const TOP = 20;
const SECTION = {
  pageWidth: 300, pageHeight: 400, marginTop: TOP, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;
const GRID = { ...SECTION, docGridType: 'lines', docGridLinePitch: 18 } as SectionProps;

type Run = DocParagraph['runs'][number];
const run = (text: string, fontSize: number, extra: object = {}): Run => ({
  type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize, color: null, fontFamily: 'Own Face', isLink: false, background: null,
  vertAlign: null, hyperlink: null, ...extra,
} as Run);
const para = (runs: Run[], lineSpacing: LineSpacing | null, markSize: number, extra: object = {}): BodyElement => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing, numbering: null, tabStops: [],
  runs, defaultFontSize: markSize, defaultFontFamily: 'Own Face', widowControl: false,
  paragraphMarkFontFacts: { fontFamily: 'Own Face', fontSize: markSize }, ...extra,
} as unknown as BodyElement);
const authored = (rule: LineSpacing['rule'], value: number): LineSpacing => ({ rule, value, explicit: true });

function lines(element: BodyElement, section: SectionProps, compatibilityMode = 15) {
  const layout = layoutBodyModel([element], section, measureContext(), {}, { compatibilityMode }, { 'own face': FACE });
  return (layout.pages[0]!.layers.body[0] as ParagraphLayout).lines;
}
/** The height of an empty paragraph: how far it moves the text after it. */
function emptyHeight(size: number, spacing: LineSpacing, compatibilityMode = 15): number {
  const [first, second] = [[], [para([], spacing, size)]].map((before) => {
    const layout = layoutBodyModel([...before, para([run('ab', 10)], null, 10)], GRID, measureContext(), {},
      { compatibilityMode }, { 'own face': FACE });
    return (layout.pages[0]!.layers.body.at(-1) as ParagraphLayout).lines[0]!.baselinePt;
  });
  return second! - first!;
}
/** A line whose mark has another size, which no earlier class admits. */
const textLine = (size: number, spacing: LineSpacing, section: SectionProps, mode?: number, runs = [run('ab', size)]) =>
  lines(para(runs, spacing, size === 10 ? 20 : 10), section, mode)[0]!;

describe('a line with authored spacing on a line grid', () => {
  it.each([12, 14, 15])('is never lower than the whole cells of its single line in mode %s', (mode) => {
    for (const [size, spacing, advance] of [
      [10, authored('auto', 1.5), 27], [20, authored('auto', 1.5), 36], [20, authored('auto', 2.5), 45],
      [10, authored('auto', 0.25), 18], [20, authored('auto', 0.25), 36],
      [10, authored('atLeast', 18), 18], [20, authored('atLeast', 5), 36],
      [10, authored('atLeast', 25), 25], [20, authored('atLeast', 40), 40],
    ] as const) {
      expect(textLine(size, spacing, GRID, mode).advancePt).toBeCloseTo(advance, 6);
      expect(emptyHeight(size, spacing, mode)).toBeCloseTo(advance, 6);
    }
  });

  it('keeps the natural height of what stands taller than the East Asian text\'s cells', () => {
    const tall = { height: 28 * 1.2, runs: [run('漢', 10), run('ab', 28)] };
    const object = { height: 54, runs: [run('漢', 10), { type: 'image', imagePath: 'word/media/a.png',
      mimeType: 'image/png', widthPt: 40, heightPt: 54, anchor: false } as unknown as Run] };
    for (const { height, runs } of [tall, object]) {
      for (const spacing of [authored('auto', 1.15), authored('atLeast', 18), authored('atLeast', -5)]) {
        expect(textLine(10, spacing, GRID, 15, runs).advancePt).toBeGreaterThanOrEqual(height);
      }
    }
    expect(textLine(10, authored('auto', 1.15), GRID, 15, tall.runs).advancePt).toBeCloseTo(tall.height, 6);
    // The space a larger minimum adds lies above that height, not above the cells.
    const line = textLine(10, authored('atLeast', 40), GRID, 15, tall.runs);
    expect(line.advancePt).toBeCloseTo(40, 6);
    expect(line.baselinePt - TOP).toBeCloseTo(40 - 28 * DESCENT, 6);
  });

  it('takes a line with ruby off the grid too under a minimum of zero', () => {
    const ruby = run('ab', 10, { ruby: { text: 'cd', fontSizePt: 5 } });
    const zero = authored('atLeast', 0);
    const line = textLine(10, zero, GRID, 15, [ruby]);
    expect(line.advancePt).toBeCloseTo(textLine(10, zero, SECTION, 15, [ruby]).advancePt, 6);
    expect(line.advancePt).toBeGreaterThan(textLine(10, zero, GRID).advancePt);
  });

  it('leaves the grid under an atLeast minimum of zero', () => {
    for (const size of [10, 20]) {
      expect(textLine(size, authored('atLeast', 0), GRID).advancePt).toBeCloseTo(size * 1.2, 6);
      expect(emptyHeight(size, authored('atLeast', 0))).toBeCloseTo(size * 1.2, 6);
    }
  });

  it('leaves a negative atLeast value, which was not measured, at one pitch or the natural height', () => {
    for (const [size, advance] of [[10, 18], [20, 24]] as const) {
      expect(textLine(size, authored('atLeast', -5), GRID).advancePt).toBeCloseTo(advance, 6);
    }
  });

  it('centres the text in the cells and in the pitch multiple', () => {
    for (const [spacing, advance] of [[authored('auto', 1.5), 36], [authored('atLeast', 18), 36], [authored('auto', 2.5), 45]] as const) {
      expect(textLine(20, spacing, GRID).baselinePt - TOP).toBeCloseTo((advance - 24) / 2 + 19, 6);
    }
  });
});

// Yu Mincho's single line is 1.673 em: 1.3 times its box, by its code pages.
describe('Latin text in a Far East face on a line grid', () => {
  it.each([[14, 20, 40], [20, 20, 40], [30, 20, 60], [10.5, 18, 18], [11, 18, 36]])('takes whole cells of its single line at %s pt on a %s pt grid', (size, pitch, advance) => {
    const wide: ResolvedFontMetric = { ...FACE, farEastCodePage: true, lineHeightRatio: 1.673 };
    const line = (spacing: LineSpacing | null, section: SectionProps) => (layoutBodyModel([para([run('ab', size)], spacing, size)],
      section, measureContext(), {}, { compatibilityMode: 15 }, { 'own face': wide }).pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!;
    const grid = { ...GRID, docGridLinePitch: pitch } as SectionProps;
    for (const spacing of [null, authored('auto', 1), authored('atLeast', 5)]) {
      expect(line(spacing, grid).advancePt).toBeCloseTo(advance, 6);
    }
    expect(line(null, SECTION).advancePt).toBeCloseTo(size * 1.673, 6);
  });
});

// useFELayout counts a Latin line's cells as East Asian text's are. Here the
// face has no line data: only its measured box (1.2 em) is known.
describe('a Latin line with authored spacing under useFELayout', () => {
  /** @param charset the font table's `w:charset` of the drawn face */
  function advance(text: string, size: number, spacing: LineSpacing, charset?: string, localMetrics?: Record<string, ResolvedFontMetric>): number {
    const none = { default: null, first: null, even: null };
    const model = { section: GRID, headers: none, footers: none, footnotes: [], endnotes: [], fontFamilyClasses: {},
      settings: { compatibilityMode: 15, useFeLayout: true },
      ...(charset ? { fontFamilyCharsets: { 'Own Face': charset } } : {}),
      body: [para(text ? [run(text, size, { fontFamilyEastAsia: 'Other Face', fontHint: 'eastAsia' })] : [], spacing, size), para([run('ab', 10)], null, 10)],
    } as unknown as DocxDocumentModel;
    const layout = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext(),
      ...(localMetrics ? { localMetrics } : {}) }), { currentDateMs: 0 });
    const [first, next] = layout.pages[0]!.layers.body as ParagraphLayout[];
    return text ? first!.lines[0]!.advancePt : next!.flowBounds.yPt - first!.flowBounds.yPt;
  }
  const cases = [[44, authored('auto', 3.5), 63, 72], [14, authored('auto', 1.67), 30.06, 36],
    [14, authored('atLeast', 18), 18, 36], [20, authored('atLeast', 0), 24, 26]] as const;

  it('counts the cells of the face\'s own measured line', () => {
    for (const [size, spacing, expected] of cases) {
      expect(advance('ab', size, spacing)).toBeCloseTo(expected, 6);
      expect(advance('ab', size, spacing, '00')).toBeCloseTo(expected, 6);
    }
  });

  it('keeps the East Asian single line of East Asian text and of Far East faces', () => {
    for (const [size, spacing, , expected] of cases) {
      expect(advance('漢', size, spacing)).toBeCloseTo(expected, 6);
      expect(advance('ab', size, spacing, '80')).toBeCloseTo(expected, 6);
    }
  });

  it('leaves the taller line of the East Asian face to Far East faces, by the code pages of the face too', () => {
    const other: ResolvedFontMetric = { ...FACE, family: 'Other Face', requestedFamily: 'Other Face',
      sourceIdentity: 'test-resource:other-face', farEastCodePage: true, lineHeightRatio: 1.6, designAscentRatio: 1.3, designDescentRatio: 0.3 };
    const height = (farEastCodePage: boolean): number =>
      advance('ab', 14, authored('atLeast', 18), undefined, { 'own face': { ...FACE, farEastCodePage }, 'other face': other });
    // 14 pt: one cell for 16.8 pt, two for 22.4 pt.
    expect(height(false)).toBeCloseTo(18, 6);
    expect(height(true)).toBeCloseTo(36, 6);
  });

  it('counts the cells of an empty paragraph\'s mark in the same way', () => {
    for (const [size, spacing, own, farEast] of cases) {
      expect(advance('', size, spacing)).toBeCloseTo(own, 6);
      expect(advance('', size, spacing, '80')).toBeCloseTo(farEast, 6);
    }
  });
});

describe('the space an atLeast minimum adds', () => {
  it.each([12, 14, 15])('lies above the single line off the grid in mode %s', (mode) => {
    const line = textLine(10, authored('atLeast', 18), SECTION, mode);
    expect(line.advancePt).toBeCloseTo(18, 6);
    expect(line.baselinePt - TOP).toBeCloseTo(18 - 2.5, 6);
  });

  it('lies above the whole cells on the grid', () => {
    const line = textLine(10, authored('atLeast', 25), GRID);
    expect(line.advancePt).toBeCloseTo(25, 6);
    // 12pt of text centred in the lower 18pt.
    expect(line.baselinePt - TOP).toBeCloseTo(25 - 3 - 2.5, 6);
  });

  it('lies above decorated, mixed-size and tab-separated text alike', () => {
    for (const runs of [[run('ab', 10, { bold: true })], [run('ab', 10), run('cd', 6)], [run('ab\tcd', 10)]]) {
      expect(textLine(10, authored('atLeast', 30), SECTION, 15, runs).baselinePt - TOP).toBeCloseTo(30 - 2.5, 6);
    }
  });

  it('is absent where the text is taller than the minimum', () => {
    const line = textLine(20, authored('atLeast', 18), SECTION);
    expect(line.advancePt).toBeCloseTo(24, 6);
    expect(line.baselinePt - TOP).toBeCloseTo(19, 6);
  });

  // Unmeasured or measured otherwise: each keeps the text centred in the line.
  it('leaves turned, float-conditioned and LibreOffice lines centred', () => {
    const minimum = authored('atLeast', 18);
    const offset = (line: ParagraphLayout['lines'][number]) => line.baselinePt - line.bounds.yPt;
    const centred = (18 - 12) / 2 + 9.5;
    // An upright section off the grid has its own rule (WORD_VERTICAL_LINE_CENTRED_BOX).
    expect(offset(textLine(10, authored('atLeast', 25), { ...GRID, textDirection: 'tbRl' } as SectionProps))).toBeCloseTo(12.5, 6);

    const turned = { type: 'table', colWidths: [100], borders: {}, cellMarginTop: 0, cellMarginBottom: 0,
      cellMarginLeft: 0, cellMarginRight: 0, jc: 'left', rows: [{ isHeader: false, rowHeight: 60, rowHeightRule: 'exact',
        cells: [{ content: [para([run('ab', 10)], minimum, 20)], colSpan: 1, vMerge: null, borders: {},
          background: null, vAlign: 'top', widthPt: 100, textDirection: 'btLr' }] }] } as unknown as BodyElement;
    const found: ParagraphLayout[] = [];
    const seek = (value: unknown): void => {
      if (value === null || typeof value !== 'object') return;
      if ((value as { kind?: string }).kind === 'paragraph') { found.push(value as ParagraphLayout); return; }
      Object.values(value).forEach(seek);
    };
    seek(layoutBodyModel([turned], SECTION, measureContext(), {}, { compatibilityMode: 15 }, { 'own face': FACE }).pages[0]!.layers.body);
    expect(offset(found[0]!.lines[0]!)).toBeCloseTo(centred, 6);

    const float = { type: 'image', imagePath: 'word/media/a.png', mimeType: 'image/png', widthPt: 80, heightPt: 60,
      anchor: true, anchorXPt: 80, anchorYPt: 0, anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'margin',
      anchorYFromPara: false, wrapMode: 'square', wrapSide: 'bothSides' } as unknown as Run;
    expect(offset(textLine(10, minimum, SECTION, 15, [run('ab', 10), float]))).toBeCloseTo(centred, 6);

    const libre = layoutBodyModel([para([run('ab', 10)], minimum, 20)], SECTION, measureContext(), {},
      { __libreOfficeLineBoxes: true } as unknown as DocSettings, { 'own face': FACE });
    expect(offset((libre.pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!)).toBeCloseTo(centred, 6);
  });

  it('is absent where the paragraph mark makes a line of tabs taller than the minimum', () => {
    const line = textLine(10, authored('atLeast', 18), GRID, 15, [run('\t', 10)]);
    expect(line.advancePt).toBeCloseTo(36, 6);
    expect(line.baselinePt - TOP).toBeCloseTo((36 - 24) / 2 + 19, 6);
  });

  it('lies above a line without ruby beside a line that has it', () => {
    const ruby = run('ab', 10, { ruby: { text: 'cd', fontSizePt: 5 } });
    const base = lines(para([ruby, { type: 'break', breakType: 'line' } as Run, run('ef', 10)], authored('atLeast', 40), 10), SECTION);
    const last = base.at(-1)!;
    expect(last.baselinePt - (base[0]!.advancePt + TOP)).toBeCloseTo(40 - 10 * DESCENT, 6);
  });
});
