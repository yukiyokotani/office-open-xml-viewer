import { describe, expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { lineBoxHeight } from './line-breaker/line-metrics.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, SectionProps } from './types';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';

// WORD_MARK_POSITION_LINE_HEIGHT

// 12pt: ascent 11.4pt, descent 3pt, single line 14.4pt.
const FACES: Record<string, ResolvedFontMetric> = { 'mark face': {
  family: 'Mark Face', requestedFamily: 'Mark Face', sourceIdentity: 'test-resource:mark', farEastCodePage: false,
  lineHeightRatio: 1.2, designAscentRatio: 0.95, designDescentRatio: 0.25,
} };
const SECTION = {
  pageWidth: 300, pageHeight: 400, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;
type Runs = readonly Readonly<Record<string, unknown>>[];
const text = (value: string, extra: object = {}) => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 12, color: null, fontFamily: 'Mark Face', isLink: false, background: null,
  vertAlign: null, hyperlink: null, ...extra,
});
const anchor = (position?: number): Runs => [
  { type: 'anchorHost', fontSize: 12, fontFamily: 'Mark Face', bold: false, italic: false, position },
  { type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: 30, heightPt: 30,
    anchor: true, anchorXPt: 200, anchorYPt: 200, anchorXFromMargin: true, anchorYFromPara: false,
    anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'page', wrapMode: 'none', wrapSide: 'bothSides',
    distLeft: 0, distRight: 0, distTop: 0, distBottom: 0 },
];
const para = (runs: Runs, position?: number, extra: object = {}): BodyElement => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs, defaultFontSize: 12, defaultFontFamily: 'Mark Face', widowControl: false,
  paragraphMarkFontFacts: { fontFamily: 'Mark Face', fontSize: 12, ...(position === undefined ? {} : { position }) },
  ...extra,
} as unknown as BodyElement);

/** The height the first paragraph takes before the text that follows it. */
function heightPt(runs: Runs, position?: number, extra: object = {}, section: object = {}): number {
  const top = (body: BodyElement[]) => (layoutBodyModel(body, { ...SECTION, ...section } as SectionProps, canvas(), {},
    { compatibilityMode: 15 }, FACES).pages[0]!.layers.body.at(-1) as ParagraphLayout).lines[0]!.baselinePt;
  return top([para(runs, position, extra), para([text('ab')])]) - top([para([text('ab')])]);
}
const spacing = (rule: string, value: number) => ({ lineSpacing: { rule, value, explicit: true } });

describe('w:position of a paragraph mark', () => {
  it('raises the line of an empty paragraph by what the descent does not hold', () => {
    expect(heightPt([])).toBeCloseTo(14.4, 6);
    expect(heightPt([], 6)).toBeCloseTo(17.4, 6);
    expect(heightPt([], 2)).toBeCloseTo(14.4, 6);
    expect(heightPt([], -6)).toBeCloseTo(14.4, 6);
  });

  it('counts in the single line of every line rule but exact', () => {
    expect(heightPt([], 6, spacing('auto', 1.5))).toBeCloseTo(26.1, 6);
    expect(heightPt([], 6, spacing('atLeast', 10))).toBeCloseTo(17.4, 6);
    expect(heightPt([], 6, spacing('atLeast', 30))).toBeCloseTo(30, 6);
    expect(heightPt([], 6, spacing('exact', 20))).toBeCloseTo(20, 6);
  });

  it('counts in the cells of a lines grid', () => {
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    expect(heightPt([], 6, {}, grid)).toBeCloseTo(18, 6);
    expect(heightPt([], 12, {}, grid)).toBeCloseTo(36, 6);
  });

  it('counts where only the mark ends the line, and the anchor\'s own position does not', () => {
    expect(heightPt(anchor(), 6)).toBeCloseTo(17.4, 6);
    expect(heightPt(anchor(6))).toBeCloseTo(14.4, 6);
    expect(heightPt([text('\t')], 6)).toBeCloseTo(17.4, 6);
  });

  it('leaves a line of text alone', () => {
    expect(heightPt([text('ab')], 6)).toBeCloseTo(14.4, 6);
  });
});

// WORD_POSITIONED_RUN_LINE_BOX
describe('w:position shared by a whole line of text', () => {
  const other = { ...FACES['mark face']!, family: 'Deep Face', requestedFamily: 'Deep Face',
    sourceIdentity: 'test-resource:deep', lineHeightRatio: 1.35, designAscentRatio: 0.95, designDescentRatio: 0.4 };
  /** The advance of the first line and where its first text stands in it. */
  const lineOf = (runs: Runs, extra: object = {}, section: object = {}) => {
    const layout = layoutBodyModel([para(runs, undefined, extra)], { ...SECTION, ...section } as SectionProps,
      canvas(), {}, { compatibilityMode: 15 }, { ...FACES, 'deep face': other });
    const { advancePt, baselinePt, placements } = (layout.pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!;
    const first = placements.find((placement) => placement.kind === 'text')!;
    const raisedPt = first.kind === 'text' ? -first.paintOps[0]!.offset.yPt : NaN;
    return [advancePt, baselinePt - raisedPt - 20].map((value) => Math.round(value * 1000) / 1000);
  };
  const at = (position: number | undefined, extra: object = {}, section: object = {}) =>
    lineOf([text('ab', position === undefined ? {} : { position })], extra, section);

  it('adds below the text what the descent does not hold', () => {
    expect(at(undefined)).toEqual([14.4, 11.4]);
    expect(at(2)).toEqual([14.4, 11.4]);
    expect(at(6)).toEqual([17.4, 11.4]);
    expect(at(-6)).toEqual([14.4, 11.4]);
  });

  it('is not multiplied and stands below an at-least minimum', () => {
    expect(at(6, spacing('auto', 1.5))).toEqual([24.6, 11.4]);
    expect(at(6, spacing('atLeast', 10))).toEqual([17.4, 11.4]);
    expect(at(6, spacing('atLeast', 30))).toEqual([30, 24]);
  });

  it('moves the text of an exact line, which does not grow', () => {
    expect(at(undefined, spacing('exact', 20))).toEqual([20, 16]);
    expect(at(6, spacing('exact', 20))).toEqual([20, 10]);
    expect(at(-6, spacing('exact', 20))).toEqual([20, 22]);
  });

  it('counts in the cells of a lines grid', () => {
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    expect(at(6, {}, grid)).toEqual([18, 11.7]);
    expect(at(12, {}, grid)[0]).toBe(36);
  });

  it('takes the largest descent of a line of several faces', () => {
    const runs = [text('ab', { position: 6 }), text('cd', { position: 6, fontFamily: 'Deep Face' })];
    expect(lineOf(runs, spacing('auto', 1.5))).toEqual([25.5, 11.4]);
  });

  it('multiplies a numbering marker taller than the line', () => {
    const height = (ascent: number) => lineBoxHeight({ rule: 'auto', value: 1.5 }, ascent, 3, 1, undefined, false,
      0, false, undefined, undefined, { normalSinglePx: 14.4, extraPx: 6 });
    expect(height(17.4)).toBeCloseTo(27.6, 6);
    expect(height(30)).toBeCloseTo(27 * 1.5 + 6, 6);
  });

  it('moves the box of a tab with its run', () => {
    expect(lineOf([text('ab\tcd', { position: 6 })])).toEqual([17.4, 11.4]);
    expect(lineOf([text('ab', { position: 6 }), text('\t', { position: 6 }), text('cd', { position: 6 })]))
      .toEqual([17.4, 11.4]);
  });

  it('makes the line of the moved and the unmoved boxes together', () => {
    const beside = (position: number, extra: object = {}, size = 12) =>
      lineOf([text('ab'), text('cd', { position, fontSize: size })], extra);
    expect(beside(6)).toEqual([20.4, 17.4]);
    expect(beside(-6)).toEqual([20.4, 11.4]);
    expect(beside(6, spacing('auto', 1.5))).toEqual([27.6, 17.4]);
    expect(beside(6, spacing('atLeast', 30))).toEqual([30, 27]);
    expect(beside(6, spacing('exact', 20))).toEqual([20, 16]);
    // 24pt: ascent 22.8pt, descent 6pt. Lowered by 6pt it stands 16.8pt above.
    expect(beside(-6, {}, 24)).toEqual([28.8, 16.8]);
    expect(beside(6, spacing('auto', 1.5), 24)).toEqual([46.2, 28.8]);
  });
});
