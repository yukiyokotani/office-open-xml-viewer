import { describe, expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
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
