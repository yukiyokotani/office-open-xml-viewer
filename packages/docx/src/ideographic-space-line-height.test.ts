import { describe, expect, it } from 'vitest';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import type { ParagraphLayout } from './layout/types.js';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';

// WORD_IDEOGRAPHIC_SPACE_LINE_HEIGHT

const face = (family: string, lineHeightRatio: number, farEastCodePage: boolean): ResolvedFontMetric => ({
  family, requestedFamily: family, sourceIdentity: `test-resource:${family}`, farEastCodePage,
  lineHeightRatio, designAscentRatio: lineHeightRatio - 0.2, designDescentRatio: 0.2,
});
const FACES = {
  'latin face': face('Latin Face', 1.15, false),
  'east asian face': face('East Asian Face', 1.3, true),
};
const SECTION = {
  pageWidth: 300, pageHeight: 400, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;

type Run = DocParagraph['runs'][number];
const text = (value: string, fontSize = 12): Run => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize, color: null, fontFamily: 'Latin Face', fontFamilyEastAsia: 'East Asian Face', isLink: false,
  background: null, vertAlign: null, hyperlink: null,
} as Run);
const para = (runs: Run[]): BodyElement => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs, defaultFontSize: 12, defaultFontFamily: 'Latin Face', defaultFontFamilyEastAsia: 'East Asian Face',
  widowControl: false, paragraphMarkFontFacts: { fontFamily: 'Latin Face', fontSize: 12 },
} as unknown as BodyElement);

/** The height the first paragraph takes before the text that follows it. */
function heightPt(runs: Run[], section: object = {}): number {
  const top = (body: BodyElement[]) => (layoutBodyModel(body, { ...SECTION, ...section } as SectionProps, canvas(), {},
    { compatibilityMode: 15 }, FACES).pages[0]!.layers.body.at(-1) as ParagraphLayout).lines[0]!.baselinePt;
  return top([para(runs), para([text('ab')])]) - top([para([text('ab')])]);
}

describe('an ideographic space on a line', () => {
  it.each(['ab\u3000cd', '\u3000ab', 'ab\u3000', '\u3000\tab', '\t\u3000ab'])('adds nothing to the Latin line %j', (value) => {
    expect(heightPt([text(value)])).toBeCloseTo(13.8, 6);
    expect(heightPt([text('\u3000', 8), text(value)])).toBeCloseTo(13.8, 6);
  });

  it('adds nothing to any line of a wrapped paragraph', () => {
    const words = `${'word '.repeat(30)}\u3000${'word '.repeat(30)}`;
    expect(heightPt([text(words)])).toBeCloseTo(heightPt([text(words.replace('\u3000', ' '))]), 6);
  });

  it('keeps its own line height without other text of its size', () => {
    expect(heightPt([text('\u3000')])).toBeCloseTo(15.6, 6);
    expect(heightPt([text('ab', 8), text('\u3000')])).toBeCloseTo(15.6, 6);
    expect(heightPt([text('\u3000'), text('ab', 8)])).toBeCloseTo(15.6, 6);
  });

  it('leaves the line of East Asian text as it is', () => {
    expect(heightPt([text('\u6f22\u3000ab')])).toBeCloseTo(15.6, 6);
    expect(heightPt([text('ab\u3000'), text('\u6f22')])).toBeCloseTo(15.6, 6);
  });
});
