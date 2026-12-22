import { describe, expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';

// WORD_ANCHOR_LINE_HEIGHT

const face = (family: string, designAscentRatio: number, designDescentRatio: number): ResolvedFontMetric => ({
  family, requestedFamily: family, sourceIdentity: `test-resource:${family}`, farEastCodePage: false,
  lineHeightRatio: designAscentRatio + designDescentRatio, designAscentRatio, designDescentRatio,
});
const FACES = {
  'mark face': face('Mark Face', 0.95, 0.25),
  'run face': face('Run Face', 1.1, 0.4),
  'east asian face': face('East Asian Face', 0.8, 0.2),
};
const SECTION = {
  pageWidth: 300, pageHeight: 400, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;

type Run = DocParagraph['runs'][number];
const host = (extra: object = {}): Run => ({
  type: 'anchorHost', fontSize: 12, fontFamily: 'Mark Face', fontFamilyEastAsia: 'East Asian Face',
  bold: false, italic: false, ...extra,
} as Run);
const image = (wrapMode: string): Run => ({
  type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: 30, heightPt: 30,
  anchor: true, anchorXPt: 200, anchorYPt: 200, anchorXFromMargin: true, anchorYFromPara: false,
  anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'page', wrapMode, wrapSide: 'bothSides',
  distLeft: 0, distRight: 0, distTop: 0, distBottom: 0,
} as Run);
const text = (value: string, extra: object = {}): Run => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 12, color: null, fontFamily: 'Mark Face', isLink: false, background: null,
  vertAlign: null, hyperlink: null, ...extra,
} as Run);
const para = (runs: Run[], extra: object = {}): BodyElement => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs, defaultFontSize: 12, defaultFontFamily: 'Mark Face', defaultFontFamilyEastAsia: 'East Asian Face',
  widowControl: false, paragraphMarkFontFacts: { fontFamily: 'Mark Face', fontSize: 12 }, ...extra,
} as unknown as BodyElement);

/** The height the first paragraph takes before the text that follows it. */
function heightPt(runs: Run[], extra: object = {}, section: object = {}): number {
  const top = (body: BodyElement[]) => {
    const layout = layoutBodyModel(body, { ...SECTION, ...section } as SectionProps, canvas(), {},
      { compatibilityMode: 15 }, FACES);
    return (layout.pages[0]!.layers.body.at(-1) as ParagraphLayout).lines[0]!.baselinePt;
  };
  return top([para(runs, extra), para([text('ab')])]) - top([para([text('ab')])]);
}

describe('the anchor of a floating object', () => {
  it.each([
    ['the mark\'s own properties', {}],
    ['a larger size', { fontSize: 24 }],
    ['a smaller size', { fontSize: 6 }],
    ['another face', { fontFamily: 'Run Face' }],
    ['no East Asian face', { fontFamilyEastAsia: undefined }],
  ])('leaves a paragraph without other content as high as an empty one where its run has %s', (_name, extra) => {
    for (const wrapMode of ['none', 'square', 'topAndBottom']) {
      expect(heightPt([host(extra), image(wrapMode)])).toBeCloseTo(14.4, 6);
    }
    const lineSpacing = { rule: 'auto', value: 1.5, explicit: true };
    expect(heightPt([host(extra), image('none')], { lineSpacing })).toBeCloseTo(21.6, 6);
    expect(heightPt([host(extra), image('none'), host(extra), image('none')])).toBeCloseTo(14.4, 6);
    expect(heightPt([host(extra), image('none'), text('\t')])).toBeCloseTo(14.4, 6);
  });

  it('takes the grid cells of an empty paragraph', () => {
    const grid = { docGridType: 'lines', docGridLinePitch: 13 };
    expect(heightPt([], {}, grid)).toBeCloseTo(26, 6);
    expect(heightPt([host({ fontSize: 8 }), image('none')], {}, grid)).toBeCloseTo(26, 6);
  });

  it('takes the line of a mark larger than its own run', () => {
    const mark = { defaultFontSize: 24, paragraphMarkFontFacts: { fontFamily: 'Mark Face', fontSize: 24 } };
    for (const section of [{}, { docGridType: 'lines', docGridLinePitch: 18 }]) {
      const empty = heightPt([], mark, section);
      expect(empty).toBeGreaterThan(28);
      expect(heightPt([host(), image('none')], mark, section)).toBeCloseTo(empty, 6);
      expect(heightPt([host(), image('none'), text('\t')], mark, section)).toBeCloseTo(empty, 6);
    }
  });

  // WORD_TAB_ONLY_LINE_MARK_HEIGHT: these lines were not measured in Word.
  it('keeps the box of its run, or of the tabs beside it, where the mark does not end the line', () => {
    const mark = { defaultFontSize: 36, paragraphMarkFontFacts: { fontFamily: 'Mark Face', fontSize: 36 } };
    const anchor = [host({ fontSize: 24 }), image('none')];
    const pageBreak = { type: 'break', breakType: 'page' } as Run;
    const tab = text('\t');
    const hidden = { ...mark, markVanish: true };
    expect(heightPt([...anchor], hidden)).toBeCloseTo(heightPt([...anchor, pageBreak], mark), 6);
    expect(heightPt([...anchor, pageBreak], mark)).toBeLessThan(36);
    const tabOnly = heightPt([tab, pageBreak], mark);
    expect(tabOnly).toBeCloseTo(12, 6);
    for (const runs of [[...anchor, tab, pageBreak], [tab, ...anchor, pageBreak], [tab, pageBreak, ...anchor]]) {
      expect(heightPt(runs, mark)).toBeCloseTo(tabOnly, 6);
    }
    expect(heightPt([...anchor, tab], hidden)).toBeCloseTo(tabOnly, 6);
  });

  it('adds nothing to a wrapped line of tabs', () => {
    const tabs = text('\t'.repeat(10));
    expect(heightPt([host({ fontSize: 24 }), image('none'), tabs])).toBeCloseTo(heightPt([tabs]), 6);
    expect(heightPt([tabs, host({ fontSize: 24 }), image('none')])).toBeCloseTo(heightPt([tabs]), 6);
    expect(heightPt([tabs])).toBeCloseTo(28.8, 6);
  });

  it.each([
    ['larger', { fontSize: 24 }],
    ['larger and of a Latin face only', { fontSize: 24, fontFamilyEastAsia: undefined }],
    ['of another face', { fontFamily: 'Run Face', fontFamilyEastAsia: undefined }],
  ])('adds nothing beside text where the anchor is %s', (_name, extra) => {
    const anchor = [host(extra), image('none')];
    const beside = heightPt([text('ab')]);
    expect(heightPt([...anchor, text('ab')])).toBeCloseTo(beside, 6);
    expect(heightPt([text('ab'), ...anchor])).toBeCloseTo(beside, 6);
    expect(heightPt([text('ab '), ...anchor, text('cd')])).toBeCloseTo(beside, 6);
    const grid = { docGridType: 'lines', docGridLinePitch: 13 };
    expect(heightPt([...anchor, text('ab')], {}, grid)).toBeCloseTo(heightPt([text('ab')], {}, grid), 6);
  });

  it('leaves the grid cells of the text after it alone', () => {
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    const anchor = [host({ fontSize: 24, eastAsian: true }), image('none')];
    const eastAsian = { fontFamily: 'East Asian Face', fontFamilyEastAsia: 'East Asian Face' };
    expect(heightPt([...anchor, text('漢', eastAsian)], {}, grid)).toBeCloseTo(18, 6);
    // A Latin line of a face without line data keeps its own height above one cell.
    const unresolved = text('ab', { fontSize: 20, fontFamily: 'No Face' });
    expect(heightPt([...anchor, unresolved], {}, grid)).toBeCloseTo(heightPt([unresolved], {}, grid), 6);
    expect(heightPt([unresolved], {}, grid)).not.toBeCloseTo(36, 6);
  });

  it('adds nothing to any line of a wrapped paragraph', () => {
    const words = Array.from({ length: 60 }, () => 'word').join(' ');
    const anchor = [host({ fontSize: 24 }), image('none')];
    expect(heightPt([text(`${words} `), ...anchor, text(words)])).toBeCloseTo(heightPt([text(`${words} ${words}`)]), 6);
  });

  it('adds nothing to a line that gives characters back to the next one', () => {
    // No break beside U+00A0: the word before it is taken off the line, and
    // the head that stays is put back behind the anchor.
    const runs = [text('a'.repeat(42)), text('\u00a0', { color: 'FF0000' }), text('bbbb')];
    expect(heightPt([host({ fontSize: 24 }), image('none'), ...runs])).toBeCloseTo(heightPt(runs), 6);
    expect(heightPt(runs)).toBeCloseTo(28.8, 6);
  });
});
