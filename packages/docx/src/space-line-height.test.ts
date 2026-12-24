import { describe, expect, it } from 'vitest';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import type { ParagraphLayout } from './layout/types.js';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';

// WORD_SPACE_LINE_HEIGHT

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
const text = (value: string, fontSize = 12, position?: number): Run => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize, color: null, fontFamily: 'Latin Face', fontFamilyEastAsia: 'East Asian Face', isLink: false,
  background: null, vertAlign: null, hyperlink: null, ...(position ? { position } : {}),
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

  it('leaves the line of East Asian text as it is', () => {
    expect(heightPt([text('\u6f22\u3000ab')])).toBeCloseTo(15.6, 6);
    expect(heightPt([text('ab\u3000'), text('\u6f22')])).toBeCloseTo(15.6, 6);
  });
});

describe.each([['U+0020', ' '], ['U+2002', '\u2002'], ['U+3000', '\u3000']])('a run of %s beside text', (_name, space) => {
  it.each([12, 24])('adds nothing at %spt', (size) => {
    const gap = text(space, size);
    for (const runs of [[gap, text('ab')], [text('ab'), gap, text('cd')], [text('ab'), gap]]) {
      expect(heightPt(runs)).toBeCloseTo(13.8, 6);
    }
  });

  it('adds nothing beside raised or lowered text', () => {
    for (const position of [6, -6]) {
      const moved = (value: string) => text(value, 12, position);
      const alone = heightPt([moved('ab')]);
      expect(heightPt([moved('ab'), text(space), moved('cd')])).toBeCloseTo(alone, 6);
      expect(heightPt([moved('ab'), text(space, 24)])).toBeCloseTo(alone, 6);
      expect(heightPt([moved('ab'), text('x'), moved('cd')])).toBeGreaterThan(alone + 1);
    }
  });

  it('leaves raised vertical text on the axis of its line', () => {
    const tops = (runs: Run[]) => (layoutBodyModel([para(runs)], { ...SECTION, textDirection: 'tbRl' } as SectionProps,
      canvas(), {}, { compatibilityMode: 15 }, FACES).pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!.placements
      .flatMap((placement) => placement.kind === 'text' ? placement.paintOps.map(({ offset }) => offset.yPt) : [])[0];
    expect(tops([text('ab', 12, 4), text(space), text('cd', 12, 4)])).toBeCloseTo(tops([text('ab', 12, 4)])!, 6);
  });
});

// WORD_SUPERSCRIPT_LINE_BOX
it.each(['super', 'sub'] as const)('counts %sscript with the size of its run', (vertAlign) => {
  const script = (value: string, size: number) => ({ ...text(value, size), vertAlign } as Run);
  for (const size of [12, 24]) {
    expect(heightPt([text('ab'), script('x', size)])).toBeCloseTo(heightPt([text('ab'), text('x', size)]), 6);
    expect(heightPt([script('x', size), text(' ', 24)])).toBeCloseTo(heightPt([text('x', size)]), 6);
  }
});

it('adds nothing beside a picture either, whatever the order', () => {
  const picture = { type: 'image', imagePath: 'p.png', mimeType: 'image/png', widthPt: 5, heightPt: 5 } as unknown as Run;
  const [ab, space] = [text('ab'), text(' ', 24)];
  for (const runs of [[space, picture, ab], [picture, space, ab], [ab, picture, space], [ab, space, picture],
    [space, ab, picture], [picture, ab, space]]) expect(heightPt(runs)).toBeCloseTo(13.8, 6);
  for (const runs of [[picture, space], [space, picture]]) expect(heightPt(runs)).toBeCloseTo(heightPt([picture]), 6);
});

describe('a line of spaces alone', () => {
  it.each([' ', '\u2002', '\u3000', ' \u3000', ' \t'])('has the height of its paragraph mark: %j', (value) => {
    for (const size of [8, 24]) expect(heightPt([text(value, size)])).toBeCloseTo(13.8, 6);
    expect(heightPt([text(value, 24, 6)])).toBeCloseTo(13.8, 6);
  });

  it('has the height of the manual break that ends it', () => {
    const lineBreak = { type: 'break', breakType: 'line', fontFacts: { fontSize: 12, fontFamily: 'Latin Face' } } as unknown as Run;
    expect(heightPt([text('ab'), lineBreak, text(' ', 24), lineBreak, text('cd')])).toBeCloseTo(3 * 13.8, 6);
  });
});

it('counts a no-break space as a letter', () => {
  expect(heightPt([text('\u00a0', 24)])).toBeCloseTo(27.6, 6);
  expect(heightPt([text('ab'), text('\u00a0', 24), text('cd')])).toBeCloseTo(27.6, 6);
});
