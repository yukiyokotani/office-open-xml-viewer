import { describe, expect, it } from 'vitest';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { LineLayout, ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxTextRun, SectionProps } from './types';

// A line takes the box of its text's face wherever a tab puts that text, and a
// line of tabs alone the box of the paragraph mark, or, before a manual break,
// of a character of their run (§17.3.1.33).

// 12 pt: 0.95 + 0.25 em = 14.4 pt, where Canvas rounds the box to 12 + 3 px.
const FACE: ResolvedFontMetric = {
  family: 'Own Face', requestedFamily: 'Own Face', sourceIdentity: 'test-resource:own-face',
  farEastCodePage: false, lineHeightRatio: 1.2, designAscentRatio: 0.95, designDescentRatio: 0.25,
};

/** Canvas sides in whole pixels, as Chromium reports them. */
function roundingContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = (): number => Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText: (text: string) => ({
      width: [...text].length * px() * 0.5,
      fontBoundingBoxAscent: Math.ceil(px() * 0.95), fontBoundingBoxDescent: Math.round(px() * 0.25),
      actualBoundingBoxAscent: Math.ceil(px() * 0.95), actualBoundingBoxDescent: Math.round(px() * 0.25),
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

const SECTION = {
  pageWidth: 300, pageHeight: 400, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;

type Run = DocParagraph['runs'][number];
const run = (text: string, extra: Partial<DocxTextRun> = {}): Run => ({
  type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 12, color: null, fontFamily: 'Own Face', isLink: false, background: null,
  vertAlign: null, hyperlink: null, ...extra,
} as Run);
const para = (runs: Run[], extra: object = {}): BodyElement => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs, defaultFontSize: 12, defaultFontFamily: 'Own Face', widowControl: false,
  paragraphMarkFontFacts: { fontFamily: 'Own Face', fontSize: 12 }, ...extra,
} as unknown as BodyElement);

function paragraphs(...body: BodyElement[]): readonly ParagraphLayout[] {
  const layout = layoutBodyModel(body, SECTION, roundingContext(), {}, undefined, { 'own face': FACE });
  return layout.pages[0]!.layers.body as unknown as readonly ParagraphLayout[];
}
const lines = (paragraph: BodyElement): readonly LineLayout[] => paragraphs(paragraph)[0]!.lines;
const box = (line: LineLayout | undefined) => ({ advancePt: line!.advancePt, baselinePt: line!.baselinePt });

describe('text placed at a tab stop', () => {
  it.each(['left', 'right', 'center', 'decimal'])('keeps its face\'s line box at a %s stop', (alignment) => {
    const [line] = lines(para([run('ab\tcd')], { tabStops: [{ pos: 200, alignment, leader: 'none' }] }));
    expect(line!.advancePt).toBeCloseTo(14.4, 6);
    expect(line!.baselinePt).toBeCloseTo(20 + 11.4, 6);
  });

  it('keeps its face\'s line box at a right positional tab', () => {
    const ptab = { type: 'ptab', alignment: 'right', relativeTo: 'margin', leader: 'none', fontSize: 12 } as Run;
    expect(lines(para([run('ab'), ptab, run('cd')]))[0]!.advancePt).toBeCloseTo(14.4, 6);
  });
});

describe('a line of tabs alone', () => {
  const lineBreak = { type: 'break', breakType: 'line' } as Run;

  // WORD_TAB_ONLY_LINE_MARK_HEIGHT
  it.each([
    ['the mark\'s own properties', {}],
    ['a larger size', { fontSize: 24 }],
    ['a smaller size', { fontSize: 6 }],
    ['another face', { fontFamily: 'Host Face' }],
  ])('has the mark\'s line at the paragraph end with tabs of %s', (_name, extra) => {
    for (const lineSpacing of [null, { rule: 'auto', value: 1.5, explicit: true }]) {
      const after = (first: Run[]) => paragraphs(para(first, { lineSpacing }), para([run('ab')]))[1]!.lines[0]!.baselinePt;
      expect(after([run('\t\t', extra)])).toBeCloseTo(after([]), 6);
      expect(lines(para([run('\t\t', extra)], { lineSpacing }))[0]!.advancePt)
        .toBeCloseTo(14.4 * (lineSpacing?.value ?? 1), 6);
    }
  });

  // Word gives every one of these the mark's line, in modes 12, 14 and 15.
  it.each([12, 14, 15])('has the mark\'s line under every spacing rule and grid in mode %s', (compatibilityMode) => {
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    const ptab = { type: 'ptab', alignment: 'right', relativeTo: 'margin', leader: 'none', fontSize: 24 } as Run;
    for (const section of [SECTION, { ...SECTION, ...grid } as SectionProps]) {
      for (const lineSpacing of [
        null, { rule: 'auto', value: 1.5, explicit: true },
        { rule: 'exact', value: 20, explicit: true }, { rule: 'atLeast', value: 18, explicit: true },
      ]) {
        const after = (runs: Run[]) => (layoutBodyModel([para(runs, { lineSpacing }), para([run('ab')])], section,
          roundingContext(), {}, { compatibilityMode }, { 'own face': FACE })
          .pages[0]!.layers.body[1] as ParagraphLayout).lines[0]!.baselinePt;
        const mark = after([]);
        expect(after([run('\t\t', { fontSize: 24 })])).toBeCloseTo(mark, 6);
        expect(after([ptab])).toBeCloseTo(mark, 6);
      }
    }
  });

  it('has its own run\'s line where it wraps, and the mark\'s where it ends the paragraph', () => {
    // The column holds seven default stops.
    const [first, last, ...rest] = lines(para([run('\t'.repeat(10), { fontSize: 24 })]));
    expect(rest).toHaveLength(0);
    expect(first!.advancePt).toBeCloseTo(28.8, 6);
    expect(last!.advancePt).toBeCloseTo(14.4, 6);
  });

  it.each([
    ['a face with parsed metrics', {}],
    ['a face installed on the host', { fontFamily: 'Host Face' }],
  ])('has the box of a text line in %s before a manual break', (_name, extra) => {
    expect(box(lines(para([run('\t\t', extra), lineBreak, run('ab')]))[0]))
      .toEqual(box(lines(para([run('ab', extra), lineBreak, run('ab')]))[0]));
  });

  it('takes the tallest of its runs before a manual break, and only its own line', () => {
    const [tabs, text] = lines(para([run('\t'), run('\t', { fontSize: 24 }), lineBreak, run('ab')]));
    expect(tabs!.advancePt).toBeCloseTo(28.8, 6);
    expect(text!.advancePt).toBeCloseTo(14.4, 6);
  });
});

// WORD_TAB_LEADER_GRID: dots of 6 pt from the page edge at 0, text from 20.
describe('where the leader characters stand', () => {
  const origins = (text: string, leader: string, extra: object = {}) => {
    const [line] = lines(para([run(`${text}\tz`)], { tabStops: [{ pos: 103, alignment: 'left', leader }], ...extra }));
    return line!.placements.flatMap((placement) => placement.kind === 'tab'
      ? placement.leaderGlyphs!.map(({ origin }) => origin.xPt) : []);
  };
  it('puts dots at whole advances from the page edge', () => {
    expect(origins('ab', 'dot')).toEqual(Array.from({ length: 14 }, (_, index) => 36 + 6 * index));
    expect(origins('abc', 'dot')).toEqual(Array.from({ length: 13 }, (_, index) => 42 + 6 * index));
  });
  it('keeps other characters and right-to-left paragraphs centred in the tab', () => {
    expect(origins('ab', 'underscore')[0]).toBeCloseTo(32 + 0.5, 6);
    expect(origins('ab', 'dot', { bidi: true })[0]! % 6).not.toBeCloseTo(0, 3);
  });
});

// A float that a line passes on both sides splits it into fragments, which
// share one baseline and one advance.
describe('a line split by a float', () => {
  const lineBreak = { type: 'break', breakType: 'line' } as Run;
  const float = {
    type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: 60, heightPt: 80,
    anchor: true, anchorXPt: 85, anchorYPt: 0, anchorXFromMargin: true, anchorYFromPara: true,
    anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'paragraph', wrapMode: 'square', wrapSide: 'bothSides',
    distLeft: 0, distRight: 0, distTop: 0, distBottom: 0,
  } as Run;
  const stops = (...positions: number[]) => ({
    tabStops: positions.map((pos) => ({ pos, alignment: 'left', leader: 'dot' })),
  });
  const split = (runs: Run[], tabStops: object) => {
    const layout = layoutBodyModel([para([float, ...runs], tabStops)], SECTION, roundingContext(), {},
      { compatibilityMode: 15 }, { 'own face': FACE });
    const [line, ...rest] = (layout.pages[0]!.layers.body[0] as ParagraphLayout).lines;
    expect(line!.wrapFragments).toHaveLength(2);
    for (const placement of line!.placements) {
      if (placement.kind !== 'tab') continue;
      expect(placement.leaderGlyphs![0]!.origin.yPt).toBeCloseTo(line!.baselinePt, 6);
    }
    return { line: line!, rest };
  };

  it.each([
    ['at the paragraph end', []],
    ['before a manual break', [lineBreak, run('ab')]],
  ])('keeps the text\'s line when only the last fragment holds tabs %s', (_name, tail) => {
    const { line } = split([run('ABCD', { fontSize: 36 }), run('\t'), ...tail], stops(220));
    expect(line.advancePt).toBeCloseTo(43.2, 6);
    expect(line.baselinePt).toBeCloseTo(20 + 34.2, 6);
    // A larger tab counts by its em box, as in a line without a float.
    const runs = [run('ab'), run('\t', { fontSize: 24 }), ...tail];
    expect(box(split(runs, stops(220)).line)).toEqual(box(lines(para(runs, stops(220)))[0]));
  });

  it.each([
    ['at the paragraph end', []],
    ['before a manual break', [lineBreak, run('ab')]],
  ])('keeps the text\'s line when only the first fragment holds tabs %s', (_name, tail) => {
    const runs = [run('\t', { fontSize: 24 }), run('\t'), run('ab'), ...tail];
    expect(box(split(runs, stops(60, 180)).line)).toEqual(box(lines(para(runs, stops(60, 180)))[0]));
  });

  // WORD_TAB_ONLY_LINE_MARK_HEIGHT
  it('has the mark\'s line at the paragraph end when every fragment holds tabs alone', () => {
    const { line, rest } = split([run('\t', { fontSize: 24 }), run('\t')], stops(60, 220));
    expect(rest).toHaveLength(0);
    expect(line.advancePt).toBeCloseTo(14.4, 6);
    expect(line.baselinePt).toBeCloseTo(20 + 11.4, 6);
  });

  it('keeps one line when a picture bullet raises a mark line of tabs', () => {
    const numbering = { numId: 1, level: 0, format: 'bullet', text: '', indentLeft: 0, tab: 0, suff: 'nothing',
      picBulletImagePath: 'word/media/bullet.png', picBulletMimeType: 'image/png',
      picBulletWidthPt: 30, picBulletHeightPt: 30 };
    const { line } = split([run('\t'), run('\t')], { ...stops(60, 220), numbering });
    expect(line.advancePt).toBeCloseTo(33, 6);
  });

  it('takes the run of the manual break that ends it when every fragment holds tabs alone', () => {
    const { line } = split([run('\t', { fontSize: 24 }), run('\t'), lineBreak, run('ab')], stops(60, 220));
    expect(line.advancePt).toBeCloseTo(14.4, 6);
    expect(line.baselinePt).toBeCloseTo(20 + 11.4, 6);
  });
});

// WORD_TAB_ONLY_LINE_MARK_HEIGHT: what else decides a line's advance keeps doing so.
describe('the mark\'s line and the other line allocations', () => {
  const GRID = { ...SECTION, docGridType: 'lines', docGridLinePitch: 18 } as SectionProps;
  const lineBreak = { type: 'break', breakType: 'line' } as Run;
  const layout = (body: BodyElement[], section: SectionProps = SECTION) => layoutBodyModel(body, section,
    roundingContext(), {}, { compatibilityMode: 15 }, { 'own face': FACE });
  const first = (body: BodyElement[], section?: SectionProps) =>
    layout(body, section).pages[0]!.layers.body[0] as ParagraphLayout;
  const mark = (fontSize: number) => ({
    defaultFontSize: fontSize, paragraphMarkFontFacts: { fontFamily: 'Own Face', fontSize },
  });

  it('keeps a tall mark\'s line clear of a picture on a document grid', () => {
    const picture = {
      type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: 60, heightPt: 80,
      anchor: true, anchorXPt: 85, anchorYPt: 35, anchorXFromMargin: true, anchorYFromPara: true,
      anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'paragraph', wrapMode: 'square', wrapSide: 'bothSides',
      distLeft: 0, distRight: 0, distTop: 0, distBottom: 0,
    } as Run;
    const [line] = first([para([picture, run('\t\t', { fontSize: 11 })], {
      ...mark(36), tabStops: [60, 220].map((pos) => ({ pos, alignment: 'left', leader: 'dot' })),
    })], GRID).lines;
    expect(line!.advancePt).toBeCloseTo(54, 6);
    // The picture covers 105-165 pt across; its top is inside the line.
    const leaders = line!.placements.flatMap((placement) =>
      placement.kind === 'tab' ? placement.leaderGlyphs ?? [] : []);
    expect(leaders.length).toBeGreaterThan(0);
    expect(leaders.filter(({ origin }) => origin.xPt >= 105 && origin.xPt < 165)).toHaveLength(0);
  });

  it('gives a line of tabs its own cell beside a line with ruby', () => {
    const ruby = run('\u6f22', { fontSize: 32, ruby: { text: '\u304b\u3093', fontSizePt: 12, hpsRaisePt: 24 } } as object);
    const { pages } = layout([para([ruby, lineBreak, run('\t')]), para([run('next')])],
      { ...GRID, pageHeight: 160 } as SectionProps);
    expect((pages[0]!.layers.body[0] as ParagraphLayout).lines.map((line) => line.advancePt)).toEqual([54, 18]);
    expect(pages).toHaveLength(1);
  });

  it('gives a line of tabs the mark\'s height in a paragraph with ruby', () => {
    const ruby = run('\u6f22', { ruby: { text: '\u304b', fontSizePt: 6, hpsRaisePt: 10 } } as object);
    const tabs = (extra: object) => first([para([ruby, lineBreak, run('\t', { fontSize: 40 }), ...(extra as Run[])],
      mark(60))]).lines.map((line) => line.advancePt);
    const [text, last] = tabs([]);
    expect(last).toBeCloseTo(72, 6);
    expect(text).toBeLessThan(60);
  });

  // One 24 pt tab against an empty paragraph with the same 12 pt mark: the
  // following paragraph starts at the same place.
  const nextBaseline = (runs: Run[], extra: object, section: SectionProps, before: BodyElement[] = []) =>
    (layout([...before, para(runs, extra), para([run('ab')]), para([run('ab')])], section)
      .pages[0]!.layers.body.at(-1) as ParagraphLayout).lines[0]!.baselinePt;
  const SPACINGS = [null, { rule: 'auto', value: 1.5, explicit: true },
    { rule: 'atLeast', value: 18, explicit: true }, { rule: 'exact', value: 20, explicit: true }];
  const VERTICAL = { textDirection: 'tbRl' };
  const FRAME = { lines: 2, wrap: 'around', hAnchor: 'margin', vAnchor: 'text', x: 0, y: 0, w: 60, h: 0,
    hRule: 'auto', hSpace: 0, vSpace: 0, xAlign: null, yAlign: null };

  it.each([
    ['vertical text', VERTICAL, false],
    ['vertical text on a line grid', { ...VERTICAL, docGridType: 'lines', docGridLinePitch: 18 }, false],
    ['text beside a drop cap', {}, true],
    ['text beside a drop cap on a line grid', { docGridType: 'lines', docGridLinePitch: 18 }, true],
  ])('is as high as an empty paragraph in %s', (_name, extra, dropCap) => {
    const section = { ...SECTION, ...extra } as SectionProps;
    const cap = dropCap ? [para([run('D', { fontSize: 24 })], { framePr: { ...FRAME, dropCap: 'drop' } })] : [];
    for (const lineSpacing of SPACINGS) {
      expect(nextBaseline([run('\t', { fontSize: 24 })], { lineSpacing }, section, cap))
        .toBeCloseTo(nextBaseline([], { lineSpacing }, section, cap), 6);
    }
  });

  it.each(['none', 'drop'])('is as high as an empty paragraph in a frame (dropCap %s)', (dropCap) => {
    for (const section of [SECTION, GRID]) {
      for (const lineSpacing of SPACINGS) {
        const height = (runs: Run[]) => first([
          para(runs, { framePr: { ...FRAME, dropCap }, lineSpacing }), para([run('ab')])], section).flowBounds.heightPt;
        expect(height([run('\t', { fontSize: 24 })])).toBeCloseTo(height([]), 6);
      }
    }
  });

  it('still holds a list picture in whole grid cells', () => {
    const numbering = { numId: 1, level: 0, format: 'bullet', text: '', indentLeft: 0, tab: 0, suff: 'nothing',
      picBulletImagePath: 'word/media/bullet.png', picBulletMimeType: 'image/png',
      picBulletWidthPt: 30, picBulletHeightPt: 30 };
    expect(first([para([run('\t')], { numbering })], GRID).lines[0]!.advancePt).toBeCloseTo(36, 6);
    expect(first([para([run('\t')], { numbering, lineSpacing: SPACINGS[3] })], GRID).lines[0]!.advancePt)
      .toBeCloseTo(20, 6);
  });

  it('still holds a list number taller than the mark', () => {
    // The number is as large as the first run: 0.95 x 24 pt over the mark's 3 pt.
    const numbering = { numId: 1, level: 0, format: 'decimal', text: '1.', indentLeft: 0, tab: 0, suff: 'nothing',
      fontFamily: 'Own Face' };
    expect(first([para([run('\t', { fontSize: 24 })], { numbering })]).lines[0]!.advancePt).toBeCloseTo(25.8, 6);
  });
});

// WORD_TRAILING_BREAK_LINE_HEIGHT
describe('the empty line after a final manual break', () => {
  const lineBreak = (fontSize: number): Run => ({ type: 'break', breakType: 'line', fontSize } as Run);
  const mark = (fontSize: number) => ({
    defaultFontSize: fontSize, paragraphMarkFontFacts: { fontFamily: 'Own Face', fontSize },
  });

  it.each([[12, 24], [24, 12], [12, 18]])('is as high as the mark: %dpt break, %dpt mark', (size, markSize) => {
    const spaced = { lineSpacing: { rule: 'auto', value: 1.5, explicit: true } };
    for (const extra of [{}, spaced]) {
      const [empty] = lines(para([run('ab')], { ...mark(markSize), ...extra, runs: [run('ab', { fontSize: markSize })] }));
      const found = lines(para([run('ab', { fontSize: size }), lineBreak(size)], { ...mark(markSize), ...extra }));
      expect(found).toHaveLength(2);
      expect(found[1]!.advancePt).toBeCloseTo(empty!.advancePt, 6);
      const twice = lines(para([run('ab', { fontSize: size }), lineBreak(size), lineBreak(size)], { ...mark(markSize), ...extra }));
      expect(twice).toHaveLength(3);
      expect(twice[2]!.advancePt).toBeCloseTo(empty!.advancePt, 6);
    }
  });

  it('takes the position of the mark', () => {
    const found = lines(para([run('ab'), lineBreak(12)],
      { paragraphMarkFontFacts: { fontFamily: 'Own Face', fontSize: 12, position: 6 } }));
    expect(found.map((line) => line.advancePt)).toEqual([expect.closeTo(14.4, 6), expect.closeTo(17.4, 6)]);
  });

  it('is as high as its character where a line holds only the break', () => {
    const breakOnly = { type: 'break', breakType: 'line' } as Run;
    const advances = (runs: Run[], extra: object = {}): number[] => lines(para(runs, extra)).map((line) => line.advancePt);
    const heights = (...expected: number[]) => expected.map((height) => expect.closeTo(height, 6));
    // The run beside the break stands for it, the paragraph's font without one.
    expect(advances([run('ab'), breakOnly, breakOnly, run('cd')])).toEqual(heights(14.4, 14.4, 14.4));
    expect(advances([breakOnly, run('ab', { fontSize: 24 })])).toEqual(heights(28.8, 28.8));
    expect(advances([breakOnly, run('ab', { fontSize: 24, position: 6 })])[0]).toBeCloseTo(28.8, 6);
    expect(advances([breakOnly])).toEqual(heights(14.4, 14.4));
    expect(advances([breakOnly, breakOnly], mark(24))).toEqual(heights(28.8, 28.8, 28.8));
    expect(advances([breakOnly, run('ab')], { lineSpacing: { rule: 'auto', value: 1.5, explicit: true } })[0]).toBeCloseTo(21.6, 6);
  });

  it('takes the font of the break\'s own run where the model gives it', () => {
    const own = (fontFacts: object): Run => ({ type: 'break', breakType: 'line', fontFacts: { fontFamily: 'Own Face', ...fontFacts } } as Run);
    const advances = (...runs: Run[]): number[] => lines(para(runs)).map((line) => line.advancePt);
    const heights = (...expected: number[]) => expected.map((height) => expect.closeTo(height, 6));
    expect(advances(own({ fontSize: 24 }), run('ab'))).toEqual(heights(28.8, 14.4));
    expect(advances(own({ fontSize: 12 }), run('ab', { fontSize: 24 }))).toEqual(heights(14.4, 28.8));
    expect(advances(run('ab'), own({ fontSize: 24 }), own({ fontSize: 24 }), run('cd'))).toEqual(heights(14.4, 28.8, 14.4));
    // The complex-script size sizes a break of a right-to-left run.
    expect(advances(own({ fontSize: 12, fontSizeCs: 24, rtl: true }), run('ab'))).toEqual(heights(28.8, 14.4));
    expect(advances(own({ fontSize: 12, fontSizeCs: 24 }), run('ab'))).toEqual(heights(14.4, 14.4));
    // The break, not the tabs before it, sizes their line.
    expect(advances(run('\t'), own({ fontSize: 24 }), run('ab'))).toEqual(heights(28.8, 14.4));
    expect(advances(run('\t', { fontSize: 24 }), own({ fontSize: 12 }), run('ab'))).toEqual(heights(14.4, 14.4));
    // Raising the break adds what its descent does not hold.
    expect(advances(own({ fontSize: 24, position: 12 }), run('ab'))).toEqual(heights(34.8, 14.4));
    expect(advances(own({ fontSize: 24, position: -6 }), run('ab'))).toEqual(heights(28.8, 14.4));
    const ptab = { type: 'ptab', alignment: 'left', relativeTo: 'margin', leader: 'none', fontSize: 12 } as Run;
    expect(advances(ptab, own({ fontSize: 24 }), run('ab'))).toEqual(heights(28.8, 14.4));
  });
});
