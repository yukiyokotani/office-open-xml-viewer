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

// 12pt: the same sides under a single line of 16.2pt.
const GAP_FACES: Record<string, ResolvedFontMetric> = { 'mark face': { ...FACES['mark face']!, lineHeightRatio: 1.35 } };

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

  it('keeps the line of a vertical section and of LibreOffice line boxes', () => {
    const advance = (position: number, section: object, settings: object) => {
      const layout = layoutBodyModel([para([], position), para([text('ab')])], { ...SECTION, ...section } as SectionProps,
        canvas(), {}, { compatibilityMode: 15, ...settings }, FACES);
      return (layout.pages[0]!.layers.body[0] as ParagraphLayout).advancePt;
    };
    for (const [section, settings] of [[{ textDirection: 'tbRl' }, {}], [{}, { __libreOfficeLineBoxes: true }]] as const) {
      expect(advance(12, section, settings)).toBeCloseTo(advance(0, section, settings), 6);
    }
    expect(advance(6, {}, {}) - advance(0, {}, {})).toBeCloseTo(3, 6);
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

  it.each([['Latin', 'ab', {}], ['East Asian', '漢字', {}]])('adds to the single line of a face with a line gap: %s cells', (_name, value) => {
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    const advance = (position: number) => (layoutBodyModel([para([text(value, { position })])],
      { ...SECTION, ...grid } as SectionProps, canvas(), {}, { compatibilityMode: 15 }, GAP_FACES)
      .pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!.advancePt;
    // 16.2pt and 2pt, or 15.6pt and 3pt with a design box of 1.3 em.
    expect(advance(0)).toBeCloseTo(18, 6);
    expect(advance(6)).toBeCloseTo(36, 6);
  });

  it('forgets the box of a run that kinsoku takes to the next line', () => {
    const runs = [text('漢漢漢漢漢漢', { position: 6 }), text('大', { fontSize: 24 }), text('。漢')];
    const { lines } = layoutBodyModel([para(runs, undefined, { indentRight: 210, ...spacing('auto', 1.5) })], SECTION,
      canvas(), {}, { compatibilityMode: 15 }, FACES).pages[0]!.layers.body[0] as ParagraphLayout;
    expect(lines.map((line) => line.placements.map((placement) => placement.kind === 'text' ? placement.text : '').join('')))
      .toEqual(['漢漢漢漢漢漢', '大。漢']);
    expect(lines[0]!.advancePt).toBeCloseTo(24.6, 6);
  });

  it('takes the largest descent of a line of several faces', () => {
    const runs = [text('ab', { position: 6 }), text('cd', { position: 6, fontFamily: 'Deep Face' })];
    expect(lineOf(runs, spacing('auto', 1.5))).toEqual([25.5, 11.4]);
  });

  it('moves the box of a tab with its run', () => {
    expect(lineOf([text('ab\tcd', { position: 6 })])).toEqual([17.4, 11.4]);
    expect(lineOf([text('ab', { position: 6 }), text('\t', { position: 6 }), text('cd', { position: 6 })]))
      .toEqual([17.4, 11.4]);
  });

  it('does not grow for a moved tab, whose leader stands at its position', () => {
    const line = (tab: number, position: number) => {
      const extra = { tabStops: [{ pos: 60, alignment: 'left', leader: 'dot' }] };
      const runs = [text('ab', { position }), text('\t', { position: tab }), text('cd', { position })];
      const { lines } = layoutBodyModel([para(runs, undefined, extra)], SECTION, canvas(), {},
        { compatibilityMode: 15 }, FACES).pages[0]!.layers.body[0] as ParagraphLayout;
      const leader = lines[0]!.placements.find((placement) => placement.kind === 'tab')!;
      return [...lineOf(runs, extra), lines[0]!.baselinePt - leader.leaderGlyphs![0]!.origin.yPt];
    };
    expect(line(6, 6)).toEqual([17.4, 11.4, 6]);
    expect(line(6, 0)).toEqual([14.4, 11.4, 6]);
    expect(line(0, 6)).toEqual([17.4, 11.4, 0]);
    expect(line(-6, -6)).toEqual([14.4, 11.4, -6]);
  });

  // WORD_TAB_BESIDE_TEXT_LINE_HEIGHT
  it('does not count a tab beside the text of its line', () => {
    const extra = { tabStops: [{ pos: 60, alignment: 'left', leader: 'none' }] };
    for (const position of [-12, -6, 3, 12]) {
      for (const size of [12, 24]) {
        const tab = text('\t', { position, fontSize: size });
        for (const other of [0, 6, -6]) {
          const runs = [text('ab', { position: other })];
          expect(lineOf([tab, ...runs], extra)).toEqual(lineOf(runs));
          expect(lineOf([tab, text('\t'), ...runs], extra)).toEqual(lineOf(runs));
          expect(lineOf([...runs, tab, ...runs], extra)).toEqual(lineOf(runs));
          expect(lineOf([...runs, tab], extra)).toEqual(lineOf(runs));
        }
      }
    }
  });

  it('does not count a tab beside a picture', () => {
    const picture = { type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: 20, heightPt: 20 } as Runs[number];
    const tab = text('\t', { position: -24, fontSize: 36 });
    expect(heightPt([picture, tab])).toBeCloseTo(heightPt([picture]), 6);
    expect(heightPt([tab, picture])).toBeCloseTo(heightPt([picture]), 6);
  });

  it('moves a ruby run with its guide and counts it unmoved', () => {
    const line = (position: number) => {
      const runs = [text('ab', { position }), text('漢', { position, ruby: { text: 'か', fontSizePt: 6, hpsRaisePt: 11 } })];
      const { lines } = layoutBodyModel([para(runs)], SECTION, canvas(), {},
        { compatibilityMode: 15 }, FACES).pages[0]!.layers.body[0] as ParagraphLayout;
      const base = lines[0]!.placements.find((placement) => placement.kind === 'text' && placement.ruby)!;
      if (base.kind !== 'text') throw new Error('no ruby base');
      return [lines[0]!.advancePt, lines[0]!.baselinePt - 20,
        -base.paintOps[0]!.offset.yPt, lines[0]!.baselinePt - base.ruby!.paintOps[0]!.origin.yPt].map((value) => Math.round(value * 1000) / 1000 + 0);
    };
    const [advance, baseline] = line(0);
    expect(line(0)).toEqual([advance, baseline, 0, 11]);
    expect(line(3)).toEqual([advance, baseline, 3, 14]);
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

// WORD_NUMBERING_MARKER_POSITION
describe('w:position of a numbering marker', () => {
  /** The advance of the first line, its baseline, and the raise of the marker. */
  const line = (runs: Runs, marker: number, mark: number, extra: object = {}, mode = 15, section: object = {}) => {
    const numbering = { numId: 1, level: 0, format: 'decimal', text: '1.', indentLeft: 36, tab: 36, suff: 'tab', jc: 'left',
      fontFamily: 'Mark Face', fontFacts: { fontFamily: 'Mark Face', fontSize: 12, position: marker } };
    const { lines } = layoutBodyModel([para(runs, mark, { indentLeft: 36, indentFirst: -36, numbering, ...extra })],
      { ...SECTION, ...section } as SectionProps,
      canvas(), {}, { compatibilityMode: mode }, FACES).pages[0]!.layers.body[0] as ParagraphLayout;
    const placed = lines[0]!.placements.find((placement) => placement.kind === 'text' && placement.role === 'numbering-marker')!;
    if (placed.kind !== 'text') throw new Error('no marker');
    return [lines[0]!.advancePt, lines[0]!.baselinePt - 20, lines[0]!.baselinePt - placed.origin.yPt]
      .map((value) => Math.round(value * 1000) / 1000 + 0);
  };
  const at = (position: number) => [text('ab', { position })];

  it.each([14, 15])('stands at its own position beside text (mode %i)', (mode) => {
    expect(line(at(6), 6, 6, {}, mode)).toEqual([17.4, 17.4, 6]);
    expect(line(at(-6), -6, -6, {}, mode)).toEqual([14.4, 5.4, -6]);
    expect(line(at(6), 0, 6, {}, mode)).toEqual([17.4, 17.4, 0]);
    expect(line(at(6), 0, 0, {}, mode)).toEqual([17.4, 17.4, 0]);
  });

  it('counts with the ascent of its moved box, never with its descent', () => {
    expect(line(at(0), 6, 6)).toEqual([20.4, 17.4, 6]);
    expect(line(at(0), -6, -6)).toEqual([14.4, 11.4, -6]);
    expect(line(at(-6), 0, -6)).toEqual([20.4, 11.4, 0]);
    expect(line(at(0), 6, 6, spacing('auto', 1.5))).toEqual([27.6, 17.4, 6]);
    expect(line(at(6), 9, 9, spacing('auto', 1.5))).toEqual([27.6, 20.4, 9]);
  });

  it.each([['text', at(0)], ['no text', []]])('keeps to the axis of a vertical line (%s)', (_name, runs) => {
    const vertical = (marker: number) => line(runs, marker, 0, {}, 15, { textDirection: 'tbRl' });
    expect(vertical(6)).toEqual(vertical(0));
    expect(vertical(-6)).toEqual(vertical(0));
  });

  it.each([['text', at(0)], ['no text', []], ['a tab', [text('\t')]]])('raises a picture bullet and the line that holds it (%s)', (_name, runs) => {
    const picture = (position: number, mark = 0) => {
      const numbering = { numId: 1, level: 0, format: 'bullet', text: '', indentLeft: 36, tab: 36, suff: 'tab', jc: 'left',
        picBulletImagePath: 'word/media/image1.png', picBulletMimeType: 'image/png', picBulletWidthPt: 10, picBulletHeightPt: 10,
        fontFacts: { fontFamily: 'Mark Face', fontSize: 12, position } };
      const { lines } = layoutBodyModel([para(runs, mark, { indentLeft: 36, indentFirst: -36, numbering })], SECTION,
        canvas(), {}, { compatibilityMode: 15 }, FACES).pages[0]!.layers.body[0] as ParagraphLayout;
      const { bounds } = lines[0]!.placements.find((placement) => placement.kind === 'resource')!;
      return [lines[0]!.advancePt, lines[0]!.baselinePt - bounds.yPt - bounds.heightPt].map((value) => Math.round(value * 1000) / 1000 + 0);
    };
    expect(picture(0)).toEqual([14.4, 0]);
    expect(picture(6)).toEqual([19, 6]);
    // The mark's own position moves its box, not the picture.
    if (_name !== 'text') {
      expect(picture(0, 6)).toEqual([17.4, 0]);
      expect(picture(6, 6)).toEqual([17.4, 6]);
      expect(picture(6, -6)).toEqual([25, 6]);
    }
  });

  it.each([14, 15])('follows the same rule in an empty paragraph (mode %i)', (mode) => {
    expect(line([], 6, 6, {}, mode)).toEqual([17.4, 17.4, 6]);
    expect(line([], 0, 6, {}, mode)).toEqual([17.4, 17.4, 0]);
    expect(line([], 6, 0, {}, mode)).toEqual([20.4, 17.4, 6]);
    expect(line([], 3, -6, {}, mode)).toEqual([23.4, 14.4, 3]);
  });
});
