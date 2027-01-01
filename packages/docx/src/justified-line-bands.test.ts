import { describe, expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { layoutLines, type LayoutSeg } from './line-layout.js';
import { sharedLineFields } from './line-breaker/line-finalize.js';
import type { ParagraphLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';

// A justified line that wrapped pictures divide into several bands: each part
// is spread or compressed over its own band (sharedLineFields). 10pt text on
// 10pt lines in a 400pt column from (20, 20), an East Asian character 10pt
// wide and any other 5pt.

const SECTION = {
  pageWidth: 440, pageHeight: 400, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;
const canvas = () => ({
  font: '10px Face', letterSpacing: '0px',
  measureText: (value: string) => {
    const width = [...value].reduce((sum, character) => sum + (character > '\u2fff' ? 10 : 5), 0);
    return { width, actualBoundingBoxLeft: 0, actualBoundingBoxRight: width,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 };
  },
}) as unknown as CanvasRenderingContext2D;

type Run = DocParagraph['runs'][number];
const picture = (from: number, to: number): Run => ({
  type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: to - from, heightPt: 40,
  anchor: true, anchorXPt: from, anchorYPt: 20, anchorXFromMargin: true, anchorYFromPara: false,
  anchorXRelativeFrom: 'margin', anchorYRelativeFrom: 'page', wrapMode: 'square', wrapSide: 'bothSides',
  distLeft: 0, distRight: 0, distTop: 0, distBottom: 0, allowOverlap: true,
} as Run);
const text = (value: string, extra: object = {}): Run => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 10, color: null, fontFamily: 'Face', fontFamilyEastAsia: 'Face', isLink: false, background: null,
  vertAlign: null, hyperlink: null, ...extra,
} as Run);

const ENGLISH = 'Readers who are interested in the methodology should consult the appendix, where the calibration '
  + 'procedure and the statistical treatment (including the outlier test) are described in detail; a shorter summary '
  + 'is available on request, and the committee explains why three of the eleven applications were returned.';
const JAPANESE = '一方で、高齢の利用者からは「画面の文字が小さい」「操作の手順が分かりにくい」といった意見も寄せられた。今後は、'
  + 'ユーザーインターフェースの改善、サポート窓口の拡充、マニュアルの多言語化などを段階的に進める予定である。本報告書は、令和８年度に'
  + '実施した調査の結果をまとめたものである。調査は全国の拠点で行い、延べ三千名の協力を得た。';

interface Part { readonly text: string; readonly from: number; readonly to: number }

/** The parts of the lines beside the pictures, one per band that holds ink,
 * with the edges of that ink from the column. A glyph that no band holds, or
 * that is drawn before the one it follows, fails. */
function beside(
  bands: readonly (readonly [number, number])[], runs: Run[], extra: object = {}, compatibilityMode = 15,
): Part[][] {
  const paragraph = layoutBodyModel([{
    type: 'paragraph', alignment: 'both', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs, defaultFontSize: 10, defaultFontFamily: 'Face', widowControl: false,
    paragraphMarkFontFacts: { fontFamily: 'Face', fontSize: 10 }, ...extra,
  } as unknown as BodyElement], SECTION, canvas(), {}, { compatibilityMode }).pages[0]!.layers.body
    .find((node): node is ParagraphLayout => node.kind === 'paragraph')!;
  return paragraph.lines.filter((line) => line.bounds.yPt < 60).map((line) => {
    const parts = bands.map(() => ({ text: '', from: Infinity, to: -Infinity }));
    let pen = -Infinity;
    for (const item of line.placements) for (const cluster of item.kind === 'text' ? item.clusters : []) {
      const placement = item as TextPlacement;
      const value = placement.text
        .slice(cluster.range.start - placement.range.start, cluster.range.end - placement.range.start);
      if (value.trim() === '') continue;
      const from = placement.origin.xPt + cluster.offset.xPt - 20;
      const to = from + (value > '\u2fff' ? 10 : 5);
      const part = parts[bands.findIndex(([start, end]) => from > start - 0.01 && to < end + 0.01)];
      expect(part, `${value} at ${from}`).toBeDefined();
      expect(from, value).toBeGreaterThan(pen);
      pen = from;
      part!.text += value;
      part!.from = Math.min(part!.from, from);
      part!.to = Math.max(part!.to, to);
    }
    return parts.filter(({ text: value }) => value !== '');
  });
}

const TWO = { pictures: [picture(180, 280)], bands: [[0, 180], [280, 400]] } as const;
const THREE = { pictures: [picture(90, 160), picture(250, 330)], bands: [[0, 90], [160, 250], [330, 400]] } as const;

describe('a justified line in several bands', () => {
  it.each([['two', TWO], ['three', THREE]] as const)('fills each of %s bands with its own Japanese part', (_, { pictures, bands }) => {
    const lines = beside(bands, [...pictures, text(JAPANESE)]);
    expect(lines).toHaveLength(4);
    expect(JAPANESE.startsWith(lines.flat().map((part) => part.text).join(''))).toBe(true);
    for (const line of lines) {
      expect(line).toHaveLength(bands.length);
      line.forEach((part, band) => {
        expect(part.from, part.text).toBeCloseTo(bands[band]![0], 6);
        expect(part.to, part.text).toBeCloseTo(bands[band]![1], 6);
      });
    }
  });

  it.each([['two', TWO], ['three', THREE]] as const)('fills each of %s bands with its own English part', (_, { pictures, bands }) => {
    const lines = beside(bands, [...pictures, text(ENGLISH)]);
    expect(lines).toHaveLength(4);
    expect(ENGLISH.replaceAll(' ', '').startsWith(lines.flat().map((part) => part.text).join(''))).toBe(true);
    for (const line of lines) {
      expect(line).toHaveLength(bands.length);
      line.forEach((part, band) => {
        expect(part.from, part.text).toBeCloseTo(bands[band]![0], 6);
        // A part of one word has no space to stretch.
        if (!ENGLISH.split(' ').includes(part.text)) expect(part.to, part.text).toBeCloseTo(bands[band]![1], 6);
      });
    }
  });

  it('starts the first part alone at the first-line indent', () => {
    for (const value of [JAPANESE, ENGLISH]) {
      const [first, second] = beside(TWO.bands, [...TWO.pictures, text(value)], { indentFirst: 20 });
      expect(first!.map((part) => part.from)).toEqual([20, 280]);
      expect(second!.map((part) => part.from)).toEqual([0, 280]);
      for (const part of [...first!, ...second!]) expect([180, 400], part.text).toContain(Math.round(part.to));
    }
  });

  it('keeps a list label in the first part', () => {
    const label = (value: string) => text(value, { __listLabel: 'end' });
    for (const value of [JAPANESE, ENGLISH]) {
      const [first] = beside(TWO.bands, [...TWO.pictures, label('1.'), label('\t'), text(value)], {
        indentLeft: 20, tabStops: [{ pos: 40, alignment: 'left', leader: 'none' }],
      });
      expect(first!.map((part) => [part.text.slice(0, 2), part.from, Math.round(part.to)]))
        .toEqual([['1.', 10, 180], [expect.any(String), 280, 400]]);
    }
  });

  it('keeps a numbering label and its body in the first part', () => {
    for (const value of [JAPANESE, ENGLISH]) {
      const [first] = beside(TWO.bands, [...TWO.pictures, text(value)], {
        indentLeft: 30, indentFirst: -30,
        numbering: { numId: 1, level: 0, format: 'decimal', text: '1.', indentLeft: 30, tab: 30, suff: 'tab' },
      });
      expect(first!.map((part) => [part.from, Math.round(part.to)])).toEqual([[0, 180], [280, 400]]);
    }
  });

  it('gives every part the line box of the whole line and leaves each its own content', () => {
    const word = (value: string, extra: object = {}): LayoutSeg => ({
      text: value, fontSize: 10, fontFamily: 'Face', bold: false, italic: false, underline: false,
      strikethrough: false, color: null, vertAlign: null, measuredWidth: 0, ...extra,
    } as LayoutSeg);
    const [first, second] = layoutLines(canvas(), [word('raised ', { position: 4 }), word('larger', { fontSize: 20 })],
      200, 0, 1, [], {
        floats: [{ kind: 'shape', mode: 'square', authoredWrap: 'square', imageKey: 'obstacle',
          imageX: 40, imageY: 0, imageW: 120, imageH: 100, xLeft: 40, xRight: 160, yTop: 0, yBottom: 100,
          side: 'bothSides', distLeft: 0, distRight: 0, distTop: 0, distBottom: 0, paraId: 0 }],
        paraX: 0, startPageY: 0, columnXPt: 0, columnWidthPt: 200, pageH: 800, lineBoxH: () => 10,
      } as never);
    expect(first!.physicalLineIndex).toBe(second!.physicalLineIndex);
    expect(sharedLineFields(first!)).toEqual(sharedLineFields(second!));
    // Not every item of the line is raised (WORD_POSITIONED_RUN_LINE_BOX).
    expect(first!.sharedPosition).toBeUndefined();
    expect([first!.xOffset, second!.xOffset]).toEqual([0, 160]);
  });
});
