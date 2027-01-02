import { describe, expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, FramePr, SectionProps } from './types';

// The box of a bordered frame (ECMA-376 §17.3.1.11), as public specimen
// docx-049 and its Word for Windows PDF show it. The stub canvas makes a line
// exactly 10pt tall and a glyph 10pt wide.

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText: (text: string) => ({
      width: [...text].length * px(),
      fontBoundingBoxAscent: px() * 0.8, fontBoundingBoxDescent: px() * 0.2,
      actualBoundingBoxAscent: px() * 0.8, actualBoundingBoxDescent: px() * 0.2,
    }),
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
  } as unknown as CanvasRenderingContext2D;
}

const SECTION: SectionProps = {
  pageWidth: 300, pageHeight: 300,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};
const FRAME: FramePr = {
  dropCap: 'none', lines: 1, wrap: 'around', hAnchor: 'margin', vAnchor: 'text',
  hRule: 'exact', h: 36, hSpace: 10, vSpace: 0, w: 120, x: 0, y: 0,
};
const edge = { style: 'single', width: 1, space: 0, color: '000000' };
const BOX = { top: edge, left: edge, bottom: edge, right: edge, between: null };

function para(text: string, extra: Record<string, unknown> = {}): BodyElement {
  return {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [{
      type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null,
    } as DocParagraph['runs'][number]],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics', ...extra,
  } as unknown as BodyElement;
}

function frameAndText(frame: Partial<FramePr>, members: readonly Record<string, unknown>[]) {
  const { pages } = layoutBodyModel([
    ...members.map((extra) => para('frame', { framePr: { ...FRAME, ...frame }, ...extra })),
    para('text beside the frame'),
  ], SECTION, makeCtx());
  const nodes = pages.flatMap((page) => page.layers.body) as ParagraphLayout[];
  return { frames: nodes.slice(0, members.length), text: nodes.at(-1)! };
}
const edges = (layout: ParagraphLayout) => Object.fromEntries(layout.borders.map((border) =>
  [border.edge, [border.from.xPt, border.from.yPt, border.to.xPt, border.to.yPt]]));

describe('word-exact-frame-box', () => {
  it('reaches the bottom of an exact frame with borders, fill and clip', () => {
    const { frames: [frame] } = frameAndText({}, [{ borders: BOX, shading: '12bfd8' }]);
    expect(frame!.inkBounds).toMatchObject({ yPt: 20, heightPt: 35.5 });
    expect(edges(frame!)).toEqual({
      top: [17.5, 20, 142.5, 20], bottom: [17.5, 55.5, 142.5, 55.5],
      left: [18, 20, 18, 55.5], right: [142, 20, 142, 55.5],
    });
    const clip = frame!.clipBounds!;
    expect(clip.xPt).toBeLessThanOrEqual(17.5);
    expect(clip.xPt + clip.widthPt).toBeGreaterThanOrEqual(142.5);
    expect([clip.yPt, clip.yPt + clip.heightPt]).toEqual([19.5, 56]);
  });

  it('hides the bottom border below lines that fill the frame, as in F4 of docx-049', () => {
    const { frames: [frame] } = frameAndText({ h: 10 }, [{ borders: BOX }]);
    const clip = frame!.clipBounds!;
    expect(edges(frame!)['bottom']![1]).toBe(30);
    expect(clip.yPt + clip.heightPt).toBe(30);
  });

  it('stretches the last paragraph of the frame only', () => {
    const { frames } = frameAndText({}, [{ shading: 'ff0000' }, { shading: '00ff00' }]);
    expect(frames.map((frame) => [frame.inkBounds.yPt, frame.inkBounds.heightPt])).toEqual([[20, 10], [30, 26]]);
  });

  it('keeps the box at the lines of a frame they fill, and in a frame of automatic height', () => {
    for (const frame of [{ h: 10 }, { hRule: 'auto' as const, h: undefined }]) {
      const { frames: [layout] } = frameAndText(frame, [{ borders: BOX }]);
      expect(edges(layout!)['bottom']![1]).toBe(30);
    }
  });

  it('clips a plain frame to its own bounds', () => {
    const { frames: [frame] } = frameAndText({}, [{}]);
    expect(frame!.clipBounds).toEqual({ xPt: 20, yPt: 20, widthPt: 120, heightPt: 36 });
  });
});

describe('word-bordered-frame-text-clearance', () => {
  const startOf = (text: ParagraphLayout) => text.lines[0]!.placements[0]!.bounds!.xPt;
  it.each([
    ['no borders', null, 150],
    ['a box', BOX, 152.5],
    ['top and bottom borders', { ...BOX, left: null, right: null }, 150],
    ['a left border', { ...BOX, right: null }, 150],
    ['a wide right border with w:space', { ...BOX, right: { ...edge, width: 3, space: 4 } }, 158.5],
  ])('starts the text w:hSpace from the outer edge of a frame with %s', (_, borders, startPt) => {
    for (const hRule of ['exact', 'auto'] as const) {
      const { text } = frameAndText({ hRule }, [{ borders }]);
      expect(startOf(text)).toBe(startPt);
    }
  });
});
