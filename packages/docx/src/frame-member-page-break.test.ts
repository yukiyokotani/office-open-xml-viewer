import { describe, it, expect } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { PaintNode } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxTextRun, FramePr, SectionProps } from './types';

// WORD_FRAME_MEMBER_PAGE_BREAK_SPLITS_FRAME: a later member of a shared text
// frame (ECMA-376 §17.3.1.11) with pageBreakBefore (§17.3.1.23) splits the
// frame. The members before it stay on the earlier page; the breaking member
// and those after it are the frame's continuation at the top of the next page,
// where the following body text wraps beside them.
//
// The layout mirrors the Windows Word controls: a 300pt square page with 20pt
// margins and a wrap="around" frame, w=120pt, hAnchor="margin" xAlign="right",
// vAnchor="text". The stub canvas makes a line exactly fontPx tall and a glyph
// fontPx wide, so a 10pt line is 10pt and the frame starts at x=160.

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8,
        fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8,
        actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, textAlign: 'left' as CanvasTextAlign,
    direction: 'ltr' as CanvasDirection,
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

const SECTION: SectionProps = {
  pageWidth: 300, pageHeight: 300,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

const FRAME: FramePr = {
  dropCap: 'none', lines: 1, wrap: 'around', hAnchor: 'margin', vAnchor: 'text',
  hRule: 'auto', hSpace: 0, vSpace: 0, w: 120, xAlign: 'right',
};

function para(text: string, extra: Partial<DocParagraph> = {}): BodyElement {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  const p: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [{ type: 'text', ...run } as DocParagraph['runs'][number]],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
    ...extra,
  };
  return { type: 'paragraph', ...p } as BodyElement;
}

const member = (text: string, pageBreakBefore = false): BodyElement =>
  para(text, { framePr: { ...FRAME }, ...(pageBreakBefore ? { pageBreakBefore: true } : {}) });

// Each word is 4 glyphs plus a space: 'Bnn ' + 4 × 'word ' is 24 glyphs
// (240pt), one line at the full 260pt measure but two beside the frame.
const bodyText = (label: string): string => `${label} word word word word`;

const textOf = (node: PaintNode): string => node.kind === 'paragraph'
  ? node.lines.flatMap((line) => line.placements)
      .filter((placement) => placement.kind === 'text')
      .map((placement) => placement.text).join('')
  : '';

type Placed = Readonly<{ page: number; x: number; y: number; lines: readonly Readonly<{ y: number; right: number }>[] }>;

function place(body: readonly BodyElement[]): Readonly<{ pages: number; at: Record<string, Placed> }> {
  const pages = layoutBodyModel(body, SECTION, makeCtx()).pages;
  const at: Record<string, Placed> = {};
  pages.forEach((page, pageIndex) => {
    for (const node of page.layers.body) {
      if (node.kind !== 'paragraph' || node.lines.length === 0) continue;
      const label = textOf(node).split(' ')[0]!;
      at[label] = Object.freeze({
        page: pageIndex,
        x: node.lines[0]!.bounds.xPt,
        y: node.lines[0]!.bounds.yPt,
        lines: node.lines.map((line) => ({
          y: line.bounds.yPt,
          right: line.bounds.xPt + line.bounds.widthPt,
        })),
      });
    }
  });
  return { pages: pages.length, at };
}

describe('pageBreakBefore on a later member of a shared text frame', () => {
  it('splits a mid-page frame at the breaking member and wraps the next page beside it', () => {
    const { pages, at } = place([
      para('A01'), para('A02'), para('A03'),
      member('M1'), member('M2', true),
      para(bodyText('B01')), para(bodyText('B02')), para(bodyText('B03')),
    ]);
    expect(pages).toBe(2);
    // Page 1: the body text, then the first member in its frame at the right.
    expect([at.A01, at.A02, at.A03, at.M1].map((item) => item!.page)).toEqual([0, 0, 0, 0]);
    expect(at.M1).toMatchObject({ x: 160, y: 50 });
    // Page 2: the continuation frame opens the page at the right and the body
    // text after the frame starts beside it, at the same top.
    expect(at.M2).toMatchObject({ page: 1, x: 160, y: 20 });
    expect(at.B01).toMatchObject({ page: 1, x: 20, y: 20 });
    expect(at.B01!.lines[0]!.right).toBeLessThanOrEqual(160);
    // Below the one-line frame the text has the full measure again.
    expect(at.B01!.lines.map((line) => line.y)).toEqual([20, 30]);
    expect(at.B02).toMatchObject({ page: 1, y: 40 });
    expect(at.B02!.lines).toHaveLength(1);
    expect(at.B03).toMatchObject({ page: 1, y: 50 });
  });

  it('counts members from the first laid-out one after a vanished empty mark', () => {
    // The vanished mark takes no layout (§17.3.2.41), so M1 is the first
    // member and M2's break still splits the frame.
    const { pages, at } = place([
      para('A01'),
      para('', { framePr: { ...FRAME }, runs: [], markVanish: true }),
      member('M1'), member('M2', true),
      para('B01'),
    ]);
    expect(pages).toBe(2);
    expect(at.M1).toMatchObject({ page: 0, x: 160, y: 30 });
    expect(at.M2).toMatchObject({ page: 1, x: 160, y: 20 });
    expect(at.B01).toMatchObject({ page: 1, x: 20, y: 20 });
  });

  it('keeps origin behaviour when the break starts a differing frame', () => {
    // Unmeasured, so kept as before WORD_FRAME_MEMBER_PAGE_BREAK_SPLITS_FRAME:
    // N2's framePr differs, so it is its own frame and keeps its break, but
    // M1 and N2 stay one frame run that follows its anchor B01; M1 is moved
    // off the page of the preceding text.
    const { pages, at } = place([
      para('A01'), para('A02'), para('A03'),
      member('M1'),
      para('N2', { framePr: { ...FRAME, w: 100 }, pageBreakBefore: true }),
      para(bodyText('B01')), para(bodyText('B02')),
    ]);
    expect(pages).toBe(3);
    expect(at.A03).toMatchObject({ page: 0, y: 40 });
    expect(at.M1).toMatchObject({ page: 1, x: 160, y: 20 });
    expect(at.N2).toMatchObject({ page: 2, x: 180, y: 20 });
    expect(at.B01).toMatchObject({ page: 2, x: 20, y: 20 });
    expect(at.B01!.lines).toEqual([{ y: 20, right: 160 }, { y: 30, right: 110 }]);
  });

  it('leaves the frames before the split on their page with the rest of their run', () => {
    // T1 is a differing text frame in the same run as M1. Once M2 splits the
    // shared frame, the run of T1 and M1 has no anchor after the break and
    // both stay where they were placed.
    const { pages, at } = place([
      para('A01'), para('A02'), para('A03'),
      para('T1', { framePr: { ...FRAME, w: 60, xAlign: 'left' } }),
      member('M1'), member('M2', true),
      para(bodyText('B01')),
    ]);
    expect(pages).toBe(2);
    expect(at.T1).toMatchObject({ page: 0, x: 20, y: 50 });
    expect(at.M1).toMatchObject({ page: 0, x: 160, y: 50 });
    expect(at.M2).toMatchObject({ page: 1, x: 160, y: 20 });
    expect(at.B01).toMatchObject({ page: 1, x: 20, y: 20 });
  });

  it('splits by the parser visibility of a vanished member holding an unavailable picture', () => {
    // The vanished mark does not swallow M2: its inline picture lays out
    // although its resource is unavailable, so its break splits the frame.
    const picture = {
      type: 'unavailableDrawing', resourceKind: 'image', widthPt: 10, heightPt: 10,
    } as unknown as DocParagraph['runs'][number];
    const { pages, at } = place([
      para('A01'), para('A02'), para('A03'),
      member('M1'),
      para('', { framePr: { ...FRAME }, runs: [picture], markVanish: true, pageBreakBefore: true }),
      member('M3'),
      para('B01'),
    ]);
    expect(pages).toBe(2);
    expect(at.M1).toMatchObject({ page: 0, x: 160, y: 50 });
    expect(at.M3).toMatchObject({ page: 1, x: 160 });
    expect(at.M3!.y).toBeGreaterThan(20);
    expect(at.B01).toMatchObject({ page: 1, x: 20, y: 20 });
  });

  it('keeps origin behaviour for a margin-anchored frame after a text-anchored one', () => {
    // Unmeasured: pageBreakBefore on a later member of a margin-anchored frame
    // is dropped as before, and the text-anchored frame before it is not moved.
    const margin: FramePr = { ...FRAME, vAnchor: 'margin', xAlign: 'left', y: 150 };
    const { pages, at } = place([
      para('A01'), para('A02'),
      para('T1', { framePr: { ...FRAME } }),
      para('M1', { framePr: { ...margin } }),
      para('M2', { framePr: { ...margin }, pageBreakBefore: true }),
      para(bodyText('B01')), para(bodyText('B02')),
    ]);
    expect(pages).toBe(1);
    expect([at.T1, at.M1, at.M2, at.B01, at.B02].map((item) => item!.page)).toEqual([0, 0, 0, 0, 0]);
    expect(at.T1).toMatchObject({ x: 160, y: 40 });
    expect(at.M1).toMatchObject({ x: 20, y: 170 });
    expect(at.M2).toMatchObject({ x: 20, y: 180 });
  });

  it('splits a frame whose first member ends a full page', () => {
    // 25 body lines fill 20..270; the first member takes the last line.
    const leading = Array.from({ length: 25 }, (_, index) =>
      para(`A${String(index + 1).padStart(2, '0')}`));
    const { pages, at } = place([
      ...leading,
      member('M1'), member('M2', true),
      para('B01'), para('B02'), para('B03'),
    ]);
    expect(pages).toBe(2);
    expect(at.A25).toMatchObject({ page: 0, y: 260 });
    expect(at.M1).toMatchObject({ page: 0, x: 160, y: 270 });
    expect(at.M2).toMatchObject({ page: 1, x: 160, y: 20 });
    expect([at.B01, at.B02, at.B03].map((item) => [item!.page, item!.y]))
      .toEqual([[1, 20], [1, 30], [1, 40]]);
  });

  it('keeps the members after the breaking one in the continuation frame', () => {
    const { pages, at } = place([
      para('A01'), para('A02'), para('A03'),
      member('M1'), member('M2', true), member('M3'),
      para(bodyText('B01')), para(bodyText('B02')), para(bodyText('B03')),
    ]);
    expect(pages).toBe(2);
    expect(at.M1).toMatchObject({ page: 0, x: 160, y: 50 });
    expect(at.M2).toMatchObject({ page: 1, x: 160, y: 20 });
    expect(at.M3).toMatchObject({ page: 1, x: 160, y: 30 });
    // B01 wraps beside both continuation lines (20..40), then B02 follows.
    expect(at.B01).toMatchObject({ page: 1, x: 20, y: 20 });
    expect(at.B01!.lines.map((line) => line.y)).toEqual([20, 30]);
    expect(at.B01!.lines.every((line) => line.right <= 160)).toBe(true);
    expect(at.B02).toMatchObject({ page: 1, y: 40 });
  });
});
