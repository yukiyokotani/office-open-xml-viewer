import { describe, expect, it } from 'vitest';
import {
  buildSegments,
  layoutLines,
  type LayoutSeg,
  type LayoutTextSeg,
} from './line-layout.js';
import { resolveFitTextSegments } from './line-breaker/segment-builder.js';
import type { DocRun, DocxTextRun } from './types.js';

function textRun(text: string, extra: Partial<DocxTextRun> = {}): DocRun {
  return {
    type: 'text',
    text,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontSize: 12,
    color: null,
    fontFamily: 'serif',
    isLink: false,
    background: null,
    vertAlign: null,
    allCaps: false,
    smallCaps: false,
    doubleStrikethrough: false,
    ...extra,
  } as unknown as DocRun;
}

function makeLinearCtx(): CanvasRenderingContext2D {
  let font = '12px serif';
  const ctx = {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText(text: string) {
      const px = Number(/([\d.]+)px/.exec(font)?.[1] ?? 12);
      return {
        width: [...text].length * px,
        fontBoundingBoxAscent: px * 0.8,
        fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8,
        actualBoundingBoxDescent: px * 0.2,
      } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

function textSegments(segs: LayoutSeg[]): LayoutTextSeg[] {
  return segs.filter((seg): seg is LayoutTextSeg => 'text' in seg);
}

const ID = -1431456512;
const ENV = { pageIndex: 0, totalPages: 1 };

function fitRuns(prefix = false): DocRun[] {
  const fit = { fitTextVal: 2400, fitTextId: ID, charSpacing: 4.8 };
  return [
    ...(prefix ? [textRun('X')] : []),
    textRun('氏名又は', fit),
    textRun('名', fit),
    textRun('称', fit),
  ];
}

describe('ECMA-376 §17.3.2.14 fitText layout integration', () => {
  it('assigns one stable run-level region across script-split segments', () => {
    const segs = textSegments(buildSegments([
      textRun('AB氏', { fitTextVal: 2400, fitTextId: ID }),
      textRun('名', { fitTextVal: 2400, fitTextId: ID }),
    ], ENV));

    expect(segs).toHaveLength(3); // latin + eastAsia from run 0, eastAsia from run 1
    expect(new Set(segs.map((seg) => seg.fitTextRegionIndex)).size).toBe(1);
    expect(segs[0].fitTextRunIndex).toBe(segs[1].fitTextRunIndex);
    expect(segs[2].fitTextRunIndex).not.toBe(segs[0].fitTextRunIndex);
    expect(segs.map((seg) => seg.joinPrev)).toEqual([undefined, true, true]);
  });

  it('folds one cross-run per-gap into the canonical segment advances', () => {
    const lines = layoutLines(makeLinearCtx(), buildSegments(fitRuns(), ENV), 1000, 0, 1);
    const segs = textSegments(lines[0].segments);

    expect(lines).toHaveLength(1);
    expect(segs).toHaveLength(3);
    expect(segs.map((seg) => seg.fitTextPerGapPx)).toEqual([9.6, 9.6, 9.6]);
    expect(segs[0].measuredWidth).toBeCloseTo(86.4, 9);
    expect(segs[1].measuredWidth).toBeCloseTo(21.6, 9);
    expect(segs[2].measuredWidth).toBeCloseTo(12, 9);
    expect(segs.reduce((sum, seg) => sum + seg.measuredWidth, 0)).toBeCloseTo(120, 9);
  });

  it('moves the fixed-width region as one atomic unit', () => {
    const lines = layoutLines(makeLinearCtx(), buildSegments(fitRuns(true), ENV), 125, 0, 1);

    expect(lines).toHaveLength(2);
    expect(textSegments(lines[0].segments).map((seg) => seg.text)).toEqual(['X']);
    expect(textSegments(lines[1].segments).map((seg) => seg.text)).toEqual(['氏名又は', '名', '称']);
    expect(textSegments(lines[1].segments).reduce((sum, seg) => sum + seg.measuredWidth, 0))
      .toBeCloseTo(120, 9);
  });

  it('computes the scale-relative per-gap at scale 2', () => {
    const painted = layoutLines(
      makeLinearCtx(), buildSegments(fitRuns(), ENV), 2000, 0, 2,
    );
    const segs = textSegments(painted[0].segments);

    expect(segs[0].fitTextPerGapPx).toBeCloseTo(19.2, 9);
    expect(segs.reduce((sum, seg) => sum + seg.measuredWidth, 0)).toBeCloseTo(240, 9);
  });

  it('computes a single-glyph region cell at scale 2', () => {
    const measured = layoutLines(
      makeLinearCtx(),
      buildSegments([textRun('氏', { fitTextVal: 2400 })], ENV),
      2000,
      0,
      2,
    );

    expect(textSegments(measured[0].segments)[0].measuredWidth).toBeCloseTo(240, 9);
  });

  it('compresses a cross-run region through the w:w glyph scale (docx-038 shape)', () => {
    // 法人の場合は + 代表者の氏名: 12 glyphs (Σ 144 px) into 8 full-width
    // characters (96 pt = 1920 twips). Each glyph is scaled 96/144 and the
    // pitch carries no negative gap, so glyphs do not overlap.
    const fit = { fitTextVal: 1920, fitTextId: 2 };
    const lines = layoutLines(
      makeLinearCtx(),
      buildSegments([textRun('法人の場合は', fit), textRun('代表者の氏名', fit), textRun('後')], ENV),
      1000, 0, 1,
    );
    const segs = textSegments(lines[0].segments);
    expect(segs[0].charScale).toBeCloseTo(2 / 3, 9);
    expect(segs[1].charScale).toBeCloseTo(2 / 3, 9);
    expect(segs[0].fitTextPerGapPx).toBe(0);
    expect(segs[0].measuredWidth).toBeCloseTo(48, 9);
    expect(segs[0].measuredWidth + segs[1].measuredWidth).toBeCloseTo(96, 9);
    expect(segs[2].charScale ?? 1).toBe(1);
  });

  it('re-resolving the same segments starts from the authored w:w, not the compressed scale', () => {
    // 12 glyphs at w:w 80% into 1920 twips (96 pt). Pass 1 measures 12 px per
    // glyph (natural 115.2 px) and compresses by 96/115.2. Pass 2 measures 10 px
    // per glyph (natural 96 px at the authored 80%), so the region fits exactly:
    // the scale must return to 0.8 with no gap. Starting from the compressed
    // scale instead would see 80 px and expand with gaps.
    const segs = textSegments(buildSegments(
      [textRun('法人の場合は代表者の氏名', { fitTextVal: 1920, fitTextId: 2, charScale: 0.8 })], ENV,
    ));
    resolveFitTextSegments(segs, 1, (segment) => [...segment.text].length * 12);
    expect(segs[0].charScale).toBeCloseTo(0.8 * (96 / 115.2), 9);
    const secondNatural = (segment: LayoutTextSeg) => [...segment.text].length * 10;
    resolveFitTextSegments(segs, 1, secondNatural);
    expect(segs[0].charScale).toBeCloseTo(0.8, 9);
    expect(segs[0].fitTextPerGapPx).toBeCloseTo(0, 9);
    expect(secondNatural(segs[0]) * segs[0].charScale! + 11 * segs[0].fitTextPerGapPx!).toBeCloseTo(96, 9);
  });;
});
