import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { paintLayoutPage } from './paint/canvas-page.js';
import type {
  BodyElement,
  DocParagraph,
  DocxTextRun,
  DocxDocumentModel,
  SectionProps,
} from './types';

// ─────────────────────────────────────────────────────────────────────────────
// ECMA-376 §17.3.2.35 `<w:spacing>` / §17.3.2.43 `<w:w>` must reach the actual
// GLYPH DRAW on every paint branch, and the FOLLOWING run's pen position must
// coincide with the previous run's painted extent (measure==paint at the run
// boundary, the sample-34 overlap contract). The advance-model unit tests
// (charspacing-advance.test.ts) derive both sides from segAdvanceWidth, so they
// cannot catch a paint branch that forgets ctx.letterSpacing or advances glyphs
// by the natural width — these tests drive renderDocumentToCanvas end-to-end
// with a recording canvas and assert on the recorded fillText calls instead.
//
// Four paint branches (renderer.ts drawLine segment loop):
//   1. horizontal common single-fillText (no grid, no justify)
//   2. horizontal docGrid character-grid branch (grid pitch + char spacing)
//   3. horizontal §17.18.44 justify branch (distributed pitch + char spacing)
//   4. vertical tbRl branch (drawVerticalRun per-glyph advance)
// ─────────────────────────────────────────────────────────────────────────────

import { makeRecordingCanvas, type FillCall } from './test-support/recording-canvas.test-support.js';

const FONT_PX = 20;

function textRun(text: string, extra: Partial<DocxTextRun> = {}): DocxTextRun {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: FONT_PX, color: null, fontFamily: 'NotInMetrics', isLink: false,
    background: null, vertAlign: null, hyperlink: null, ...extra,
  };
}

type DocRun = DocParagraph['runs'][number];

function para(runs: DocxTextRun[], alignment = 'left'): BodyElement {
  const p: DocParagraph = {
    alignment, indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: runs.map((r) => ({ type: 'text', ...r }) as DocRun),
    defaultFontSize: FONT_PX, defaultFontFamily: 'NotInMetrics', widowControl: false,
  } as DocParagraph;
  return { type: 'paragraph', ...p } as BodyElement;
}

function section(extra: Partial<SectionProps> = {}): SectionProps {
  return {
    pageWidth: 600, pageHeight: 600, marginTop: 0, marginRight: 0, marginBottom: 0,
    marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false,
    evenAndOddHeaders: false, ...extra,
  } as SectionProps;
}

function doc(body: BodyElement[], sec: SectionProps): DocxDocumentModel {
  return {
    section: sec, body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as unknown as DocxDocumentModel;
}

/** An alignment WORD_LINE_END_PUNCTUATION_OVERHANG leaves on the unconditional compression. */
const UNCONDITIONAL = 'lowKashida';

async function render(
  body: BodyElement[],
  sec: SectionProps = section(),
): Promise<FillCall[]> {
  const { canvas, fills } = makeRecordingCanvas();
  await renderDocumentToCanvas(doc(body, sec), canvas, 0, { dpr: 1, width: 600 });
  return fills;
}

/** Ink extent of every drawn glyph (a full cell unless `inks` names it). */
function glyphInk(fills: FillCall[], inks: Record<string, [number, number]>) {
  const ink: Array<{ text: string; y: number; left: number; right: number }> = [];
  for (const fill of fills) {
    let pen = fill.x + fill.translateX;
    for (const glyph of fill.text) {
      const [left, right] = inks[glyph] ?? [0, FONT_PX];
      ink.push({ text: glyph, y: fill.y + fill.translateY, left: pen + left, right: pen + right });
      pen += FONT_PX + parseFloat(fill.letterSpacing);
    }
  }
  return ink;
}

function drawOf(fills: FillCall[], text: string): FillCall {
  const f = fills.find((c) => c.text === text);
  expect(f, `a fillText drew ${JSON.stringify(text)}`).toBeDefined();
  return f as FillCall;
}

/** Effective x (page space) of the fills the vertical per-glyph draw produced:
 *  the accumulated translate at fill time. Constant page-level offsets cancel
 *  when the caller diffs consecutive values. */
function glyphCenters(fills: FillCall[], chars: string[]): number[] {
  return chars.map((ch) => drawOf(fills, ch).translateX);
}

describe('run charSpacing/charScale reach the painted glyphs on every branch', () => {
  it('paints full-width punctuation with the same compressed advance used by layout', async () => {
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([
        textRun('甲乙．', { charSpacing: -0.2 }),
        textRun('次'),
      ], UNCONDITIONAL)], section()),
      settings: { characterSpacingControl: 'compressPunctuation' },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    const punctuation = drawOf(fills, '甲乙．');
    const following = drawOf(fills, '次');
    // The synthetic selected glyph exposes a tight 10pt trailing sidebearing:
    // (3 × 20) + (3 × -0.2) - 10 = 49.4pt. The compressed punctuation
    // stays joined to its preceding text so the browser preserves contextual
    // shaping at that boundary; only the retained trailing advance is trimmed.
    expect(punctuation.letterSpacing).toBe('-0.2px');
    expect(following.x - punctuation.x).toBeCloseTo(49.4, 5);
  });

  it('paints consecutive compressed kana and closing punctuation as one retained group', async () => {
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([
        textRun('希望しない）'),
        textRun('次'),
      ], UNCONDITIONAL)], section()),
      settings: {
        characterSpacingControl: 'compressPunctuationAndJapaneseKana',
      },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    expect(drawOf(fills, 'しない）').letterSpacing).toBe('-10px');
    expect(fills.some(({ text }) => text === '）')).toBe(false);
    expect(drawOf(fills, '次').x).toBeCloseTo(80, 5);
  });

  it('paints a single internal punctuation compression at its retained cluster offsets', async () => {
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([textRun('甲、乙')], UNCONDITIONAL)], section()),
      settings: { characterSpacingControl: 'compressPunctuation' },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    const first = drawOf(fills, '甲');
    const punctuation = drawOf(fills, '、');
    const following = drawOf(fills, '乙');
    expect(punctuation.letterSpacing).toBe('-10px');
    expect(punctuation.x - first.x).toBeCloseTo(20, 5);
    expect(following.x - first.x).toBeCloseTo(30, 5);
  });

  it('does not compress a contextually half-width closing parenthesis to zero advance', async () => {
    const followingGlyphLeftInsetPx = 3;
    const { canvas, fills } = makeRecordingCanvas({
      followingGlyphLeftInsetPx,
      closingPunctuationPairKerningPx: 10,
    });
    const model = {
      ...doc([para([textRun('本文。）次')], UNCONDITIONAL)], section()),
      settings: { characterSpacingControl: 'compressPunctuation' },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    const closingParenthesis = drawOf(fills, '）');
    const following = drawOf(fills, '次');
    const closingInkRightPx = closingParenthesis.x + FONT_PX / 2;
    const followingInkLeftPx = following.x + followingGlyphLeftInsetPx;

    expect(closingParenthesis.letterSpacing).toBe('0px');
    expect(following.x - closingParenthesis.x).toBeCloseTo(10, 5);
    expect(followingInkLeftPx).toBeGreaterThanOrEqual(closingInkRightPx);
  });

  // Canvas kerns 。） in one fillText (Chrome's text-spacing-trim), and the
  // contextual prefix measurement assigns that kerning to ）. Paint must not
  // kern the pair again by drawing both marks in one call: neither when the
  // pair ends the paragraph (no glyph follows to bound ）'s compression) nor
  // when a kerning smaller than the compression leaves both marks with equal
  // adjustments.
  it.each([
    ['mid-line, split runs', ['本文。', '）', '次'], 10, 10],
    ['paragraph end, split runs', ['本文。', '）'], 10, 10],
    ['paragraph end, one run', ['本文。）'], 10, 10],
    ['equal adjustments, paragraph end', ['本文。', '）'], 15, 5],
    ['equal adjustments, one run', ['本文。）'], 15, 5],
    ['equal adjustments, before a tab', ['本文。', '）', '\t', '次'], 15, 5],
  ] as const)('keeps a kerned closing pair apart after compression (%s)', async (
    _name, texts, fullStopInkRightPx, pairKerningPx,
  ) => {
    const { canvas, fills } = makeRecordingCanvas({
      closingPunctuationPairKerningPx: pairKerningPx,
      fullStopInkRightPx,
    });
    const model = {
      ...doc([para(texts.map((text) => textRun(text)), 'both')], section()),
      settings: { characterSpacingControl: 'compressPunctuation' },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    // Pen position of every painted glyph as the platform places it: the
    // synthetic advance, less the pair kerning on the first mark of a 。）
    // drawn by the same call, plus the operation's letterSpacing.
    const pens = new Map<string, number>();
    for (const fill of fills) {
      const glyphs = [...fill.text];
      let pen = fill.x;
      glyphs.forEach((glyph, index) => {
        pens.set(glyph, pen);
        pen += FONT_PX - (glyph === '。' && glyphs[index + 1] === '）' ? pairKerningPx : 0)
          + parseFloat(fill.letterSpacing);
      });
    }
    // ） starts after 。's ink.
    expect(pens.get('）')! - pens.get('。')!).toBeGreaterThanOrEqual(fullStopInkRightPx - 1e-6);
  });

  it('keeps on-demand compression within the closing pair clearance', async () => {
    // WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND draws on the same reduction
    // the unconditional path paints, bounded by the ink of the next glyph:
    // either 次 wraps or it starts after the ink of ）.
    const { canvas, fills } = makeRecordingCanvas({ closingPunctuationPairKerningPx: 10 });
    const model = {
      ...doc([para([textRun('本文。）次')], 'both')], section({ pageWidth: 82 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 82 });

    const pens = new Map<string, { x: number; y: number }>();
    for (const fill of fills) {
      let pen = fill.x + fill.translateX;
      const glyphs = [...fill.text];
      glyphs.forEach((glyph, index) => {
        pens.set(glyph, { x: pen, y: fill.y + fill.translateY });
        pen += FONT_PX - (glyph === '。' && glyphs[index + 1] === '）' ? 10 : 0) + parseFloat(fill.letterSpacing);
      });
    }
    const closing = pens.get('）')!;
    const following = pens.get('次')!;
    if (following.y === closing.y) {
      expect(following.x).toBeGreaterThanOrEqual(closing.x + FONT_PX / 2 - 1e-6);
    }
  });

  it('gives an opening bracket no on-demand compression where the unconditional path has none', async () => {
    // （ condensed by 4 px, its ink ending 16 px into its cell: no capacity
    // may come out of its leading blank and land after its ink.
    const { canvas, fills } = makeRecordingCanvas();
    const context = canvas.getContext('2d') as unknown as { measureText: (text: string) => TextMetrics };
    const measure = context.measureText;
    context.measureText = (text: string) => {
      const metrics = measure(text);
      return text === '（' ? { ...metrics, actualBoundingBoxLeft: -4, actualBoundingBoxRight: 16 } as TextMetrics : metrics;
    };
    const model = {
      ...doc([para([textRun('甲甲甲甲'), textRun('（', { charSpacing: -4 }), textRun('丙丁戊己')], 'both')], section({ pageWidth: 115 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 115 });

    const ink = glyphInk(fills, { '（': [4, 16] });
    for (let index = 1; index < ink.length; index += 1) {
      if (ink[index]!.y !== ink[index - 1]!.y) continue;
      expect(ink[index]!.left).toBeGreaterThanOrEqual(ink[index - 1]!.right - 1e-6);
    }
  });

  it('gives a hanging mark of a later run no share of an earlier admission', async () => {
    // The line is admitted with 丙丁 in the first run; the 、 of the next run
    // (a formatting seam) hangs past the end and lends nothing.
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([textRun('甲甲甲甲、丙丁'), textRun('、戊己', { kerning: 10 })], 'both')], section({ pageWidth: 136 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 136 });

    const ink = glyphInk(fills, { '、': [0, FONT_PX / 2] });
    const first = ink.filter((glyph) => glyph.y === ink[0]!.y);
    expect(first.map((glyph) => glyph.text).join('')).toBe('甲甲甲甲、丙丁、');
    for (const glyph of first.slice(0, -1)) expect(glyph.right).toBeLessThanOrEqual(136 + 1e-6);
  });

  it.each([[' ', 'U+0020'], ['\u3000', 'U+3000']])('finds a hanging mark behind line-end whitespace %j (%s)', async (space) => {
    // The 、 before the hanging space still hangs and lends nothing.
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([textRun(`甲甲甲甲、丙丁、${space}戊己`)], 'both')], section({ pageWidth: 136 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 136 });

    const ink = glyphInk(fills, { '、': [0, FONT_PX / 2], ' ': [0, 0], '\u3000': [0, 0] });
    const first = ink.filter((glyph) => glyph.y === ink[0]!.y && glyph.text.trim().length > 0);
    expect(first.map((glyph) => glyph.text).join('')).toBe('甲甲甲甲、丙丁、');
    for (const glyph of first.slice(0, -1)) expect(glyph.right).toBeLessThanOrEqual(136 + 1e-6);
  });

  it.each([
    ['left', 80, 80],
    ['right', 120, 60],
    ['center', 100, 60],
    ['decimal', 120, 60],
  ] as const)('lends nothing across a %s tab at %ipx', async (alignment, pos, x) => {
    // 、 before the stop never buys room after it: 丙 keeps its place after
    // the tab and the overflow wraps.
    const { canvas, fills } = makeRecordingCanvas();
    const text = alignment === 'left' ? '甲、乙\t丙丁戊' : '甲、乙\t丙丁戊己';
    const body = para([textRun(text)], 'both') as BodyElement & { tabStops: unknown };
    body.tabStops = [{ pos, alignment, leader: 'none' }];
    const model = {
      ...doc([body], section({ pageWidth: 136 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 136 });

    const ink = glyphInk(fills, { '、': [0, FONT_PX / 2] });
    expect(ink.find((entry) => entry.text === '丙')!.left).toBeGreaterThanOrEqual(x - 1e-6);
    for (const entry of ink.filter((item) => item.y === ink[0]!.y)) expect(entry.right).toBeLessThanOrEqual(136 + 1e-6);
    // As on main: the last character wraps.
    const last = ink.find((entry) => entry.text === [...text].at(-1))!;
    expect(last.y).toBeGreaterThan(ink[0]!.y);
  });

  it('lends nothing across a default-grid tab', async () => {
    // No custom stop: the tab goes to the 36 pt default grid (72 px here).
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([textRun('甲、乙\t丙丁戊')], 'both')], section({ pageWidth: 128 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 128 });

    const ink = glyphInk(fills, { '、': [0, FONT_PX / 2] });
    expect(ink.find((entry) => entry.text === '丙')!.left).toBeGreaterThanOrEqual(72 - 1e-6);
    for (const entry of ink.filter((item) => item.y === ink[0]!.y)) expect(entry.right).toBeLessThanOrEqual(128 + 1e-6);
  });

  // Windows Word controls, 20-unit cells, a 72-unit default tab interval:
  // every tab and positional tab is resolved from the pen at the marks'
  // natural cell, and a fitText region or an inline object is a unit the
  // marks may compress to keep. Each entry: id, band, stops, runs, expected
  // [glyph, left, line] triples (line 1-based).
  const ptab = (relativeTo: string) => ({ type: 'ptab', alignment: 'center', relativeTo, leader: 'none', fontSize: FONT_PX } as unknown as DocxTextRun);
  const picture = { type: 'image', imagePath: 'word/media/p.png', mimeType: 'image/png', widthPt: 40, heightPt: 10 } as unknown as DocxTextRun;
  it.each([
    ['default stop after the natural pen', 180, [], () => [textRun('甲甲、乙\t丙丁')], [['丙', 144, 1], ['丁', 0, 2]]],
    ['right then left stop', 165, [['right', 120], ['left', 144]], () => [textRun('甲、乙\t丙、丁\t戊')], [['丙', 60, 1], ['戊', 144, 1]]],
    ['text overflowing before a left stop', 238, [['left', 214]], () => [textRun('甲、乙、丙、丁、戊、己、庚\t辛')], [['庚', 0, 2], ['辛', 214, 2]]],
    ['a left stop the compressed line would reach', 250, [['left', 214]], () => [textRun('甲、乙、丙、丁、戊、己、庚\t辛')], [['庚', 230, 1], ['辛', 214, 2]]],
    ['a left stop with an overflowing cell', 136, [['left', 80]], () => [textRun('甲、乙\t丙丁戊')], [['丙', 80, 1], ['戊', 0, 2]]],
    ['a margin-centered ptab past the natural pen', 150, [], () => [textRun('甲、乙'), ptab('margin'), textRun('丙丁')], [['乙', 40, 1], ['丙', 60, 1]]],
    ['a margin-centered ptab before a mark', 155, [], () => [textRun('甲、乙'), ptab('margin'), textRun('丙、丁')], [['丙', 60, 1], ['丁', 100, 1]]],
    ['an indent-centered ptab before a mark', 155, [], () => [textRun('甲、乙'), ptab('indent'), textRun('丙、丁')], [['丙', 60, 1], ['丁', 100, 1]]],
    ['a margin-centered ptab with room', 170, [], () => [textRun('甲、乙'), ptab('margin'), textRun('丙丁')], [['丙', 65, 1]]],
    ['a fitText region', 95, [], () => [textRun('甲、乙'), textRun('丙丁', { fitTextVal: 800, fitTextId: 9 } as Partial<DocxTextRun>)], [['乙', 35, 1], ['丙', 55, 1]]],
    ['an inline picture', 95, [], () => [textRun('甲、乙'), picture], [['乙', 35, 1]]],
  ] as const)('resolves %s as Word does', async (_name, band, stops, runs, expected) => {
    const { canvas, fills } = makeRecordingCanvas();
    const body = para([...runs()], 'both') as BodyElement & { tabStops: unknown };
    body.tabStops = stops.map(([alignment, pos]) => ({ pos, alignment, leader: 'none' }));
    const model = {
      ...doc([body], section({ pageWidth: band })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15, defaultTabStop: 72 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: band });

    const ink = glyphInk(fills, {});
    const lines = [...new Set(ink.map((glyph) => glyph.y))];
    for (const [text, left, line] of expected) {
      const glyph = ink.find((entry) => entry.text === text)!;
      expect([glyph.left, lines.indexOf(glyph.y) + 1]).toEqual([expect.closeTo(left, 6), line]);
    }
  });

  it.each([false, true])('keeps an admitted line before a tab (bidi %s)', async (bidi) => {
    // 甲甲、乙 is kept in 76 by compressing 、; the tab cannot join that
    // line without taking the capacity it spent, so it starts line 2.
    const { canvas, fills } = makeRecordingCanvas();
    const body = para([textRun('甲甲、乙\t丙丁')], 'both') as BodyElement & { bidi?: boolean };
    body.bidi = bidi;
    const model = {
      ...doc([body], section({ pageWidth: 76 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15, defaultTabStop: 72 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 76 });

    const ink = glyphInk(fills, { '、': [0, FONT_PX / 2] });
    const first = ink.filter((glyph) => glyph.y === ink[0]!.y);
    expect(first.map((glyph) => glyph.text).join('')).toBe('甲甲、乙');
    for (const glyph of first) {
      expect(glyph.left).toBeGreaterThanOrEqual(-1e-6);
      expect(glyph.right).toBeLessThanOrEqual(76 + 1e-6);
    }
  });

  it('lends no on-demand capacity from a fitText region', async () => {
    // 甲） fitted to 40 pt with +4.8 pt spacing keeps its 40 pt: the spacing
    // its fixed width excludes is no blank to take, so 乙 wraps.
    const { canvas, fills } = makeRecordingCanvas();
    const fit = { fitTextVal: 800, fitTextId: 7, charSpacing: 4.8 };
    const model = {
      ...doc([para([textRun('甲）', fit), textRun('乙丙、丁')], 'both')], section({ pageWidth: 58 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 58 });

    const ink = glyphInk(fills, {});
    const fitted = ink.find((glyph) => glyph.text === '甲')!;
    const next = ink.find((glyph) => glyph.text === '乙')!;
    if (next.y === fitted.y) expect(next.left - fitted.left).toBeGreaterThanOrEqual(40 - 1e-6);
  });

  it('takes at most half of its spaced cell from a mark with positive run spacing', async () => {
    // Half of the 20 px cell and its 4 px spacing: 丙 stays after the ink of ）.
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([textRun('甲甲甲甲'), textRun('）', { charSpacing: 4 }), textRun('丙丁')], 'both')], section({ pageWidth: 119 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 119 });

    const ink = glyphInk(fills, {});
    const mark = ink.findIndex((glyph) => glyph.text === '）');
    const next = ink[mark + 1]!;
    if (next.y === ink[mark]!.y) expect(next.left - ink[mark]!.left).toBeGreaterThanOrEqual((FONT_PX + 4) / 2 - 1e-6);
  });

  it('gives a mark hanging past the line end no share of the admitted compression', async () => {
    // 4 px of overflow before the hanging 、 come from the 、 inside the line.
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([textRun('甲甲甲甲、丙丁、戊己')], 'both')], section({ pageWidth: 136 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 136 });

    const ink = glyphInk(fills, { '、': [0, FONT_PX / 2] });
    const first = ink.filter((glyph) => glyph.y === ink[0]!.y);
    expect(first.map((glyph) => glyph.text).join('')).toBe('甲甲甲甲、丙丁、');
    for (const glyph of first.slice(0, -1)) expect(glyph.right).toBeLessThanOrEqual(136 + 1e-6);
  });

  it('keeps adjacent on-demand marks from spending one clearance twice', async () => {
    // ） condensed by 6 pt, then （, in a band that admits the line with
    // more than the room between their inks: each mark may take only what
    // the unconditional path would paint for it, so no ink overlaps.
    const { canvas, fills } = makeRecordingCanvas();
    const context = canvas.getContext('2d') as unknown as { measureText: (text: string) => TextMetrics };
    const measure = context.measureText;
    // The ink of a lone （ starts half an em into its cell; ） ends half an em in.
    context.measureText = (text: string) => {
      const metrics = measure(text);
      return text === '（' ? { ...metrics, actualBoundingBoxLeft: -metrics.width / 2 } as TextMetrics : metrics;
    };
    const model = {
      ...doc([para([textRun('甲甲甲甲'), textRun('）', { charSpacing: -6 }), textRun('（丙丁戊己')], 'both')], section({ pageWidth: 179 })),
      settings: { characterSpacingControl: 'compressPunctuation', compatibilityMode: 15 },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 179 });

    const ink = glyphInk(fills, { '（': [FONT_PX / 2, FONT_PX], '）': [0, FONT_PX / 2] });
    for (let index = 1; index < ink.length; index += 1) {
      if (ink[index]!.y !== ink[index - 1]!.y) continue;
      expect(ink[index]!.left).toBeGreaterThanOrEqual(ink[index - 1]!.right - 1e-6);
    }
  });

  it('preserves authored run spacing instead of layering punctuation compression over it', async () => {
    const { canvas, fills } = makeRecordingCanvas();
    const authoredText = '独自文面の配置を確認します）。';
    const model = {
      ...doc([para([
        textRun(authoredText, { charSpacing: 0.4 }),
        textRun('次'),
      ])], section()),
      settings: {
        characterSpacingControl: 'compressPunctuation',
      },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    const authored = drawOf(fills, authoredText);
    const following = drawOf(fills, '次');
    expect(authored.letterSpacing).toBe('0.4px');
    expect(fills.some(({ text }) => text === '）')).toBe(false);
    expect(fills.some(({ text }) => text === '。')).toBe(false);
    expect(following.x - authored.x).toBeCloseTo([...authoredText].length * (FONT_PX + 0.4), 5);
  });

  it('does not collapse middle-punctuation advance into the following glyph', async () => {
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([textRun('甲乙・丙丁')])], section()),
      settings: { characterSpacingControl: 'compressPunctuation' },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    const textFills = fills.filter((fill) => /[甲乙・丙丁]/u.test(fill.text));
    // `characterSpacingControl` is not a license to remove half an em from
    // every punctuation cell. U+30FB remains outside the reviewed supported
    // subset because the public sources do not define an exhaustive character
    // set; splitting it without evidence would shift the following glyph left.
    expect(textFills).toEqual([
      expect.objectContaining({ text: '甲乙・丙丁', letterSpacing: '0px' }),
    ]);
  });

  it('retains a full-width middle-punctuation cell before a following Latin run', async () => {
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc([para([
        textRun('E-mail：'),
        textRun('kifu@example.test', { isLink: true }),
      ])], section()),
      settings: { characterSpacingControl: 'compressPunctuation' },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    const label = drawOf(fills, 'E-mail');
    const address = drawOf(fills, 'kifu@example.test');
    expect(address.x - label.x).toBeCloseTo(7 * FONT_PX, 5);
  });

  it('horizontal common path: following run starts at the expanded right edge', async () => {
    // run1 4 cps × (20 natural + 2 spacing) = 88; run2 must start +88 from run1.
    const fills = await render([para([
      textRun('あいうえ', { charSpacing: 2 }),
      textRun('かき'),
    ])]);
    const r1 = drawOf(fills, 'あいうえ');
    const r2 = drawOf(fills, 'かき');
    expect(r1.letterSpacing).toBe('2px'); // §17.3.2.35 at the glyph draw
    expect(r2.letterSpacing).toBe('0px');
    expect(r2.x - r1.x).toBeCloseTo(4 * FONT_PX + 4 * 2, 5);
  });

  it('docGrid character-grid path: grid pitch and charSpacing combine at the draw', async () => {
    // §17.6.5 linesAndChars with charSpace 4096 units = 1 pt per EA glyph.
    // Combined per-glyph pitch = 1 (grid) + 2 (w:spacing) = 3px on run1; the
    // pure-EA run2 keeps its own 1px grid pitch. run2 starts at run1's celled
    // advance: 4 × 20 + 4 × 3 = 92.
    const fills = await render(
      [para([textRun('あいうえ', { charSpacing: 2 }), textRun('かき')])],
      section({ docGridType: 'linesAndChars', docGridLinePitch: 24, docGridCharSpace: 4096 }),
    );
    const r1 = drawOf(fills, 'あいうえ');
    const r2 = drawOf(fills, 'かき');
    expect(r1.letterSpacing).toBe('3px');
    expect(r2.letterSpacing).toBe('1px');
    expect(r2.x + r2.translateX - (r1.x + r1.translateX)).toBeCloseTo(4 * FONT_PX + 4 * 3, 5);
  });

  it('paints balanced SBCS grid pitch and advances across balanced authored spaces', async () => {
    const { canvas, fills } = makeRecordingCanvas({ spaceAdvancePx: 6 });
    const model = {
      ...doc([para([
        textRun('AB  '),
        textRun('Target'),
        textRun('日本', { fontFamilyEastAsia: 'NotInMetrics' }),
      ])], section({
        docGridType: 'linesAndChars',
        docGridLinePitch: 24,
        docGridCharSpace: -4096,
      })),
      settings: { balanceSingleByteDoubleByteWidth: true },
    } as DocxDocumentModel;

    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });

    const spaced = drawOf(fills, 'AB  ');
    const target = drawOf(fills, 'Target');
    const cjk = drawOf(fills, '日本');
    // Word's §17.15.3.3 projection applies half of the -1pt grid delta to
    // SBCS and the full delta to DBCS. The two authored spaces each occupy
    // half of the selected 20pt East-Asian cell: 2×20 + 2×10 - 4×0.5 = 58.
    expect(spaced.letterSpacing).toBe('-0.5px');
    expect(target.x + target.translateX - (spaced.x + spaced.translateX)).toBeCloseTo(58, 5);
    expect(cjk.letterSpacing).toBe('-1px');
  });

  it('justify path: charSpacing adds to the distributed pitch at the draw', async () => {
    // A justified ('both') CJK paragraph that wraps: line 1 carries run1 (25 cps,
    // w:spacing 2) + a 2-cp prefix of run2, with 10px of slack distributed over
    // the inter-CJK gaps. Acquisition retains contextual text and a uniform
    // pitch. The two runs' recorded pitch differs by exactly the authored 2px.
    const fills = await render([para(
      [textRun('あ'.repeat(25), { charSpacing: 2 }), textRun('い'.repeat(10))],
      'both',
    )]);
    const r1 = fills.find((f) => f.text.startsWith('あ'));
    const r2 = fills.find((f) => f.text.startsWith('い'));
    expect(r1, 'run1 glyphs painted').toBeDefined();
    expect(r2, 'run2 first-line glyphs painted').toBeDefined();
    const p1 = parseFloat((r1 as FillCall).letterSpacing);
    const p2 = parseFloat((r2 as FillCall).letterSpacing);
    expect((r1 as FillCall).text).toBe('あ'.repeat(25));
    expect(p1 - p2).toBeCloseTo(2, 5); // the §17.3.2.35 component survives justify
  });

  it('vertical tbRl path: per-glyph advance includes charSpacing (no gap before the next run)', async () => {
    // ECMA-376 §17.6.20 rotate-layout: the logical line axis is the along-column
    // advance. layoutLines gives run1 measuredWidth = 4 × 20 + 4 × 2 = 88, so the
    // pen places run2 at 88. drawVerticalRun must advance each upright glyph by
    // measure + 2 (the §17.3.2.35 pitch); with the natural-only advance run1's
    // glyphs end at 80 and an 8px hole opens before run2.
    const fills = await render(
      [para([textRun('あいうえ', { charSpacing: 2 }), textRun('かき')])],
      section({ textDirection: 'tbRl' }),
    );
    const [a, i, u, e, ka] = glyphCenters(fills, ['あ', 'い', 'う', 'え', 'か']);
    // Cell centres of run1's glyphs are (20+2) apart.
    expect(i - a).toBeCloseTo(22, 5);
    expect(u - i).toBeCloseTo(22, 5);
    expect(e - u).toBeCloseTo(22, 5);
    // Run boundary: run2's first cell centre sits half-cells from run1's last —
    // (22 + 20) / 2 = 21 — i.e. flush, no hole (pen 88 == painted extent 88).
    expect(ka - e).toBeCloseTo((22 + 20) / 2, 5);
  });

  it('vertical tbRl path: over-condensed cells floor at zero and run2 stays flush (#1975)', async () => {
    // WORD_CONDENSED_SPACING_ADVANCE_FLOOR: 20px cells at -30 pitch advance 0,
    // so run1's cells stack and run2's pen (= run1 measuredWidth = 0) starts on
    // them. Measurement sums the same planned cells paint draws.
    const fills = await render(
      [para([textRun('あいうえ', { charSpacing: -30 }), textRun('かき')])],
      section({ textDirection: 'tbRl' }),
    );
    const [a, i, u, e, ka, ki] = glyphCenters(fills, ['あ', 'い', 'う', 'え', 'か', 'き']);
    expect(i - a).toBeCloseTo(0, 5);
    expect(u - i).toBeCloseTo(0, 5);
    expect(e - u).toBeCloseTo(0, 5);
    expect(ka - e).toBeCloseTo(10, 5);
    expect(ki - ka).toBeCloseTo(20, 5);
  });

  it('vertical tbRl path: balanced spaces floor with their width adjustment (#1975)', async () => {
    // §17.15.3.3 width balance is part of each floored cell's advance: two
    // over-condensed balanced spaces advance zero, never a negative total.
    const { canvas, fills } = makeRecordingCanvas();
    const model = {
      ...doc(
        [para([textRun('あ'), textRun('  ', { charSpacing: -30 }), textRun('い')])],
        section({ textDirection: 'tbRl' }),
      ),
      settings: { balanceSingleByteDoubleByteWidth: true },
    } as DocxDocumentModel;
    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 600 });
    const [a, i] = glyphCenters(fills, ['あ', 'い']);
    expect(i - a).toBeCloseTo(20, 5);
  });

  it('vertical tbRl path: w:w scales the along-column advance (measure==paint)', async () => {
    // §17.3.2.43 w:w in the rotate-layout vertical engine: the layout kernel is
    // direction-agnostic and has always scaled the LINE-AXIS advance by w:w
    // (segAdvanceWidth), which after the +90° page rotation IS the along-column
    // cell extent — so wrap points, run boxes, and find/selection already assume
    // it. Paint must follow measure: run1 (w:w=50%) cells are 10px, and run2's
    // pen (= run1 measuredWidth = 40) sits flush against the last cell.
    const fills = await render(
      [para([textRun('あいうえ', { charScale: 0.5 }), textRun('かき')])],
      section({ textDirection: 'tbRl' }),
    );
    const [a, i, u, e, ka] = glyphCenters(fills, ['あ', 'い', 'う', 'え', 'か']);
    expect(i - a).toBeCloseTo(10, 5);
    expect(u - i).toBeCloseTo(10, 5);
    expect(e - u).toBeCloseTo(10, 5);
    // Boundary: (10 + 20) / 2 = 15. With the unscaled per-glyph advance run1's
    // glyphs overrun their cells and run2 paints INSIDE run1's tail.
    expect(ka - e).toBeCloseTo((10 + 20) / 2, 5);
  });
});

// These literal call/advance expectations were also run against origin/main
// 4bcb91c487e38393aadb3f3b70a732adf2c7b708. They pin the pre-PR contextual
// paint boundary, independently of cluster geometry and the pitch helper.
describe('character spacing preserves main kerning and joining paint', () => {
  async function acquire(runs: DocxTextRun[]) {
    const { canvas, fills } = makeRecordingCanvas({ contextualShaping: true });
    const model = doc([para(runs)], section());
    const layout = layoutDocument(model, createLayoutServices(model, {
      measureContext: canvas.getContext('2d') as CanvasRenderingContext2D,
    }), { currentDateMs: 0 });
    const paragraph = layout.pages[0].layers.body.find(node => node.kind === 'paragraph');
    if (!paragraph || paragraph.kind !== 'paragraph') throw new Error('Expected paragraph');
    const advances = paragraph.lines.flatMap(line => line.placements)
      .filter(placement => placement.kind === 'text')
      .map(placement => [placement.text, placement.advancePt]);
    await paintLayoutPage(layout, 0, canvas, { scale: 1, dpr: 1 });
    return { advances, fills: fills.map(({ text, x, y, font, fontKerning, letterSpacing }) =>
      ({ text, x, y, font, fontKerning, letterSpacing })) };
  }

  function call(text: string, x: number, letterSpacing: number,
    fontKerning: CanvasFontKerning = 'none', style = '') {
    // An Arabic run's Arabic fallbacks precede the generic; a Latin run's
    // follow it (core fallbackFamilyList).
    const arabic = ['"Noto Naskh Arabic"', '"Noto Sans Arabic"'];
    const others = ['"Noto Sans Hebrew"', '"Noto Sans Thai"', '"Noto Sans Devanagari"', '"Noto Sans JP"',
      '"Noto Sans SC"', '"Noto Sans TC"', '"Noto Sans KR"'];
    const family = (/\p{Script=Arabic}/u.test(text)
      ? ['"NotInMetrics"', '"Noto Sans"', ...arabic, '"Arial"', 'sans-serif', 'system-ui', ...others]
      : ['"NotInMetrics"', '"Noto Sans"', '"Arial"', 'sans-serif', 'system-ui', ...others, ...arabic]).join(', ');
    const face = style === 'bold ' ? 'normal 700' : style === 'italic ' ? 'italic 400' : 'normal 400';
    return { text, x, y: 16, font: `${face} 20px ${family}`,
      fontKerning, letterSpacing: `${letterSpacing}px` };
  }

  // w:kern is a minimum size (§17.3.2.19): exercise equality, below threshold,
  // and absence. Distinct styles keep the two pairs as separate layout runs.
  for (const kerning of [undefined, 21, 20]) {
    it.each([0, 2])(`pins Latin pair calls and advances at kern=${kerning}, tracking=%s`, async charSpacing => {
      const { fills, advances } = await acquire([
        textRun('AV', { kerning, charSpacing }),
        textRun('To', { kerning, charSpacing, italic: true }),
        textRun('|', { bold: true }),
      ]);
      const active = kerning === 20;
      const advance = (active ? 36 : 40) + 2 * charSpacing;
      expect(advances).toEqual([['AV', advance], ['To', advance], ['|', 20]]);
      expect(fills).toEqual([
        call('AV', 0, charSpacing, active ? 'normal' : 'none'),
        call('To', advance, charSpacing, active ? 'normal' : 'none', 'italic '),
        call('|', advance * 2, 0, 'none', 'bold '),
      ]);
    });
  }

  it.each([0, 2])('pins Arabic joining calls and advances at tracking=%s pt', async charSpacing => {
    const { fills, advances } = await acquire([
      textRun('سلام', { cs: true, charSpacing }), textRun('|', { bold: true }),
    ]);
    // WORD_CURSIVE_LETTER_TRACKING: the lam-alef takes one pitch. This canvas
    // does not space joined letters, and they do not add up to its narrower
    // word, so the word is drawn whole and untracked at its reading start.
    const advance = 68 + 3 * charSpacing;
    expect(advances).toEqual([['سلام', advance], ['|', 20]]);
    // Windows Word kerns Arabic text without w:kern (WORD_ARABIC_PAIR_KERNING).
    expect(fills).toEqual([
      call('سلام', 3 * charSpacing, 0, 'normal'), call('|', advance, 0, 'none', 'bold '),
    ]);
  });

  it('pins mixed marks, SHY, pairs and Arabic to the main fillText partition', async () => {
    const { fills } = await acquire([
      textRun('AV', { kerning: 20, charSpacing: 2 }),
      textRun('a\u030Ab', { cs: true }),
      textRun('co', { bold: true }),
      // A parsed w:softHyphen is optional ink on both revisions. Literal
      // U+00AD has a deliberately changed invisible-call policy on this branch.
      { ...textRun('', { bold: true }), __optionalHyphen: true } as DocxTextRun,
      textRun('operate', { bold: true }),
      textRun('To', { kerning: 20, charSpacing: 2, italic: true }),
      textRun('سلام', { cs: true, charSpacing: 2 }),
    ]);
    expect(fills).toEqual([
      call('AV', 0, 2, 'normal'),
      call('a\u030Ab', 40, 0),
      call('cooperate', 80, 0, 'none', 'bold '),
      call('To', 260, 2, 'normal', 'italic '),
      // Whole and untracked at the right edge (WORD_CURSIVE_LETTER_TRACKING).
      call('سلام', 306, 0, 'normal'),
    ]);
  });
});
