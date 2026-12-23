import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocTable,
  DocTableCell,
  DocTableRow,
  DocxDocumentModel,
  ParagraphBorders,
  SectionProps,
} from './types';

// ECMA-376 §17.3.1.7 — a paragraph BOTTOM border is drawn `w:space` points below
// the text ("the space after the bottom of the text … before this border is
// drawn"), and §17.3.4 gives the border its own width (`w:sz`, eighths of a point).
// WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: the whole stroke lies outside the
// border box, from `textBottom + space` to `textBottom + space + width`, and the
// flow reserves that whole extent — a bottom-bordered paragraph pushes the
// FOLLOWING paragraph below the stroke's outer edge.
//
// The renderer used to draw the bottom border PAST `state.y` without advancing the
// flow by that extent, so the next paragraph overlapped it. This test measures the
// flow delta a bottom border introduces: the follower's baseline must drop by
// exactly `space + width` versus an identical layout whose leading paragraph has
// NO border.

const BORDER_COLOR = 'aa00bb';
const SPACE_PT = 1;
const WIDTH_PT = 1.5; // sz12 = 12 eighths of a point → 1.5 pt
const EXPECTED_EXTENT = SPACE_PT + WIDTH_PT; // 2.5 pt

interface HStroke { y: number; strokeStyle: string; }
interface FillRectCall { x: number; y: number; w: number; h: number; fillStyle: string; }

function makeRecordingCanvas(): {
  canvas: HTMLCanvasElement;
  hStrokes: HStroke[];
  textBaselines: number[];
  textCalls: { text: string; y: number }[];
  fillRects: FillRectCall[];
  strokedPaths: { points: { x: number; y: number }[]; strokeStyle: string; lineWidth: number }[];
} {
  let font = '10px serif';
  let strokeStyle = '#000';
  let fillStyle = '#000';
  const hStrokes: HStroke[] = [];
  const textBaselines: number[] = [];
  const textCalls: { text: string; y: number }[] = [];
  const fillRects: FillRectCall[] = [];
  const strokedPaths: { points: { x: number; y: number }[]; strokeStyle: string; lineWidth: number }[] = [];
  let path: { x: number; y: number }[] = [];
  // Cell blocks are painted under a translation.
  let origin = { x: 0, y: 0 };
  const origins: { x: number; y: number }[] = [];
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    get fillStyle() { return fillStyle; },
    set fillStyle(v: string) { fillStyle = v; },
    get strokeStyle() { return strokeStyle; },
    set strokeStyle(v: string) { strokeStyle = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() { origins.push(origin); }, restore() { origin = origins.pop() ?? origin; },
    translate(x: number, y: number) { origin = { x: origin.x + x, y: origin.y + y }; },
    beginPath() { path = []; },
    closePath() {},
    moveTo(x: number, y: number) { path.push({ x: origin.x + x, y: origin.y + y }); },
    lineTo(x: number, y: number) { path.push({ x: origin.x + x, y: origin.y + y }); },
    stroke() {
      for (let i = 1; i < path.length; i++) {
        if (path[i].y === path[i - 1].y) hStrokes.push({ y: path[i].y, strokeStyle });
      }
      strokedPaths.push({ points: [...path], strokeStyle, lineWidth: ctx.lineWidth });
    },
    fill() {},
    fillRect(x: number, y: number, w: number, h: number) {
      fillRects.push({ x: origin.x + x, y: origin.y + y, w, h, fillStyle });
    },
    strokeRect() {}, clip() {}, rect() {}, scale() {},
    setLineDash() {}, clearRect() {}, arc() {}, quadraticCurveTo() {},
    bezierCurveTo() {}, createLinearGradient() { return { addColorStop() {} }; },
    drawImage() {},
    fillText(t: string, _x: number, y: number) {
      textBaselines.push(origin.y + y);
      textCalls.push({ text: t, y: origin.y + y });
    },
    strokeText() {},
    lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = { width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx };
  // Real CanvasRenderingContext2D has a `.canvas` back-reference; the renderer
  // reads it on some table paths (e.g. the §17.4.80 Y-axis clip).
  (ctx as unknown as { canvas: unknown }).canvas = canvas;
  return { canvas: canvas as unknown as HTMLCanvasElement, hStrokes, textBaselines, textCalls, fillRects, strokedPaths };
}

function bottomBorderOnly(): ParagraphBorders {
  return {
    top: null,
    bottom: { style: 'single', color: BORDER_COLOR, width: WIDTH_PT, space: SPACE_PT } as NonNullable<ParagraphBorders['bottom']>,
    left: null, right: null, between: null,
  };
}

function topBorderOnly(): ParagraphBorders {
  return {
    top: { style: 'single', color: BORDER_COLOR, width: WIDTH_PT, space: SPACE_PT } as NonNullable<ParagraphBorders['top']>,
    bottom: null,
    left: null, right: null, between: null,
  };
}

function para(text: string, borders: ParagraphBorders | null): DocParagraph {
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
    numbering: null, tabStops: [],
    borders,
    runs: text
      ? [{
          type: 'text', text, bold: false, italic: false, underline: false,
          strikethrough: false, fontSize: 10, color: null, fontFamily: 'Times New Roman',
          fontFamilyEastAsia: '', isLink: false, background: null, vertAlign: null,
          hyperlink: null,
        } as DocParagraph['runs'][number]]
      : [],
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
  } as unknown as DocParagraph;
}

const PAGE_WIDTH = 400;
function docOf(...paras: DocParagraph[]): DocxDocumentModel {
  return {
    section: {
      pageWidth: PAGE_WIDTH, pageHeight: 4000,
      marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body: paras.map((p) => p as unknown as BodyElement),
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
  } as unknown as DocxDocumentModel;
}

async function followerBaseline(leadHasBorder: boolean): Promise<{ baseline: number; borderY: number | null }> {
  const { canvas, hStrokes, textBaselines } = makeRecordingCanvas();
  await renderDocumentToCanvas(
    docOf(para('', leadHasBorder ? bottomBorderOnly() : null), para('Follower', null)),
    canvas, 0, {
      dpr: 1, width: PAGE_WIDTH, // scale = 1 px per pt
      fetchImage: async (_p: string, mime: string) => new Blob([new Uint8Array([1])], { type: mime }),
    });
  const borderStrokes = hStrokes.filter((s) => s.strokeStyle === `#${BORDER_COLOR}`);
  return {
    baseline: Math.min(...textBaselines),
    borderY: borderStrokes.length ? Math.max(...borderStrokes.map((s) => s.y)) : null,
  };
}

describe('a bottom paragraph border reserves flow so following content clears it (§17.3.1.7)', () => {
  it('reserves top border space and the whole stroke before its text (§17.3.1.42)', async () => {
    const topWithBorder = makeRecordingCanvas();
    await renderDocumentToCanvas(
      docOf(para('Leader', null), para('', topBorderOnly()), para('Follower', null)),
      topWithBorder.canvas, 0, { dpr: 1, width: PAGE_WIDTH },
    );
    const topWithoutBorder = makeRecordingCanvas();
    await renderDocumentToCanvas(
      docOf(para('Leader', null), para('', null), para('Follower', null)),
      topWithoutBorder.canvas, 0, { dpr: 1, width: PAGE_WIDTH },
    );
    const followerDelta = topWithBorder.textBaselines[1]! - topWithoutBorder.textBaselines[1]!;
    expect(followerDelta).toBeCloseTo(EXPECTED_EXTENT, 3);
    const borderY = Math.min(...topWithBorder.hStrokes
      .filter((stroke) => stroke.strokeStyle === `#${BORDER_COLOR}`)
      .map((stroke) => stroke.y));
    expect(Number.isFinite(borderY)).toBe(true);
  });

  it('keeps the same top-border reservation in table-cell paragraphs', async () => {
    const renderFollower = async (bordered: boolean): Promise<number> => {
      const cell: DocTableCell = {
        content: [para('Leader', null), para('', bordered ? topBorderOnly() : null), para('Follower', null)],
        colSpan: 1, vMerge: null,
        borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
        vAlign: 'top', widthPt: 300,
      } as unknown as DocTableCell;
      const table: DocTable = {
        colWidths: [300],
        rows: [{ cells: [cell], rowHeight: null, rowHeightRule: 'auto', isHeader: false } as DocTableRow],
        borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
        cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
        jc: 'left',
      } as unknown as DocTable;
      const { canvas, textCalls } = makeRecordingCanvas();
      await renderDocumentToCanvas({
        ...docOf(), body: [{ type: 'table', ...table } as BodyElement],
      }, canvas, 0, { dpr: 1, width: PAGE_WIDTH });
      return textCalls.find((call) => call.text === 'Follower')!.y;
    };
    expect(await renderFollower(true) - await renderFollower(false))
      .toBeCloseTo(EXPECTED_EXTENT, 3);
  });

  // docx-139 G (Word for Windows) has the space of a border above and below
  // the text of a cell paragraph, as in the body.
  it.each<[string, Partial<DocParagraph>, Partial<DocParagraph>]>([
    ['top and bottom', { borders: { ...topBorderOnly(), bottom: bottomBorderOnly().bottom } }, {}],
    ['a top border alone', { borders: topBorderOnly() }, {}],
    ['a bottom border alone', { borders: bottomBorderOnly() }, {}],
    ['spacing around the box', { borders: { ...topBorderOnly(), bottom: bottomBorderOnly().bottom }, spaceBefore: 6, spaceAfter: 4 }, { spaceBefore: 9 }],
    ['contextual spacing', { borders: topBorderOnly(), spaceBefore: 6, contextualSpacing: true, styleId: 'S' }, {}],
    ['two boxes', { borders: { ...topBorderOnly(), bottom: bottomBorderOnly().bottom } }, { borders: topBorderOnly() }],
  ])('places the lines of a bordered cell paragraph as in the body: %s', async (_name, middle, after) => {
    const content = [
      { ...para('Before', null), styleId: 'S', spaceAfter: 3 },
      { ...para('Middle', null), ...middle },
      { ...para('After', null), ...after },
      para('Last', null),
    ] as DocParagraph[];
    const cell = {
      content, colSpan: 1, vMerge: null,
      borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
      vAlign: 'top', widthPt: PAGE_WIDTH,
    } as unknown as DocTableCell;
    const table = {
      colWidths: [PAGE_WIDTH],
      rows: [{ cells: [cell], rowHeight: null, rowHeightRule: 'auto', isHeader: false } as DocTableRow],
      borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
      cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0, jc: 'left',
    } as unknown as DocTable;
    const baselines = async (model: DocxDocumentModel) => {
      const { canvas, textCalls } = makeRecordingCanvas();
      await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: PAGE_WIDTH });
      return textCalls.map((call) => [call.text, Math.round(call.y * 1000) / 1000]);
    };
    expect(await baselines({ ...docOf(), body: [{ type: 'table', ...table } as BodyElement] }))
      .toEqual(await baselines(docOf(...content)));
  });

  it('keeps the same top-border reservation in header paragraphs', async () => {
    const renderFollower = async (bordered: boolean): Promise<number> => {
      const model: DocxDocumentModel = {
        ...docOf(para('Body', null)),
        headers: {
          default: { body: [
            para('Leader', null) as BodyElement,
            para('', bordered ? topBorderOnly() : null) as BodyElement,
            para('Follower', null) as BodyElement,
          ] },
          first: null, even: null,
        },
      };
      const { canvas, textCalls } = makeRecordingCanvas();
      await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: PAGE_WIDTH });
      return textCalls.find((call) => call.text === 'Follower')!.y;
    };
    expect(await renderFollower(true) - await renderFollower(false))
      .toBeCloseTo(EXPECTED_EXTENT, 3);
  });

  it('a bottom border drops the following paragraph by exactly space + width', async () => {
    // Baseline layouts differ ONLY in whether the leading empty paragraph carries a
    // bottom border. The border must push the follower down by its outer extent
    // (space + the stroke width) so the follower's line box clears the rule.
    const withBorder = await followerBaseline(true);
    const noBorder = await followerBaseline(false);

    expect(withBorder.borderY).not.toBeNull();
    const delta = withBorder.baseline - noBorder.baseline;
    // Exact reservation (a sub-pixel crispness nudge on the stroke does not move the
    // baseline, which is placed by the flow cursor, so no tolerance is needed here —
    // allow a hair for float arithmetic).
    expect(delta).toBeCloseTo(EXPECTED_EXTENT, 3);

    // And the follower's line box now clears the border's OUTER edge: with a
    // 10 pt font (ascent 0.8 em = 8 pt here) the box top = baseline − 8 sits at or
    // below the stroke's outer edge = its centre line borderY + width/2.
    const boxTop = withBorder.baseline - 8;
    // Paint snaps the stroke centre to the device pixel grid (at most half a
    // pixel at dpr 1); the flow edge itself is exact.
    expect(boxTop).toBeGreaterThanOrEqual((withBorder.borderY as number) + WIDTH_PT / 2 - 0.5 - 1e-6);
  });

  it('adds space after to the bottom-border reservation (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION)', async () => {
    const followerY = async (bordered: boolean): Promise<number> => {
      const lead = { ...para('Lead', bordered ? bottomBorderOnly() : null), spaceAfter: 6 } as DocParagraph;
      const { canvas, textCalls } = makeRecordingCanvas();
      await renderDocumentToCanvas(docOf(lead, para('Follower', null)), canvas, 0, { dpr: 1, width: PAGE_WIDTH });
      return textCalls.find((call) => call.text === 'Follower')!.y;
    };
    // Additive: space after plus the reservation, not their maximum.
    expect(await followerY(true) - await followerY(false)).toBeCloseTo(EXPECTED_EXTENT, 3);
  });

  it('paints a wave top border as a hairline zigzag filling its band, whatever its w:sz', async () => {
    for (const [width, band] of [[0.25, 3], [1.5, 3.75], [6, 3]] as const) {
      const wave = (): ParagraphBorders => ({
        top: { style: 'wave', color: BORDER_COLOR, width, space: 0 } as NonNullable<ParagraphBorders['top']>,
        bottom: null, left: null, right: null, between: null,
      });
      const { canvas, strokedPaths, textCalls } = makeRecordingCanvas();
      await renderDocumentToCanvas(docOf(para('Wave', wave())), canvas, 0, { dpr: 1, width: PAGE_WIDTH });
      const plain = makeRecordingCanvas();
      await renderDocumentToCanvas(docOf(para('Wave', null)), plain.canvas, 0, { dpr: 1, width: PAGE_WIDTH });
      // The text moves down by the band; the zigzag stays inside it.
      expect(textCalls[0]!.y - plain.textCalls[0]!.y).toBeCloseTo(band, 6);
      const strokes = strokedPaths.filter((stroke) => stroke.strokeStyle === `#${BORDER_COLOR}`);
      expect(strokes).toHaveLength(1);
      // A 0.375pt hairline, raised to one device pixel at this scale.
      const half = strokes[0]!.lineWidth / 2;
      expect(strokes[0]!.lineWidth).toBe(1);
      const ys = strokes[0]!.points.map((point) => point.y);
      expect(Math.min(...ys) - half).toBeCloseTo(0, 6);
      expect(Math.max(...ys) + half).toBeCloseTo(band, 6);
    }
  });

  it('reserves a between border\'s spacing on both sides of its stroke', async () => {
    const between = (): ParagraphBorders => ({
      top: null, bottom: null, left: null, right: null,
      between: { style: 'single', color: BORDER_COLOR, width: WIDTH_PT, space: SPACE_PT } as NonNullable<ParagraphBorders['between']>,
    });
    const secondY = async (bordered: boolean): Promise<number> => {
      const { canvas, textCalls } = makeRecordingCanvas();
      await renderDocumentToCanvas(docOf(para('First', bordered ? between() : null), para('Second', bordered ? between() : null)),
        canvas, 0, { dpr: 1, width: PAGE_WIDTH });
      return textCalls.find((call) => call.text === 'Second')!.y;
    };
    expect(await secondY(true) - await secondY(false)).toBeCloseTo(2 * SPACE_PT + WIDTH_PT, 3);
  });

  it('paints continuous sides and shading up to both edges of a between rule (WORD_PARAGRAPH_BOX_GAP)', async () => {
    const edge = { style: 'single', color: BORDER_COLOR, width: 3, space: 4 };
    const borders = { top: edge, bottom: edge, left: edge, right: edge, between: edge };
    const shading = 'ffeecc';
    const model = docOf(
      { ...para('First', borders), shading },
      { ...para('Second', borders), shading },
    );
    const { canvas, fillRects, strokedPaths } = makeRecordingCanvas();
    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: PAGE_WIDTH });

    const fills = fillRects.filter((fill) => fill.fillStyle === `#${shading}`);
    expect(fills).toHaveLength(2);
    const joinY = fills[0]!.y + fills[0]!.h;
    expect(fills[1]!.y).toBeCloseTo(joinY + 3, 6);
    const rules = strokedPaths.filter((stroke) => stroke.strokeStyle === `#${BORDER_COLOR}`);
    const horizontal = rules.filter(({ points: [from, to] }) => from!.y === to!.y);
    expect(horizontal).toHaveLength(3);
    // The first paragraph's shading holds the four points above the rule.
    expect(horizontal[1]!.points[0]!.y - 1.5).toBeCloseTo(joinY, 6);
    const sides = rules.filter(({ points: [from, to] }) => from!.x === to!.x)
      .sort((a, b) => a.points[0]!.x - b.points[0]!.x || a.points[0]!.y - b.points[0]!.y);
    expect(sides).toHaveLength(4);
    for (const [first, second] of [[sides[0]!, sides[1]!], [sides[2]!, sides[3]!]]) {
      expect(first.points[0]!.x).toBe(second.points[0]!.x);
      expect(first.points[1]!.y).toBeCloseTo(joinY, 6);
      expect(second.points[0]!.y).toBeCloseTo(joinY, 6);
      expect(second.points[1]!.y).toBeGreaterThan(horizontal[1]!.points[0]!.y + 1.5 + 4);
    }
  });

  it('joins the sides to the full top and bottom single strokes', async () => {
    const edge = { style: 'single', color: BORDER_COLOR, width: 3, space: 4 };
    const { canvas, strokedPaths } = makeRecordingCanvas();
    await renderDocumentToCanvas(docOf(para('Box', { top: edge, bottom: edge, left: edge, right: edge })),
      canvas, 0, { dpr: 1, width: PAGE_WIDTH });

    const rules = strokedPaths.filter((stroke) => stroke.strokeStyle === `#${BORDER_COLOR}`);
    const horizontal = rules.filter(({ points: [from, to] }) => from!.y === to!.y);
    const vertical = rules.filter(({ points: [from, to] }) => from!.x === to!.x);
    expect(horizontal).toHaveLength(2);
    expect(vertical).toHaveLength(2);
    const top = Math.min(...horizontal.map(({ points, lineWidth }) => points[0]!.y - lineWidth / 2));
    const bottom = Math.max(...horizontal.map(({ points, lineWidth }) => points[0]!.y + lineWidth / 2));
    for (const { points: [from, to] } of vertical) {
      expect(from!.y).toBeCloseTo(top, 6);
      expect(to!.y).toBeCloseTo(bottom, 6);
    }
  });

  it('joins double rails outer to outer and inner to inner across the reserved band (#2406)', async () => {
    const edge = { style: 'double', color: BORDER_COLOR, width: 3, space: 4 };
    const { canvas, fillRects } = makeRecordingCanvas();
    await renderDocumentToCanvas(docOf(para('Box', { top: edge, bottom: edge, left: edge, right: edge })),
      canvas, 0, { dpr: 1, width: PAGE_WIDTH });

    const rails = fillRects.filter((fill) => fill.fillStyle === `#${BORDER_COLOR}`);
    const horizontal = rails.filter(({ w, h }) => w > h).sort((a, b) => a.y - b.y);
    const vertical = rails.filter(({ w, h }) => h > w).sort((a, b) => a.x - b.x);
    expect(horizontal).toHaveLength(4);
    expect(vertical).toHaveLength(4);
    // Top and bottom rails are w thick with a w gap: the pattern fills the
    // 3w band the flow reserves.
    expect(horizontal.map(({ h }) => h)).toEqual([3, 3, 3, 3]);
    expect(horizontal[1]!.y - horizontal[0]!.y).toBe(6);
    const [outerTop, innerTop, innerBottom, outerBottom] = horizontal;
    const [outerLeft, innerLeft, innerRight, outerRight] = vertical;
    for (const [side, top, bottom] of [
      [outerLeft!, outerTop!, outerBottom!], [outerRight!, outerTop!, outerBottom!],
      [innerLeft!, innerTop!, innerBottom!], [innerRight!, innerTop!, innerBottom!],
    ] as const) {
      expect(side.y).toBe(top.y);
      expect(side.y + side.h).toBe(bottom.y + bottom.h);
    }
    for (const [rail, left, right] of [
      [outerTop!, outerLeft!, outerRight!], [outerBottom!, outerLeft!, outerRight!],
      [innerTop!, innerLeft!, innerRight!], [innerBottom!, innerLeft!, innerRight!],
    ] as const) {
      expect(rail.x).toBe(left.x);
      expect(rail.x + rail.w).toBe(right.x + right.w);
    }
  });

  it('a bordered paragraph inside a table cell measures as tall as it paints (B2 single measurer)', async () => {
    // Retained table acquisition must include the paragraph's trailing advance
    // max(spaceAfter, bottom-border extent). Omitting it sizes the row
    // SHORT and the painted content pokes past the cell band (clipped under an
    // `exact` row rule, bleeding otherwise). A LARGE extent (space=6, sz48 → 6 pt
    // stroke → extent 9 pt) makes the pre-fix shortfall far exceed the line box's
    // internal leading, so the assertion discriminates cleanly.
    const CELL_SPACE_PT = 6;
    const CELL_WIDTH_PT = 6; // sz48 = 48 eighths of a point → 6 pt stroke
    const CELL_BG = 'ffeecc';
    const ruled: DocParagraph = {
      ...para('Ruled', null),
      borders: {
        top: null,
        bottom: { style: 'single', color: BORDER_COLOR, width: CELL_WIDTH_PT, space: CELL_SPACE_PT } as NonNullable<ParagraphBorders['bottom']>,
        left: null, right: null, between: null,
      },
    } as DocParagraph;
    const cell: DocTableCell = {
      content: [
        { type: 'paragraph', ...ruled },
        { type: 'paragraph', ...para('Below', null) },
      ],
      colSpan: 1, vMerge: null,
      borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
      background: CELL_BG,
      vAlign: 'top',
      widthPt: 300,
    } as unknown as DocTableCell;
    const row: DocTableRow = {
      cells: [cell], rowHeight: null, rowHeightRule: 'auto', isHeader: false,
    } as unknown as DocTableRow;
    const table: DocTable = {
      colWidths: [300], rows: [row],
      borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
      cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
      jc: 'left',
    } as unknown as DocTable;
    const doc = {
      section: {
        pageWidth: PAGE_WIDTH, pageHeight: 4000,
        marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
        headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
      } as SectionProps,
      body: [{ type: 'table', ...table } as unknown as BodyElement],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
      fontFamilyClasses: { 'Times New Roman': 'roman' },
    } as unknown as DocxDocumentModel;

    const { canvas, hStrokes, textBaselines, fillRects } = makeRecordingCanvas();
    await renderDocumentToCanvas(doc, canvas, 0, {
      dpr: 1, width: PAGE_WIDTH, // scale = 1 px per pt
      fetchImage: async (_p: string, mime: string) => new Blob([new Uint8Array([1])], { type: mime }),
    });

    // The cell background fillRect's height IS the measured row band (auto row =
    // measureCellContentHeightPx). The painted content must fit inside it.
    const bg = fillRects.filter((r) => r.fillStyle === `#${CELL_BG}`);
    expect(bg.length).toBe(1);
    const bandBottom = bg[0].y + bg[0].h;

    // Both paragraphs drew; "Below" is the lowest baseline. Its line box bottom
    // (baseline + 0.2 em descent with the mock metrics) must not poke past the
    // measured band — pre-fix the band was `space + width/2` (9 pt) short.
    expect(textBaselines.length).toBeGreaterThanOrEqual(2);
    const lastBaseline = Math.max(...textBaselines);
    expect(lastBaseline + 2).toBeLessThanOrEqual(bandBottom + 1e-6);

    // Sanity: the rule itself was drawn, inside the band.
    const rule = hStrokes.filter((s) => s.strokeStyle === `#${BORDER_COLOR}`);
    expect(rule.length).toBeGreaterThanOrEqual(1);
    expect(Math.max(...rule.map((s) => s.y))).toBeLessThanOrEqual(bandBottom + CELL_WIDTH_PT / 2 + 1e-6);
  });
});
