import { layoutDocument } from './document-layout.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { paintTextBoxLayout } from './paint/canvas-text.js';
import { noWrapMaximumWork } from './layout/paragraph.js';
import { afterEach, describe, it, expect, vi } from 'vitest';
import { rasterizeMathSvg } from '@silurus/ooxml-core';
import { createPaintResourceRegistry } from './layout/paint-resources.js';
import { createPaintResourceSession, unavailablePaintResourceHandle } from './paint/resource-session.js';
import { createCanvasPaintResourcePainter } from './paint/canvas-page.js';
import { canonicalCanvasPaintResourceHandlers } from './paint/canonical-resource-handlers.js';
import { prepareMathResources } from './paint/math-resources.js';

vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: vi.fn(async () => ({ source: {} })),
}));
afterEach(() => vi.restoreAllMocks());
import {
  acquireAndPaintShapeTextBox,
  acquireShapeTextBoxForTest,
  shapeAcquisitionState,
} from './retained-shape-textbox.test-support.js';
import { createPageLayers } from './layout/page-graph.js';
import { textRunGeometryForPage } from './layout/text-index.js';
import type { DocumentLayout, ShapeTextBodyAcquisitionFacts, TextBoxLayout } from './layout/types.js';
import type { ShapeRun, ShapeText, ShapeTextRun } from './types';

// ECMA-376 §20.1.10.83 ST_TextVerticalType — a DrawingML text-box body direction
// (`<wps:bodyPr vert>`). Word writes it on a Word text box (`<wps:txbx>` shape):
//   - `vert`    : ALL glyphs rotated 90° CW  (chars T→B, lines R→L).
//   - `vert270` : ALL glyphs rotated 270° CW (= 90° CCW; chars B→T, lines L→R).
//   - `eaVert`  : East-Asian upright vertical — CJK stands UPRIGHT, non-EA glyphs
//                 rotated 90° (chars T→B, lines R→L). Mirrors the section-level
//                 tbRl per-glyph path (UAX#50 vo) and pptx's verified eaVert.
//   - `horz` / absent : horizontal (unchanged legacy path).
//
// The renderer laies the box out with the SAME horizontal engine, rotated ±90°
// about the box centre with width/height swapped, so the layout/kinsoku/bidi are
// reused. Because the text box does NOT emit `onTextRun`, we verify by recording
// the Canvas transform at every glyph draw and asserting each glyph's NET
// rotation (the angle its local +x axis makes in device space).

interface GlyphCall {
  text: string;
  /** Net rotation of the drawn glyph in device space, degrees (atan2(b,a)). */
  angleDeg: number;
  /** Device-space position of the draw origin (local (x,y) mapped by the CTM). */
  devX: number;
  devY: number;
}

interface ImageCall {
  /** Net rotation of the drawn image in device space, degrees (atan2(b,a)). */
  angleDeg: number;
  /** Device-space position of the draw origin (local (x,y) mapped by the CTM). */
  devX: number;
  devY: number;
  /** Local draw width/height (before the CTM). */
  w: number;
  h: number;
}

/** Recording 2D context that tracks the full affine CTM (a,b,c,d,e,f) across
 *  save/restore/translate/rotate/scale, so a glyph's net orientation is
 *  recoverable at fillText time. measureText gives every code point the current
 *  font px as advance (1 em / CJK), with symmetric font/ink boxes. */
function makeMatrixCtx(): {
  ctx: CanvasRenderingContext2D;
  glyphs: GlyphCall[];
  images: ImageCall[];
  clips: boolean[];
} {
  let m = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
  const stack: (typeof m)[] = [];
  let font = '10px serif';
  let textAlign = 'start';
  let textBaseline = 'alphabetic';
  let letterSpacing = '0px';
  let fillStyle = '#000';
  let direction = 'ltr';
  let fontKerning = 'auto';
  const glyphs: GlyphCall[] = [];
  const images: ImageCall[] = [];
  const clips: boolean[] = [];
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    get textAlign() { return textAlign; },
    set textAlign(v: string) { textAlign = v; },
    get textBaseline() { return textBaseline; },
    set textBaseline(v: string) { textBaseline = v; },
    get letterSpacing() { return letterSpacing; },
    set letterSpacing(v: string) { letterSpacing = v; },
    get fillStyle() { return fillStyle; },
    set fillStyle(v: string) { fillStyle = v; },
    get direction() { return direction; },
    set direction(v: string) { direction = v; },
    get fontKerning() { return fontKerning; },
    set fontKerning(v: string) { fontKerning = v; },
    strokeStyle: '#000',
    lineWidth: 1,
    globalAlpha: 1,
    save() { stack.push({ ...m }); },
    restore() { const s = stack.pop(); if (s) m = s; },
    translate(tx: number, ty: number) {
      m = { ...m, e: m.e + m.a * tx + m.c * ty, f: m.f + m.b * tx + m.d * ty };
    },
    rotate(t: number) {
      const cos = Math.cos(t), sin = Math.sin(t);
      m = {
        a: m.a * cos + m.c * sin,
        b: m.b * cos + m.d * sin,
        c: -m.a * sin + m.c * cos,
        d: -m.b * sin + m.d * cos,
        e: m.e,
        f: m.f,
      };
    },
    transform(a: number, b: number, c: number, d: number, e: number, f: number) {
      m = { a: m.a * a + m.c * b, b: m.b * a + m.d * b,
        c: m.a * c + m.c * d, d: m.b * c + m.d * d,
        e: m.a * e + m.c * f + m.e, f: m.b * e + m.d * f + m.f };
    },
    scale(sx: number, sy: number) {
      m = { ...m, a: m.a * sx, b: m.b * sx, c: m.c * sy, d: m.d * sy };
    },
    beginPath() {}, closePath() {}, moveTo() {}, lineTo() {}, rect() {},
    fill() {}, stroke() {}, clip() { clips.push(true); }, fillRect() {}, strokeRect() {}, clearRect() {},
    setTransform() {}, resetTransform() {},
    measureText(s: string) {
      const p = px();
      return {
        width: [...s].length * p,
        actualBoundingBoxAscent: p * 0.8,
        actualBoundingBoxDescent: p * 0.2,
        fontBoundingBoxAscent: p * 0.8,
        fontBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    fillText(text: string, x: number, y: number) {
      const angleDeg = (Math.atan2(m.b, m.a) * 180) / Math.PI;
      const devX = m.a * x + m.c * y + m.e;
      const devY = m.b * x + m.d * y + m.f;
      glyphs.push({ text, angleDeg, devX, devY });
    },
    strokeText() {},
    drawImage(_bmp: unknown, x: number, y: number, w: number, h: number) {
      const angleDeg = (Math.atan2(m.b, m.a) * 180) / Math.PI;
      const devX = m.a * x + m.c * y + m.e;
      const devY = m.b * x + m.d * y + m.f;
      images.push({ angleDeg, devX, devY, w, h });
    },
  };
  return { ctx: ctx as unknown as CanvasRenderingContext2D, glyphs, images, clips };
}

function richTextbox(
  runs: ShapeTextRun[],
  textVert?: string | null,
  alignment = 'left',
): ShapeRun {
  const block: ShapeText = {
    text: runs.map((r) => r.text).join(''),
    fontSizePt: runs[0]?.fontSizePt ?? 10,
    alignment,
    runs,
  };
  return {
    type: 'shape', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
    textBlocks: [block], textAnchor: 't',
    textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
    textVert: textVert ?? null,
  } as unknown as ShapeRun;
}

const CJK = '経'; // UAX#50 vo=U (upright)
const LAT = 'A'; // vo=R (sideways)
const NEAR = (a: number, b: number, tol = 1e-6) => Math.abs(a - b) <= tol;
// Normalise an angle to (-180, 180].
const norm = (deg: number) => ((((deg + 180) % 360) + 360) % 360) - 180;

describe('§20.1.10.83 textbox <wps:bodyPr vert> — vertical text-box rendering', () => {
  const run = (text: string): ShapeTextRun => ({ text, fontSizePt: 10, fontFamily: 'NotInMetrics' });

  it('horz (absent vert): no rotation — glyphs upright, CTM identity (legacy path)', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run(CJK + LAT)]), 0, 0, 200, 100, ctx, 1, {});
    const drawn = glyphs.filter((g) => g.text.includes(CJK) || g.text.includes(LAT) || /経|A/.test(g.text));
    expect(drawn.length).toBeGreaterThan(0);
    for (const g of drawn) expect(NEAR(norm(g.angleDeg), 0)).toBe(true);
  });

  it.each([
    [-90, false, null, -90], [30, false, null, 30],
    [-90, true, null, 0], [-90, false, 'vert', 0],
    [90, false, 'vert270', 0],
  ])('composes shape rotation=%s upright=%s vert=%s once', (rotation, textUpright, textVert, angle) => {
    const { ctx, glyphs } = makeMatrixCtx();
    const shape = { ...richTextbox([run('A')], textVert), rotation, textUpright };
    acquireAndPaintShapeTextBox(shape, 10, 20, 200, 100, ctx, 1, {});
    expect(norm(glyphs.find((g) => g.text === 'A')!.angleDeg)).toBeCloseTo(angle);
  });

  it.each([
    [90, [0, 85, 200, 30]], [-90, [0, 85, 200, 30]], [180, [85, 0, 30, 200]],
  ] as const)('sets upright text of a shape turned by %s in the box seen on the page', (rotation, seen) => {
    const layOut = (extra: object, [x, y, w, h]: readonly [number, number, number, number]) =>
      acquireAndPaintShapeTextBox({ ...richTextbox([run('word word word word')]), ...extra },
        x, y, w, h, makeMatrixCtx().ctx, 1, {})!;
    const turned = layOut({ rotation, textUpright: true }, [85, 0, 30, 200]);
    expect(turned.story).toEqual(layOut({}, seen).story);
    // The shape keeps its own box, which its rotation then turns.
    expect(turned.flowBounds).toEqual({ xPt: 85, yPt: 0, widthPt: 30, heightPt: 200 });
  });

  it('draws every glyph of stacked text that holds runs of several colours, each in its run colour', () => {
    // FORMATTING_SEAM_NO_BREAK: the two runs are one piece in two paints.
    // The stacked projection replaces its operations with one per glyph;
    // paint reads what to fill off the operations it is given.
    const { ctx } = makeMatrixCtx();
    const drawn: string[] = [];
    const fillText = ctx.fillText.bind(ctx);
    ctx.fillText = ((text: string, x: number, y: number) => {
      drawn.push(`${text} ${String(ctx.fillStyle).toLowerCase()}`);
      fillText(text, x, y);
    }) as typeof ctx.fillText;
    acquireAndPaintShapeTextBox({
      type: 'shape', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      textVert: 'wordArtVert', textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textBlocks: [{ text: 'ABCDEF', fontSizePt: 20, alignment: 'left', runs: [
        { text: 'ABC', fontSizePt: 20, fontFamily: 'NotInMetrics', color: '000000' },
        { text: 'DEF', fontSizePt: 20, fontFamily: 'NotInMetrics', color: 'FF0000' },
      ] }],
    } as unknown as Parameters<typeof acquireAndPaintShapeTextBox>[0], 0, 0, 200, 200, ctx, 1, {});
    expect(drawn).toEqual(['A #000000', 'B #000000', 'C #000000', 'D #ff0000', 'E #ff0000', 'F #ff0000']);
  });

  it('rotates ordinary text around its shape center without mirroring readable glyphs', () => {
    const original = makeMatrixCtx();
    const rotated = makeMatrixCtx();
    const shape = richTextbox([run('A')]);
    acquireAndPaintShapeTextBox(shape, 10, 20, 200, 100, original.ctx, 1, {});
    acquireAndPaintShapeTextBox({ ...shape, rotation: -90, flipH: true },
      10, 20, 200, 100, rotated.ctx, 1, {});
    const before = original.glyphs.find((g) => g.text === 'A')!;
    const after = rotated.glyphs.find((g) => g.text === 'A')!;
    expect(after.devX).toBeCloseTo(110 + before.devY - 70);
    expect(after.devY).toBeCloseTo(70 - before.devX + 110);
    expect(norm(after.angleDeg)).toBeCloseTo(-90);
    // Word (issue #1668, and preset shapes since) turns the text of a
    // vertically flipped shape by half a turn.
    const flipped = makeMatrixCtx();
    acquireAndPaintShapeTextBox({ ...shape, flipV: true }, 10, 20, 200, 100, flipped.ctx, 1, {});
    const turned = flipped.glyphs.find((g) => g.text === 'A')!;
    expect(turned.devX).toBeCloseTo(220 - before.devX);
    expect(turned.devY).toBeCloseTo(140 - before.devY);
    expect(Math.abs(norm(turned.angleDeg))).toBeCloseTo(180);
  });

  // ECMA-376 §20.1.9.22: the rect of the preset holds the text.
  it('sets text within the text rectangle of its preset, flipped with the shape', () => {
    const at = (extra: object) => {
      const { ctx, glyphs } = makeMatrixCtx();
      acquireAndPaintShapeTextBox(Object.assign(richTextbox([run('A')]), extra), 0, 0, 200, 100, ctx, 1, {});
      return glyphs.find((g) => g.text === 'A')!;
    };
    const plain = at({ presetGeometry: 'rect' });
    const inset = (1 - Math.SQRT1_2) / 2;
    const ellipse = at({ presetGeometry: 'ellipse' });
    expect(ellipse.devX - plain.devX).toBeCloseTo(200 * inset);
    expect(ellipse.devY - plain.devY).toBeCloseTo(100 * inset);
    // homePlate: from the left edge to the middle of the point, which adj
    // takes 50 pt from the right.
    const mirrored = at({ presetGeometry: 'homePlate', flipH: true });
    expect(mirrored.devX - plain.devX).toBeCloseTo(25);
    expect(at({ presetGeometry: 'homePlate', adjValues: [100000], flipH: true }).devX - plain.devX).toBeCloseTo(50);
    // The text rectangle of a triangle is the middle of its lower half. Turned
    // over, the text begins at the lower right end of that same place.
    const turned = at({ presetGeometry: 'triangle', flipV: true });
    expect(turned.devX).toBeCloseTo(150 - plain.devX);
    expect(turned.devY).toBeCloseTo(100 - plain.devY);
    // A VML shape states its own text rectangle.
    expect(at({ presetGeometry: 'ellipse', vmlTextBox: true }).devX).toBeCloseTo(plain.devX);
  });

  it('keeps upright stacked text independent of the shape rotation and vertical flip', () => {
    const reference = makeMatrixCtx();
    const transformed = makeMatrixCtx();
    const shape = { ...richTextbox([run('A')], 'wordArtVert'), textUpright: true };
    acquireAndPaintShapeTextBox(shape, 10, 20, 200, 100, reference.ctx, 1, {});
    acquireAndPaintShapeTextBox({ ...shape, rotation: 30, flipV: true },
      10, 20, 200, 100, transformed.ctx, 1, {});
    expect(transformed.glyphs).toEqual(reference.glyphs);
  });

  it('projects selectable text through the retained shape rotation', () => {
    const { ctx } = makeMatrixCtx();
    const shape = { ...richTextbox([run('A')]), rotation: -90 };
    const textBox = acquireShapeTextBoxForTest(shape, 10, 20, 200, 100, ctx, 1, {});
    expect(textBox).toBeDefined();
    const layers = createPageLayers([{
      layer: 'body', node: textBox!, coordinateSpace: 'upright-physical',
    }]);
    const layout = { pages: [{
      pageIndex: 0, flowDomains: [], readingOrder: [textBox!.id], sectionRegions: [], layers,
    }] } as unknown as DocumentLayout;
    const [geometry] = textRunGeometryForPage(layout, 0);

    expect(geometry?.placement.text).toBe('A');
    expect(geometry?.pointToPage).toMatchObject({
      a: 0, b: -1, c: 1, d: 0, e: 40, f: 180,
    });
  });

  it('vert: every glyph rotated +90° CW (all-rotate; CJK included)', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run(CJK + LAT)], 'vert'), 0, 0, 200, 100, ctx, 1, {});
    expect(glyphs.length).toBeGreaterThan(0);
    for (const g of glyphs) expect(NEAR(norm(g.angleDeg), 90), `${g.text}@${g.angleDeg}`).toBe(true);
  });

  it('vert270: every glyph rotated −90° (270° CW)', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run(CJK + LAT)], 'vert270'), 0, 0, 200, 100, ctx, 1, {});
    expect(glyphs.length).toBeGreaterThan(0);
    for (const g of glyphs) expect(NEAR(norm(g.angleDeg), -90), `${g.text}@${g.angleDeg}`).toBe(true);
  });

  it('eaVert: CJK stands UPRIGHT (net 0°) while Latin stays sideways (net +90°)', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run(CJK), run(LAT)], 'eaVert'), 0, 0, 200, 100, ctx, 1, {});
    const cjk = glyphs.find((g) => g.text.includes(CJK));
    const lat = glyphs.find((g) => g.text.includes(LAT));
    expect(cjk, 'CJK glyph drawn').toBeDefined();
    expect(lat, 'Latin glyph drawn').toBeDefined();
    expect(NEAR(norm(cjk!.angleDeg), 0), `CJK @${cjk!.angleDeg}`).toBe(true);
    expect(NEAR(norm(lat!.angleDeg), 90), `Latin @${lat!.angleDeg}`).toBe(true);
  });

  it('eaVert: punctuation and brackets take the vertical-section glyph plan', () => {
    // ECMA-376 §20.1.10.83 eaVert sets East Asian text as a tbRl section does
    // (§17.18.93): the same UAX #50 / vert routing chooses each glyph form.
    // The mock canvas proves no `vert` feature, so the routing falls back to
    // the Unicode vertical presentation forms.
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run('「経、。」（経）')], 'eaVert'), 0, 0, 200, 100, ctx, 1, {});
    const drawn = glyphs.map((g) => g.text).join('');
    for (const form of ['\uFE41', '\uFE11', '\uFE12', '\uFE42', '\uFE35', '\uFE36']) {
      expect(drawn, `vertical form U+${form.codePointAt(0)!.toString(16)}`).toContain(form);
    }
    for (const horizontal of ['、', '。', '「', '」', '（', '）']) expect(drawn).not.toContain(horizontal);
    for (const g of glyphs) expect(NEAR(norm(g.angleDeg), 0), `${g.text}@${g.angleDeg}`).toBe(true);
  });

  it('eaVert: a grapheme cluster stays one upright glyph with its base (UAX #50 §3.2.1)', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    const dakuten = '\u304B\u3099';
    const ivs = '\u845B\u{E0100}';
    acquireAndPaintShapeTextBox(richTextbox([run(dakuten + ivs)], 'eaVert'), 0, 0, 200, 100, ctx, 1, {});
    expect(glyphs.map((g) => g.text)).toEqual([dakuten, ivs]);
    for (const g of glyphs) expect(NEAR(norm(g.angleDeg), 0), `${g.text}@${g.angleDeg}`).toBe(true);
  });

  it('eaVert on a snapToChars grid keeps each planned glyph in its own cell', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    const state = {
      ...shapeAcquisitionState(ctx, {}),
      sectionLayout: { grid: { kind: 'snapToChars', linePitchPt: 18, charSpacePt: 4 } },
      layoutSettings: { normalStyleFontSizePt: 10 },
    } as unknown as Parameters<typeof acquireAndPaintShapeTextBox>[9];
    acquireAndPaintShapeTextBox(richTextbox([run('「文」')], 'eaVert'), 0, 0, 200, 100, ctx, 1, {}, new Map(), state);
    expect(glyphs.map((g) => g.text)).toEqual(['\uFE41', '文', '\uFE42']);
    // 14pt cells (10pt + 4pt): each 10pt glyph is centred in its own cell, so
    // successive upright glyphs sit one pitch apart down the column.
    expect(glyphs[1]!.devY - glyphs[0]!.devY).toBeCloseTo(14, 6);
    expect(glyphs[2]!.devY - glyphs[1]!.devY).toBeCloseTo(14, 6);
  });

  it('eaVert on a snapToChars grid keeps the fitter\'s cells for an ink-grown glyph', () => {
    // A vo=Tr long-vowel mark whose 21pt ink outgrows its 10pt advance takes
    // two 14pt cells in the fitter (§17.6.5); paint and hit testing keep them.
    const recording = makeMatrixCtx();
    const measure = recording.ctx.measureText.bind(recording.ctx);
    recording.ctx.measureText = ((text: string) => {
      const metrics = measure(text);
      return text === '\u30FC'
        ? { ...metrics, actualBoundingBoxLeft: 10.5, actualBoundingBoxRight: 10.5 } as TextMetrics
        : metrics;
    }) as typeof recording.ctx.measureText;
    const state = {
      ...shapeAcquisitionState(recording.ctx, {}),
      sectionLayout: { grid: { kind: 'snapToChars', linePitchPt: 18, charSpacePt: 4 } },
      layoutSettings: { normalStyleFontSizePt: 10 },
    } as unknown as Parameters<typeof acquireAndPaintShapeTextBox>[9];
    const shape = richTextbox([run('\u6587\u30FC\u6587')], 'eaVert');
    const box = acquireShapeTextBoxForTest(shape, 0, 0, 200, 100, recording.ctx, 1, {}, state)!;
    const [paragraph] = box.story.blocks;
    if (paragraph?.kind !== 'paragraph') throw new Error('Expected text box paragraph');
    const placement = paragraph.lines[0]!.placements.find((p) => p.kind === 'text');
    if (placement?.kind !== 'text') throw new Error('Expected text placement');
    expect(placement.clusters.map((c) => c.advancePt)).toEqual([14, 28, 14]);
    acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, recording.ctx, 1, {}, new Map(), state);
    const outer = recording.glyphs.filter((g) => g.text === '\u6587');
    expect(outer[1]!.devY - outer[0]!.devY).toBeCloseTo(42, 6);
  });

  it.each([
    ['vert', (20 - 11) / 2 + 8.8],
    ['vert270', (20 - 11) / 2 + 8.8],
    ['eaVert', 20 / 2],
  ] as const)('%s keeps the centered exact-line box', (mode, offset) => {
    const { ctx } = makeMatrixCtx();
    const shape = richTextbox([{ text: CJK, fontSizePt: 11, fontFamily: 'NotInMetrics' }], mode);
    Object.assign(shape.textBlocks![0]!, { lineSpacingRule: 'exact', lineSpacingVal: 20 });
    const box = acquireShapeTextBoxForTest(shape, 0, 0, 200, 100, ctx, 1, {})!;
    const [paragraph] = box.story.blocks;
    if (paragraph?.kind !== 'paragraph') throw new Error('Expected text box paragraph');
    const [line] = paragraph.lines;
    expect(line!.advancePt).toBe(20);
    // The turned glyph box keeps the mock font's 80/20 split. The upright box is symmetric.
    expect(line!.baselinePt - line!.bounds.yPt).toBeCloseTo(offset, 8);
  });

  it.each(['wordArtVert', 'wordArtVertRtl'])(
    '%s: Word keeps Latin sideways, CJK upright and columns left-to-right',
    (mode) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const shape = richTextbox([run('AB'), run(CJK)], mode);
      shape.textBlocks = [...shape.textBlocks!, { text: 'CD', fontSizePt: 10, alignment: 'left', runs: [run('CD')] }];
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const a = glyphs.find((g) => g.text === 'A')!;
      const b = glyphs.find((g) => g.text === 'B')!;
      const c = glyphs.find((g) => g.text === 'C')!;
      const cjk = glyphs.find((g) => g.text === CJK)!;
      expect(norm(a.angleDeg)).toBeCloseTo(90);
      expect(norm(cjk.angleDeg)).toBeCloseTo(0);
      expect(b.devY - a.devY).toBeCloseTo(10); // ordinary horizontal advance
      expect(b.devX).toBeCloseTo(a.devX);
      expect(c.devX).toBeGreaterThan(a.devX);
    },
  );

  it('WordArt wrap=none retains one continuous overflowing column', () => {
    const { ctx, glyphs, clips } = makeMatrixCtx();
    const shape = Object.assign(richTextbox([run('ABCDE')], 'wordArtVert'), { textWrap: 'none', textAutofit: 'none' });
    acquireAndPaintShapeTextBox(shape, 0, 0, 100, 30, ctx, 1, {});
    expect(glyphs.map((g) => g.text).join('')).toBe('ABCDE');
    expect(glyphs.every((g) => Math.abs(g.devX - glyphs[0].devX) < 0.001)).toBe(true);
    expect(glyphs.at(-1)!.devY).toBeGreaterThan(30);
    expect(clips).toEqual([]);
  });

  // Issue #2563: ECMA-376 §21.1.2.1.1 bodyPr@wrap / §20.1.10.85 — `none`
  // keeps every text body unwrapped, not only stacked WordArt. A horizontal
  // box takes the width of its widest line (WORD_UNWRAPPED_TEXT_BOX_EXTENT).
  // Fixed (noAutofit) boxes keep the inline-axis question of spAutoFit out of
  // these tests; the recorder sees glyph draws whatever the clip.
  describe('bodyPr wrap="none" in ordinary text boxes (#2563)', () => {
    const TEXT = 'ABCDE FGHIJ KLMNO';
    const draw = (textWrap: string | null, alignment = 'left', textVert: string | null = null) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const shape = Object.assign(richTextbox([run(TEXT)], textVert, alignment), {
        textWrap, textAutofit: 'none',
      });
      acquireAndPaintShapeTextBox(shape, 0, 0, 60, 100, ctx, 1, {});
      return glyphs.filter((g) => g.text.trim() !== '');
    };

    it('wraps at the inset rectangle when wrap is square or absent', () => {
      for (const wrap of [null, 'square']) {
        const glyphs = draw(wrap);
        expect(new Set(glyphs.map((g) => g.devY.toFixed(3))).size).toBeGreaterThan(1);
        expect(Math.max(...glyphs.map((g) => g.devX))).toBeLessThan(60);
      }
    });

    it('keeps a horizontal line unbroken past the box edge', () => {
      const glyphs = draw('none');
      expect(glyphs.map((g) => g.text).join('').replace(/ /gu, '')).toBe(TEXT.replace(/ /gu, ''));
      expect(glyphs.every((g) => Math.abs(g.devY - glyphs[0]!.devY) < 0.001)).toBe(true);
      expect(glyphs[0]!.devX).toBeCloseTo(0);
      expect(glyphs.at(-1)!.devX).toBeGreaterThan(60);
    });

    it('keeps the left edge of a box that takes the width of its line, whatever the alignment', () => {
      const left = draw('none', 'left');
      const center = draw('none', 'center');
      const right = draw('none', 'right');
      // The recording context advances every code point by one 10px em.
      const end = (glyphs: GlyphCall[]) => glyphs.at(-1)!.devX + 10 * [...glyphs.at(-1)!.text].length;
      const width = end(left) - left[0]!.devX;
      expect(width).toBeCloseTo(10 * TEXT.length);
      expect(center[0]!.devX).toBeCloseTo(0);
      expect(end(right)).toBeCloseTo(width);
      for (const glyphs of [center, right]) {
        expect(glyphs.every((g) => Math.abs(g.devY - glyphs[0]!.devY) < 0.001)).toBe(true);
      }
    });

    it('keeps a vertical (vert) column unbroken past the box edge', () => {
      const glyphs = draw('none', 'left', 'vert');
      expect(glyphs.every((g) => Math.abs(g.devX - glyphs[0]!.devX) < 0.001)).toBe(true);
      expect(glyphs.at(-1)!.devY).toBeGreaterThan(100);
      const wrapped = draw('square', 'left', 'vert');
      expect(new Set(wrapped.map((g) => g.devX.toFixed(3))).size).toBeGreaterThan(1);
    });

    const acquire = (
      extra: Partial<ShapeRun & ShapeTextBodyAcquisitionFacts>, textVert: string | null = null,
      parentContainer?: { widthPt: number; heightPt: number }, alignment = 'left',
    ) => {
      const { ctx } = makeMatrixCtx();
      const shape = Object.assign(richTextbox([run(TEXT)], textVert, alignment), {
        textWrap: 'none', textAutofit: 'none', textInsetL: 5, textInsetR: 5,
      }, extra);
      const state = { ...shapeAcquisitionState(ctx, {}), ...(parentContainer ? { parentContainer } : {}) };
      return acquireShapeTextBoxForTest(shape, 0, 0, 60, 100, ctx, 1, {}, state)!;
    };
    const lines = (box: TextBoxLayout) => box.story.blocks
      .flatMap((block) => block.kind === 'paragraph' ? block.lines : []);

    // §21.1.2.1.1 horzOverflow/vertOverflow default `overflow`; §21.1.2.1.2
    // shows wrap="none" with noAutofit extending outside the box.
    it('does not clip an unwrapped fixed box unless bodyPr asks for it', () => {
      expect(acquire({}).clipBounds).toBeUndefined();
      expect(acquire({ textHorzOverflow: 'overflow', textVertOverflow: 'overflow' }).clipBounds).toBeUndefined();
      const horizontal = acquire({ textHorzOverflow: 'clip' }).clipBounds!;
      expect(horizontal.xPt).toBeCloseTo(5);
      expect(horizontal.widthPt).toBeCloseTo(10 * TEXT.length);
      expect(horizontal.heightPt).toBeGreaterThan(1e5);
      const vertical = acquire({ textVertOverflow: 'clip' }).clipBounds!;
      expect(vertical.widthPt).toBeGreaterThan(1e5);
      expect(vertical.heightPt).toBeCloseTo(100);
      // A vertical body's logical frame turns the physical axes.
      const turned = acquire({ textHorzOverflow: 'clip' }, 'vert').clipBounds!;
      expect(turned.widthPt).toBeGreaterThan(1e5);
      expect(turned.heightPt).toBeCloseTo(50);
      // A wrapped fixed box keeps the measured Word clip.
      expect(acquire({ textWrap: 'square' }).clipBounds).toBeDefined();
    });

    // §21.1.2.1.4 spAutoFit: the box contains the unwrapped text in both axes.
    it('grows a spAutoFit box along the line as well as across it', () => {
      const box = acquire({ textAutofit: 'sp' });
      expect(lines(box)).toHaveLength(1);
      expect(box.flowBounds.widthPt).toBeCloseTo(10 * TEXT.length + 10);
      expect(box.flowBounds.heightPt).toBeCloseTo(10);
      expect(box.flowBounds.xPt).toBeCloseTo(0);
      // Centred text is centred in the grown band, inside the box.
      const centred = lines(acquire({ textAutofit: 'sp' }, null, undefined, 'center'))[0]!;
      expect(centred.bounds.xPt).toBeCloseTo(5);
      // vert: the inline axis is physical top to bottom (insets tIns/bIns, 0
      // here); the block axis takes lIns/rIns.
      const turned = acquire({ textAutofit: 'sp' }, 'vert');
      expect(turned.flowBounds.heightPt).toBeCloseTo(10 * TEXT.length);
      expect(turned.flowBounds.widthPt).toBeCloseTo(10.35 + 10); // the vert line box (above)
    });

    it.each(['none', 'norm', 'sp'])('narrows a box wider than its text and keeps the stored height unless spAutoFit (%s)', (textAutofit) => {
      const place = (textVert: string | null, extra: object = {}) => {
        const short = Object.assign(richTextbox([run('AB'), run('CD')], textVert, 'center'), {
          textWrap: 'none', textAutofit, textInsetL: 5, textInsetR: 5,
        }, extra);
        const { ctx } = makeMatrixCtx();
        return acquireShapeTextBoxForTest(short, 0, 0, 60, 100, ctx, 1)!;
      };
      const box = place(null);
      expect(box.flowBounds.xPt).toBeCloseTo(0);
      expect(box.flowBounds.widthPt).toBeCloseTo(50);
      expect(box.flowBounds.heightPt).toBeCloseTo(textAutofit === 'sp' ? 10 : 100);
      expect(lines(box)[0]!.bounds.xPt).toBeCloseTo(5);
      // Not measured: a turned box keeps its stored width.
      expect(place(null, { rotation: 90 }).flowBounds.widthPt).toBeCloseTo(60);
    });

    // The fitted extent is the text band plus both insets, also when the
    // authored box is narrower than its insets.
    it('fits the band plus the full insets of a box narrower than its insets', () => {
      const narrow = Object.assign(richTextbox([run('AB')], null), {
        textWrap: 'none', textAutofit: 'sp', textInsetL: 20, textInsetR: 20,
      });
      const { ctx } = makeMatrixCtx();
      const box = acquireShapeTextBoxForTest(narrow, 0, 0, 30, 100, ctx, 1)!;
      expect(box.flowBounds.widthPt).toBeCloseTo(60);
      expect(lines(box)).toHaveLength(1);
      expect(lines(box)[0]!.bounds.xPt).toBeCloseTo(20);
    });

    // §20.1.10.84 vertOverflow="ellipsis" is not implemented: a body that
    // asks for it is laid out, clipped and painted as a wrapped (`square`)
    // body, with no U+2026, whatever its wrap and autofit.
    it('lays out an ellipsis body as a wrapped body', () => {
      const paint = (
        extra: Partial<ShapeRun & ShapeTextBodyAcquisitionFacts>, textVert: string | null, heightPt: number,
      ) => {
        const { ctx, glyphs } = makeMatrixCtx();
        const shape = Object.assign(richTextbox([run(TEXT)], textVert), { textAutofit: 'none' }, extra);
        shape.textBlocks = [TEXT, 'CD', 'EF', 'GH'].map((text) => ({
          text, fontSizePt: 10, alignment: 'left', runs: [run(text)],
        }));
        const state = { ...shapeAcquisitionState(ctx, {}), parentContainer: { widthPt: 400, heightPt: 400 } };
        const box = acquireAndPaintShapeTextBox(shape, 0, 0, 60, heightPt, ctx, 1, {}, new Map(), state)!;
        return { box, glyphs };
      };
      for (const textVert of [null, 'vert']) {
        for (const heightPt of [25, 100]) {
          for (const textAutofit of ['none', 'sp']) {
            const ellipsis = paint({ textWrap: 'none', textVertOverflow: 'ellipsis', textAutofit }, textVert, heightPt);
            const wrapped = paint({ textWrap: 'square', textAutofit }, textVert, heightPt);
            expect(ellipsis.box).toEqual(wrapped.box);
            expect(ellipsis.glyphs).toEqual(wrapped.glyphs);
            expect(ellipsis.glyphs.some((g) => g.text.includes('\u2026'))).toBe(false);
          }
        }
      }
      // A fixed 60x100pt box: KLMNO stays on its own third line.
      const fixed = paint({ textWrap: 'none', textVertOverflow: 'ellipsis' }, null, 100);
      expect(lines(fixed.box).length).toBeGreaterThan(lines(paint({ textWrap: 'none' }, null, 100).box).length);
      const word = fixed.glyphs.find((g) => g.text.startsWith('KLMNO'))!;
      expect(word.devX).toBeCloseTo(0);
    });

    // [MS-OI29500] §2.1.1347: Word lets an unwrapped body flow to the width of
    // the anchor's parent container.
    it('breaks unwrapped lines at the parent container extent', () => {
      const container = { widthPt: 120, heightPt: 130 };
      const fitted = acquire({ textAutofit: 'sp' }, null, container);
      // The 110pt band (120pt less the 5pt insets) breaks after FGHIJ; the
      // line-end space hangs.
      expect(lines(fitted)).toHaveLength(2);
      expect(fitted.flowBounds.widthPt).toBeCloseTo(120);
      const fixed = acquire({}, null, container);
      expect(lines(fixed)).toHaveLength(2);
      expect(fixed.flowBounds.widthPt).toBeCloseTo(120);
      // A container the line fits leaves it unbroken.
      expect(lines(acquire({}, null, { widthPt: 400, heightPt: 10 }))).toHaveLength(1);
    });

    // The container width is a maximum: a box wider than its column still
    // breaks its lines at the column less the insets.
    it('never sets lines wider than the parent container in a wider box', () => {
      const { ctx } = makeMatrixCtx();
      for (const textAutofit of ['none', 'sp']) {
        const shape = Object.assign(richTextbox([run(TEXT)], null), {
          textWrap: 'none', textAutofit, textInsetL: 5, textInsetR: 5,
        });
        const state = { ...shapeAcquisitionState(ctx, {}), parentContainer: { widthPt: 120, heightPt: 400 } };
        const box = acquireShapeTextBoxForTest(shape, 0, 0, 300, 100, ctx, 1, {}, state)!;
        expect(lines(box)).toHaveLength(2);
        for (const line of lines(box)) {
          const texts = line.placements.flatMap((p) => p.kind === 'text' && p.text.trim() !== '' ? [p] : []);
          // Ink end: the recording font advances every code point by 10pt;
          // a line-end space hangs.
          const end = Math.max(...texts.map((p) => p.bounds.xPt + 10 * [...p.text.trimEnd()].length));
          expect(end - 5).toBeLessThanOrEqual(110 + 1e-6);
        }
        expect(box.flowBounds.widthPt).toBeCloseTo(300);
      }
    });

    it('takes the extent of its text only where its outline is a rectangle', () => {
      const { ctx } = makeMatrixCtx();
      const widthPt = (outline: object) => acquireShapeTextBoxForTest(Object.assign(richTextbox([run('AB')], null),
        { textWrap: 'none', textAutofit: 'none' }, outline), 0, 0, 300, 100, ctx, 1, {}, shapeAcquisitionState(ctx, {}))!.flowBounds.widthPt;
      const path = (...points: [number, number][]) => ({ presetGeometry: null, subpaths: [[
        ...points.map(([x, y], index) => ({ cmd: index ? 'lineTo' : 'moveTo', x, y })), { cmd: 'close' }]] });
      expect(widthPt({})).toBeCloseTo(20);
      // The path of the VML text box type (o:spt 202).
      expect(widthPt(path([0, 0], [0, 1], [1, 1], [1, 0]))).toBeCloseTo(20);
      for (const outline of [{ presetGeometry: 'ellipse' }, { presetGeometry: 'rightArrow' }, path([0, 0], [0, 1], [1, 1]),
        path([0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5])]) expect(widthPt(outline)).toBeCloseTo(300);
    });

    // The container bounds the lines, not the box: lines that fit it are set
    // as they are without a container.
    it('sets lines that fit the container as without one', () => {
      const { ctx } = makeMatrixCtx();
      const place = (alignment: string, parentContainer?: { widthPt: number; heightPt: number }) => {
        const shape = Object.assign(richTextbox([run('AB')], null, alignment), { textWrap: 'none', textAutofit: 'none' });
        const state = { ...shapeAcquisitionState(ctx, {}), ...(parentContainer ? { parentContainer } : {}) };
        return lines(acquireShapeTextBoxForTest(shape, 0, 0, 300, 100, ctx, 1, {}, state)!);
      };
      for (const alignment of ['left', 'center', 'right']) {
        const free = place(alignment);
        const contained = place(alignment, { widthPt: 120, heightPt: 400 });
        expect(contained).toHaveLength(1);
        expect(contained[0]!.bounds.xPt).toBeCloseTo(free[0]!.bounds.xPt);
      }
    });

    // Each paragraph decides for itself: one that must break at the container
    // does not move the lines of one that fits.
    it('keeps the inset band of a fitting paragraph beside one that breaks', () => {
      const { ctx } = makeMatrixCtx();
      const place = (texts: readonly (readonly [string, string])[], parentContainer?: { widthPt: number; heightPt: number }) => {
        const shape = Object.assign(richTextbox([run('AB')], null, 'right'), { textWrap: 'none', textAutofit: 'none' });
        shape.textBlocks = texts.map(([text, alignment]) => ({ text, fontSizePt: 10, alignment, runs: [run(text)] }));
        const state = { ...shapeAcquisitionState(ctx, {}), ...(parentContainer ? { parentContainer } : {}) };
        return acquireShapeTextBoxForTest(shape, 0, 0, 300, 100, ctx, 1, {}, state)!;
      };
      const container = { widthPt: 120, heightPt: 400 };
      for (const alignment of ['left', 'center', 'right']) {
        const mixed = place([['AB', alignment], [TEXT, 'left']], container);
        const [short, long] = mixed.story.blocks.flatMap((block) => block.kind === 'paragraph' ? [block] : []);
        expect(short!.lines).toHaveLength(1);
        // The box, which a broken paragraph leaves as it is, is 300pt wide.
        expect(short!.lines[0]!.bounds.xPt).toBeCloseTo({ left: 0, center: 140, right: 280 }[alignment]!);
        // The 170pt paragraph breaks at the 120pt container.
        expect(long!.lines).toHaveLength(2);
        expect(long!.lines[0]!.bounds.xPt).toBeCloseTo(0);
      }
      // 20pt right-aligned line in the 300pt box: x = 280pt.
      const right = place([['AB', 'right'], [TEXT, 'left']], container);
      expect(lines(right)[0]!.bounds.xPt).toBeCloseTo(280);
    });

    // The container limit counts what ordinary wrapping counts: a paragraph's
    // indents take part of the band.
    it('breaks an indented paragraph that passes the container with its indent', () => {
      const { ctx } = makeMatrixCtx();
      const place = (indent: object) => {
        const shape = Object.assign(richTextbox([run('AB')], null), { textWrap: 'none', textAutofit: 'none' });
        shape.textBlocks = [{ text: 'ABCD EFGHI', fontSizePt: 10, alignment: 'left', runs: [run('ABCD EFGHI')], ...indent }];
        const state = { ...shapeAcquisitionState(ctx, {}), parentContainer: { widthPt: 120, heightPt: 400 } };
        return lines(acquireShapeTextBoxForTest(shape, 0, 0, 300, 100, ctx, 1, {}, state)!);
      };
      // The 100pt line fits the 120pt column alone, and with indents up to 20pt.
      expect(place({})).toHaveLength(1);
      expect(place({ indentLeft: 20 })).toHaveLength(1);
      for (const indent of [{ indentLeft: 30 }, { indentRight: 30 }, { indentFirst: 30 },
        { indentLeft: 15, indentRight: 15 }]) {
        const broken = place(indent);
        expect(broken).toHaveLength(2);
        for (const line of broken) {
          const text = line.placements.flatMap((p) => p.kind === 'text' ? [p.text] : []).join('').trimEnd();
          expect(line.bounds.xPt + 10 * text.length).toBeLessThanOrEqual(120 + 1e-6);
        }
      }
      // A hanging first line starts at the band's edge: 100pt still fits.
      expect(place({ indentLeft: 30, indentFirst: -30 })).toHaveLength(1);
    });

    // A paragraph that surely fits the container is laid out once: the
    // wrapped layout runs only when a line may pass the limit.
    it('lays out a paragraph that fits the container once', () => {
      const { ctx } = makeMatrixCtx();
      const wrappedLayouts = (text: string, extra: object) => {
        const shape = Object.assign(richTextbox([run('AB')], null), { textWrap: 'none', textAutofit: 'none' });
        shape.textBlocks = [{ text, fontSizePt: 10, alignment: 'left', runs: [run(text)], ...extra }];
        const state = { ...shapeAcquisitionState(ctx, {}), parentContainer: { widthPt: 120, heightPt: 400 } };
        const before = noWrapMaximumWork.wrappedLayouts;
        acquireShapeTextBoxForTest(shape, 0, 0, 300, 100, ctx, 1, {}, state);
        return noWrapMaximumWork.wrappedLayouts - before;
      };
      expect(wrappedLayouts('AB', {})).toBe(0);
      expect(wrappedLayouts('AB', { indentLeft: 30 })).toBe(0);
      expect(wrappedLayouts('AB', { indentLeft: 30, indentRight: 30, indentFirst: 20 })).toBe(0);
      expect(wrappedLayouts('AB', { indentLeft: 30, indentFirst: -30 })).toBe(0);
      expect(wrappedLayouts('AB\tCD', { indentLeft: 10 })).toBe(0);
      for (const alignment of ['center', 'right']) {
        expect(wrappedLayouts('AB', { alignment, indentLeft: 30, indentRight: 30 })).toBe(0);
      }
      // 100pt with a 30pt indent may pass the 120pt column: the breaker decides.
      expect(wrappedLayouts('ABCD EFGHI', { indentLeft: 30 })).toBe(1);
      expect(wrappedLayouts('ABCD EFGHI', { alignment: 'right', indentRight: 30 })).toBe(1);
    });

    it('breaks a vertical unwrapped body at its column height (library policy)', () => {
      expect(lines(acquire({}, 'vert', { widthPt: 400, heightPt: 120 })).length).toBeGreaterThan(1);
      expect(lines(acquire({}, 'vert', { widthPt: 400, heightPt: 400 }))).toHaveLength(1);
    });
  });

  it('WordArt keeps physical inset axes and moves anchors along LTR columns', () => {
    const draw = (extra: Partial<ShapeRun>) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const shape = Object.assign(richTextbox([run('AB')], 'wordArtVert'), extra);
      acquireAndPaintShapeTextBox(shape, 0, 0, 100, 100, ctx, 1, {});
      return glyphs[0];
    };
    const start = draw({});
    const inset = draw({ textInsetL: 10, textInsetT: 20 });
    expect(inset.devX - start.devX).toBeCloseTo(10);
    expect(inset.devY - start.devY).toBeCloseTo(20);
    const center = draw({ textAnchor: 'ctr' });
    const end = draw({ textAnchor: 'b' });
    expect(center.devX).toBeGreaterThan(start.devX);
    expect(end.devX).toBeGreaterThan(center.devX);
  });

  it('WordArt keeps emoji presentation clusters upright alongside sideways Latin', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run('A👩‍💻🇯🇵')], 'wordArtVert'), 0, 0, 200, 100, ctx, 1, {});
    expect(norm(glyphs.find((g) => g.text === 'A')!.angleDeg)).toBeCloseTo(90);
    const emoji = glyphs.filter((g) => /\p{Emoji_Presentation}/u.test(g.text));
    expect(emoji.length).toBeGreaterThan(0);
    for (const glyph of emoji) expect(norm(glyph.angleDeg)).toBeCloseTo(0);
  });

  it.each([
    [30, false, false, 120], [90, false, false, 180],
    [0, true, false, 90], [0, false, true, -90],
  ])('WordArt text frame rotation=%s flipH=%s flipV=%s', (rotation, flipH, flipV, angle) => {
    const { ctx, glyphs } = makeMatrixCtx();
    const shape = { ...richTextbox([run('AB')], 'wordArtVert'), rotation, flipH, flipV };
    acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
    expect(norm(glyphs.find((g) => g.text === 'A')!.angleDeg)).toBeCloseTo(norm(angle));
  });

  it('rotated glyphs land INSIDE the physical box (transform pivots on box centre)', () => {
    // A vert box of physical 200×100: after the +90° rotation about the centre,
    // every drawn glyph's device origin must still fall within the physical box.
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run(CJK + CJK + LAT)], 'vert'), 0, 0, 200, 100, ctx, 1, {});
    expect(glyphs.length).toBeGreaterThan(0);
    for (const g of glyphs) {
      expect(g.devX, `${g.text} devX in [0,200]`).toBeGreaterThanOrEqual(-1);
      expect(g.devX).toBeLessThanOrEqual(201);
      expect(g.devY, `${g.text} devY in [0,100]`).toBeGreaterThanOrEqual(-1);
      expect(g.devY).toBeLessThanOrEqual(101);
    }
  });

  it('eaVert justified (both) column advances by NATURAL width — no §17.18.44 stretch drift', () => {
    // A justified (`both`) eaVert paragraph that WRAPS: the first column has slack
    // (a long Latin word can't break mid-word, so it wraps whole), which the
    // horizontal justify pass would distribute into inter-segment gaps. Inside an
    // eaVert cell that distribution must NOT be painted — the column flows
    // start-aligned by its natural measured widths — so the four CJK cells on the
    // first column stay UNIFORMLY spaced across the two-run boundary. (The prior
    // bug advanced by the justify-expanded width, opening a gap at the run seam.)
    const { ctx, glyphs } = makeMatrixCtx();
    const two: ShapeTextRun[] = [run('経経'), run('済済'), run('ABCDEFGHIJ')];
    const block: ShapeText = {
      text: '経経済済ABCDEFGHIJ',
      fontSizePt: 10,
      alignment: 'both',
      runs: two,
    };
    const shape = {
      type: 'shape', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      textBlocks: [block], textAnchor: 't',
      textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textVert: 'eaVert',
    } as unknown as ShapeRun;
    // Box 200×100 → logical column length 100 → 10 cells of the 10px font. The
    // first column holds 経経済済 (4 cells); ABCDEFGHIJ (10 cells) wraps whole.
    acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
    const cjk = glyphs.filter((g) => /[経済]/.test(g.text) && [...g.text].length === 1);
    expect(cjk.length, 'four upright CJK cells on the justified first column').toBe(4);
    // The along-column axis is device +y (the +90° frame maps local +x → +y).
    const dys = cjk.map((g) => g.devY).sort((a, b) => a - b);
    const gaps = dys.slice(1).map((v, i) => v - dys[i]);
    const minGap = Math.min(...gaps);
    const maxGap = Math.max(...gaps);
    // All three inter-cell gaps equal (uniform natural pitch); the bug widened the
    // run1→run2 gap by the distributed slack.
    expect(maxGap - minGap, `uniform cell pitch, gaps=${gaps}`).toBeLessThan(0.5);
  });

  it('vert vs vert270 stack lines to OPPOSITE sides of the box centre', () => {
    // Two lines (a hard wrap via two blocks) → the second line sits on the
    // opposite cross-side for vert (R→L, leftwards) vs vert270 (L→R, rightwards).
    const two = (v: string) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const block2: ShapeText = { text: CJK, fontSizePt: 10, alignment: 'left', runs: [run(CJK)] };
      const shape = richTextbox([run(CJK)], v);
      (shape as unknown as { textBlocks: ShapeText[] }).textBlocks.push(block2);
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      return glyphs;
    };
    const gv = two('vert');
    const g270 = two('vert270');
    // Box centre is at device x = 100 (w=200). vert: lines go R→L, so line 1 sits
    // right of centre, line 2 left. vert270: L→R, mirrored.
    expect(gv[0].devX).toBeGreaterThan(gv[gv.length - 1].devX);
    expect(g270[0].devX).toBeLessThan(g270[g270.length - 1].devX);
  });

  // ── (a) mongolianVert (§20.1.10.83) ──────────────────────────────────────
  // GT (batch-3 adjudication): identical per-glyph orientation to eaVert (CJK
  // UPRIGHT, Latin sideways 90° CW), but the line/column progression is the
  // MIRROR of eaVert — columns advance LEFT→RIGHT instead of right→left.
  it('mongolianVert: CJK upright (0°) while Latin stays sideways (+90°) — same as eaVert', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    acquireAndPaintShapeTextBox(richTextbox([run(CJK), run(LAT)], 'mongolianVert'), 0, 0, 200, 100, ctx, 1, {});
    const cjk = glyphs.find((g) => g.text.includes(CJK));
    const lat = glyphs.find((g) => g.text.includes(LAT));
    expect(cjk, 'CJK glyph drawn').toBeDefined();
    expect(lat, 'Latin glyph drawn').toBeDefined();
    expect(NEAR(norm(cjk!.angleDeg), 0), `CJK @${cjk!.angleDeg}`).toBe(true);
    expect(NEAR(norm(lat!.angleDeg), 90), `Latin @${lat!.angleDeg}`).toBe(true);
  });

  it('mongolianVert stacks columns LEFT→RIGHT (mirror of eaVert R→L)', () => {
    // Two blocks (two columns). eaVert puts the first column on the RIGHT and the
    // second to its left; mongolianVert mirrors it — first column on the LEFT,
    // second to its right.
    const twoCols = (v: string) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const block2: ShapeText = { text: CJK, fontSizePt: 10, alignment: 'left', runs: [run(CJK)] };
      const shape = richTextbox([run(CJK)], v);
      (shape as unknown as { textBlocks: ShapeText[] }).textBlocks.push(block2);
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      return glyphs;
    };
    const ea = twoCols('eaVert');
    const mn = twoCols('mongolianVert');
    // eaVert: first column right of the last. mongolianVert: first column LEFT.
    expect(ea[0].devX).toBeGreaterThan(ea[ea.length - 1].devX);
    expect(mn[0].devX, `mongolianVert first col @${mn[0].devX} < last @${mn[mn.length - 1].devX}`)
      .toBeLessThan(mn[mn.length - 1].devX);
  });

  // ── (b) eaVert + ruby (§17.3.3.25) ───────────────────────────────────────
  // GT: furigana sits on the RIGHT side of the vertical base column, upright,
  // running top→bottom. In the +90° CW frame the physical RIGHT is device +x.
  it('eaVert ruby draws furigana upright on the device-RIGHT of the base column', () => {
    const { ctx, glyphs } = makeMatrixCtx();
    const baseRun: ShapeTextRun = {
      text: '漢字',
      fontSizePt: 10,
      fontFamily: 'NotInMetrics',
      ruby: { text: 'かんじ', fontSizePt: 5 },
    };
    acquireAndPaintShapeTextBox(richTextbox([baseRun], 'eaVert'), 0, 0, 200, 100, ctx, 1, {});
    const base = glyphs.filter((g) => /[漢字]/.test(g.text));
    const ruby = glyphs.filter((g) => /[かんじ]/.test(g.text));
    expect(base.length, 'base glyphs drawn').toBeGreaterThan(0);
    expect(ruby.length, 'ruby glyphs drawn').toBe(3);
    // Ruby stands upright (net 0°), like the upright CJK base cells.
    for (const r of ruby) expect(NEAR(norm(r.angleDeg), 0), `ruby ${r.text}@${r.angleDeg}`).toBe(true);
    // Physical RIGHT = device +x: every ruby glyph is right of every base glyph.
    const baseMaxX = Math.max(...base.map((g) => g.devX));
    const rubyMinX = Math.min(...ruby.map((g) => g.devX));
    expect(rubyMinX, `ruby minX ${rubyMinX} > base maxX ${baseMaxX}`).toBeGreaterThan(baseMaxX);
    // Exact cross offset comes from retained selected-face ink: base ascent 8pt
    // plus guide descent 1pt = 9pt. No em-ratio placement is reconstructed.
    const meanBaseX = base.reduce((s, g) => s + g.devX, 0) / base.length;
    const meanRubyX = ruby.reduce((s, g) => s + g.devX, 0) / ruby.length;
    expect(meanRubyX - meanBaseX, `cross offset ${meanRubyX - meanBaseX} = base ascent + guide descent`)
      .toBeCloseTo(9, 5);
  });

  // ── (c) vert + inline image: image stays UPRIGHT ─────────────────────────
  // GT: the inline raster keeps its physical orientation (a graphic is not text),
  // even though the surrounding `vert` glyphs rotate 90° CW.
  it('vert inline image is drawn UPRIGHT (net 0°), not rotated with the text frame', () => {
    const { ctx, images } = makeMatrixCtx();
    const imgBlock: ShapeText = {
      text: '', fontSizePt: 10, alignment: 'left',
      imagePath: 'word/media/image1.png', imageWidthPt: 24, imageHeightPt: 36,
    } as unknown as ShapeText;
    const shape = richTextbox([{ text: CJK, fontSizePt: 10, fontFamily: 'NotInMetrics' }], 'vert');
    (shape as unknown as { textBlocks: ShapeText[] }).textBlocks.push(imgBlock);
    const fakeBmp = { width: 24, height: 36 } as unknown as ImageBitmap;
    const imgs = new Map<string, ImageBitmap>([['word/media/image1.png', fakeBmp]]);
    acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {}, imgs as never);
    expect(images.length, 'one image drawn').toBe(1);
    // Upright: the net rotation cancels the +90° page frame → 0°.
    expect(NEAR(norm(images[0].angleDeg), 0), `image @${images[0].angleDeg}`).toBe(true);
    // Portrait aspect preserved (physical 24×36, not swapped to 36×24). The draw
    // dimensions in the upright local frame are width=physical-width,
    // height=physical-height (the callback receives dw=cross, dh=along).
    expect(Math.abs(images[0].w)).toBeCloseTo(24, 3);
    expect(Math.abs(images[0].h)).toBeCloseTo(36, 3);
  });

  it('vert270 inline image is ALSO drawn upright (net 0°), not −180° (counter-rotation sign)', () => {
    // vert270's page frame is −90°, so the image counter-rotation must be +90°
    // (not the −90° the +90° modes use) — otherwise the raster is flipped 180°.
    const { ctx, images } = makeMatrixCtx();
    const imgBlock: ShapeText = {
      text: '', fontSizePt: 10, alignment: 'left',
      imagePath: 'word/media/image1.png', imageWidthPt: 24, imageHeightPt: 36,
    } as unknown as ShapeText;
    const shape = richTextbox([{ text: CJK, fontSizePt: 10, fontFamily: 'NotInMetrics' }], 'vert270');
    (shape as unknown as { textBlocks: ShapeText[] }).textBlocks.push(imgBlock);
    const fakeBmp = { width: 24, height: 36 } as unknown as ImageBitmap;
    const imgs = new Map<string, ImageBitmap>([['word/media/image1.png', fakeBmp]]);
    acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {}, imgs as never);
    expect(images.length).toBe(1);
    expect(NEAR(norm(images[0].angleDeg), 0), `vert270 image @${images[0].angleDeg}`).toBe(true);
  });

  it('vertical inline image reserves its physical WIDTH (crossExtent), not its height, along the column stack', () => {
    // Two CJK text columns sandwich the image column; their cross (device-x)
    // separation = text-line-box + the image's reserved cross extent. A tall-thin
    // image (10 wide × 90 tall) reserves its physical WIDTH 10 (crossExtent) — the
    // fitH-vs-crossExtent bug would instead reserve its 90-tall height, pushing the
    // trailing column ~80px further, so the separation cleanly distinguishes them.
    const { ctx, glyphs } = makeMatrixCtx();
    const imgBlock: ShapeText = {
      text: '', fontSizePt: 10, alignment: 'left',
      imagePath: 'word/media/image1.png', imageWidthPt: 10, imageHeightPt: 90,
    } as unknown as ShapeText;
    const shape = richTextbox([{ text: CJK, fontSizePt: 10, fontFamily: 'NotInMetrics' }], 'vert');
    const tb = shape as unknown as { textBlocks: ShapeText[] };
    tb.textBlocks.push(imgBlock);
    tb.textBlocks.push({ text: CJK, fontSizePt: 10, alignment: 'left', runs: [run(CJK)] } as ShapeText);
    const fakeBmp = { width: 10, height: 90 } as unknown as ImageBitmap;
    const imgs = new Map<string, ImageBitmap>([['word/media/image1.png', fakeBmp]]);
    acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {}, imgs as never);
    const cjk = glyphs.filter((g) => g.text.includes(CJK));
    const firstCol = cjk[0].devX;
    const lastCol = cjk[cjk.length - 1].devX;
    const sep = Math.abs(firstCol - lastCol);
    // Separation ≈ one text line box (~10-14) + image cross 10 ≈ 20-30. With the
    // bug (reserving the 90 height) it would exceed 90. Assert well below 90.
    expect(sep, `two-column separation ${sep} reflects image cross 10, not height 90`).toBeLessThan(45);
    expect(sep, `columns are actually separated ${sep}`).toBeGreaterThan(12);
  });

  // ── cross-axis spacing (sample-53 class regressions) ─────────────────────
  // GT (Word PDF): a ruby-bearing line's COLUMN is widened by the ruby
  // selected-face ink reservation acquired by layoutLines(), so the base column clears the
  // previous column instead of the furigana overprinting it.
  it('eaVert ruby line widens its column advance by the ruby reservation (§17.3.3.25)', () => {
    const advance = (withRuby: boolean): number => {
      const { ctx, glyphs } = makeMatrixCtx();
      const labelBlock: ShapeText = {
        text: CJK, fontSizePt: 10, alignment: 'left',
        runs: [{ text: CJK, fontSizePt: 10, fontFamily: 'NotInMetrics' }],
      };
      const baseRun: ShapeTextRun = {
        text: '漢', fontSizePt: 10, fontFamily: 'NotInMetrics',
        ...(withRuby ? { ruby: { text: 'かん', fontSizePt: 5 } } : {}),
      };
      const baseBlock: ShapeText = { text: '漢', fontSizePt: 10, alignment: 'left', runs: [baseRun] };
      const shape = richTextbox([{ text: CJK, fontSizePt: 10, fontFamily: 'NotInMetrics' }], 'eaVert');
      (shape as unknown as { textBlocks: ShapeText[] }).textBlocks = [labelBlock, baseBlock];
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const label = glyphs.find((g) => g.text.includes(CJK));
      const base = glyphs.find((g) => g.text.includes('漢'));
      expect(label, 'label glyph drawn').toBeDefined();
      expect(base, 'base glyph drawn').toBeDefined();
      // eaVert stacks columns R→L: the base column sits LEFT of the label column.
      return label!.devX - base!.devX;
    };
    const plain = advance(false);
    const withRuby = advance(true);
    // Base ascent 8pt + guide descent 1pt = 9pt of exact retained reserve.
    expect(withRuby - plain, `ruby advance ${withRuby} vs plain ${plain}`).toBeCloseTo(9, 5);
  });

  // WORD_VERTICAL_LINE_CENTRED_BOX.
  it('mongolianVert reverses the strip order and keeps the arrangement inside each strip', () => {
    const firstColumnCenterX = (mode: 'eaVert' | 'mongolianVert'): number => {
      const { ctx, glyphs } = makeMatrixCtx();
      const shape = richTextbox([{ text: CJK, fontSizePt: 11, fontFamily: 'NotInMetrics' }], mode);
      const [block] = (shape as unknown as { textBlocks: ShapeText[] }).textBlocks;
      // Exact 20pt line box > the 11pt glyph box → asymmetric leading exposes a
      // non-mirrored centerline (natural == lineH would accidentally pass).
      (block as unknown as { lineSpacingRule: string; lineSpacingVal: number }).lineSpacingRule = 'exact';
      (block as unknown as { lineSpacingRule: string; lineSpacingVal: number }).lineSpacingVal = 20;
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const glyph = glyphs.find((g) => g.text.includes(CJK));
      expect(glyph, 'first-column glyph drawn').toBeDefined();
      // Upright CJK cells draw centred on the column centerline, so devX IS the
      // centerline's cross position.
      return glyph!.devX;
    };
    const eaX = firstColumnCenterX('eaVert');
    const mongolianX = firstColumnCenterX('mongolianVert');
    // The strips run in reverse order but each keeps the eaVert arrangement
    // (WORD_VERTICAL_LINE_CENTRED_BOX): the exact 20pt line's axis stands as
    // far from the strip's right edge as in the first eaVert strip [180, 200].
    expect(mongolianX, `mongolian axis ${mongolianX} keeps the eaVert offset ${eaX}`).toBeCloseTo(eaX - 180, 5);
  });

  // mongolianVert + ruby: the furigana keeps its orientation side (physical
  // RIGHT of the base column, like eaVert) — so the mirror must keep the BASE
  // cell at its non-ruby mirrored position and spend the ruby reservation on
  // the band's interior (right) side. Mirroring the ruby-inflated baseline
  // offset naively would shove the base toward the band's right edge and paint
  // the furigana on top of the NEXT column.
  it('mongolianVert ruby line keeps its base column mirrored and reserves toward the next column', () => {
    const render = (withRuby: boolean) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const rubyBlock: ShapeText = {
        text: '漢', fontSizePt: 10, alignment: 'left',
        runs: [{
          text: '漢', fontSizePt: 10, fontFamily: 'NotInMetrics',
          ...(withRuby ? { ruby: { text: 'かん', fontSizePt: 5 } } : {}),
        }],
      };
      const nextBlock: ShapeText = {
        text: CJK, fontSizePt: 10, alignment: 'left',
        runs: [{ text: CJK, fontSizePt: 10, fontFamily: 'NotInMetrics' }],
      };
      const shape = richTextbox([{ text: '漢', fontSizePt: 10, fontFamily: 'NotInMetrics' }], 'mongolianVert');
      (shape as unknown as { textBlocks: ShapeText[] }).textBlocks = [rubyBlock, nextBlock];
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const base = glyphs.find((g) => g.text.includes('漢'));
      const next = glyphs.find((g) => g.text.includes(CJK));
      const ruby = glyphs.filter((g) => /[かん]/.test(g.text));
      expect(base, 'base glyph drawn').toBeDefined();
      expect(next, 'next-column glyph drawn').toBeDefined();
      if (withRuby) expect(ruby.length, 'ruby glyphs drawn').toBe(2);
      return { baseX: base!.devX, nextX: next!.devX, rubyXs: ruby.map((g) => g.devX) };
    };
    const plain = render(false);
    const withRuby = render(true);
    // The base column does NOT move: the reservation goes to the ruby side
    // (band interior), not the flow-start edge.
    expect(withRuby.baseX, `base ${withRuby.baseX} unmoved from ${plain.baseX}`).toBeCloseTo(plain.baseX, 5);
    // The NEXT column (to the right, L→R) advances by the ruby reservation.
    expect(withRuby.nextX - plain.nextX, 'next column pushed by the reservation').toBeCloseTo(9, 5);
    // The furigana sits BETWEEN its base column and the next column — physical
    // right of the base (orientation preserved), clear of the next column.
    for (const rx of withRuby.rubyXs) {
      expect(rx, `ruby ${rx} right of base ${withRuby.baseX}`).toBeGreaterThan(withRuby.baseX);
      expect(rx, `ruby ${rx} clears next column ${withRuby.nextX}`).toBeLessThan(withRuby.nextX - 5);
    }
  });

  it('mongolianVert hpsRaise increases the ruby-bearing column advance by the reservation delta', () => {
    const render = (ruby: false | { hpsRaisePt?: number }) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const baseSizePt = 15;
      const rubySizePt = 7.5;
      const baseRun: ShapeTextRun = {
        text: '漢', fontSizePt: baseSizePt, fontFamily: 'NotInMetrics',
        ...(ruby ? { ruby: { text: 'かん', fontSizePt: rubySizePt, ...ruby } } : {}),
      };
      const rubyBlock: ShapeText = {
        text: '漢', fontSizePt: baseSizePt, alignment: 'left',
        runs: [baseRun],
      };
      const nextBlock: ShapeText = {
        text: CJK, fontSizePt: baseSizePt, alignment: 'left',
        runs: [{ text: CJK, fontSizePt: baseSizePt, fontFamily: 'NotInMetrics' }],
      };
      const shape = richTextbox([baseRun], 'mongolianVert');
      (shape as unknown as { textBlocks: ShapeText[] }).textBlocks = [rubyBlock, nextBlock];
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const base = glyphs.find((g) => g.text.includes('漢'));
      const next = glyphs.find((g) => g.text.includes(CJK));
      const rubyGlyphs = glyphs.filter((g) => /[かん]/.test(g.text));
      expect(base, 'base glyph drawn').toBeDefined();
      expect(next, 'next-column glyph drawn').toBeDefined();
      if (ruby) expect(rubyGlyphs.length, 'ruby glyphs drawn').toBe(2);
      return {
        columnAdvance: next!.devX - base!.devX,
        rubyCrossOffset: rubyGlyphs.length > 0
          ? Math.max(...rubyGlyphs.map((g) => g.devX)) - base!.devX
          : NaN,
      };
    };

    const plain = render(false);
    const fallback = render({});
    const zero = render({ hpsRaisePt: 0 });
    const raised = render({ hpsRaisePt: 15 });
    expect(
      fallback.columnAdvance - plain.columnAdvance,
      'absent hpsRaise reserves selected-face base ascent + guide descent',
    ).toBeCloseTo(13.5, 5);
    // Each strip keeps its own arrangement and the upright frame centres its
    // box (WORD_VERTICAL_LINE_CENTRED_BOX), so the next column follows the
    // ruby line's head extent: the 15pt raise plus half the guide's vertical
    // single line against half the base's plus the 13.5pt fallback.
    const vertical = (sizePt: number) => Math.round((sizePt + sizePt / 30 * 1.3) * 20) / 20;
    expect(
      raised.columnAdvance - fallback.columnAdvance,
      'the authored 15pt raise and guide replace the ink-touching fallback',
    ).toBeCloseTo((15 + vertical(7.5) / 2) - (vertical(15) / 2 + 13.5), 5);
    expect(zero.columnAdvance, 'zero hpsRaise adds no column reservation')
      .toBeCloseTo(plain.columnAdvance, 5);
    expect(zero.rubyCrossOffset, 'zero hpsRaise draws ruby on the base centerline').toBeCloseTo(0, 5);
    expect(
      raised.rubyCrossOffset,
      'authored hpsRaise remains the exact cross-axis displacement',
    ).toBeCloseTo(15, 5);
    expect(fallback.rubyCrossOffset, 'fallback touches retained base and guide ink')
      .toBeCloseTo(13.5, 5);
  });

  it('mongolianVert without hpsRaise keeps the selected-face ink reservation', () => {
    const columnAdvance = (withRuby: boolean): number => {
      const { ctx, glyphs } = makeMatrixCtx();
      const baseRun: ShapeTextRun = {
        text: '漢', fontSizePt: 15, fontFamily: 'NotInMetrics',
        ...(withRuby ? { ruby: { text: 'かん', fontSizePt: 7.5 } } : {}),
      };
      const rubyBlock: ShapeText = {
        text: '漢', fontSizePt: 15, alignment: 'left',
        runs: [baseRun],
      };
      const nextBlock: ShapeText = {
        text: CJK, fontSizePt: 15, alignment: 'left',
        runs: [{ text: CJK, fontSizePt: 15, fontFamily: 'NotInMetrics' }],
      };
      const shape = richTextbox([baseRun], 'mongolianVert');
      (shape as unknown as { textBlocks: ShapeText[] }).textBlocks = [rubyBlock, nextBlock];
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const base = glyphs.find((g) => g.text.includes('漢'));
      const next = glyphs.find((g) => g.text.includes(CJK));
      expect(base, 'base glyph drawn').toBeDefined();
      expect(next, 'next-column glyph drawn').toBeDefined();
      return next!.devX - base!.devX;
    };

    expect(columnAdvance(true) - columnAdvance(false)).toBeCloseTo(13.5, 5);
  });

  // Autofit (spAutoFit) shares the same line resolver: a ruby-bearing vertical
  // line must widen the fitted cross extent by the same reservation, or the
  // grown box would clip the furigana (sample-53 box (d) class).
  it('eaVert spAutoFit measurement grows by the ruby reservation', () => {
    const measure = (withRuby: boolean): number => {
      const { ctx } = makeMatrixCtx();
      const shape = richTextbox([{
        text: '漢', fontSizePt: 10, fontFamily: 'NotInMetrics',
        ...(withRuby ? { ruby: { text: 'かん', fontSizePt: 5 } } : {}),
      }], 'eaVert');
      shape.textAutofit = 'sp';
      return acquireShapeTextBoxForTest(shape, 0, 0, 200, 200, ctx, 1)
        ?.flowBounds.widthPt ?? 0;
    };
    expect(measure(true) - measure(false), 'fitted extent grows by retained base/guide ink').toBeCloseTo(9, 5);
  });

  // GT (Word PDF): §21.1.2.1.1 names the insets by PHYSICAL bounding-box edge
  // (lIns = left inset, default 91440 EMU = 7.2pt; bIns = bottom, 45720 EMU) —
  // reflecting the column stack for mongolianVert's L→R flow must not hand the
  // physical LEFT edge to bIns.
  it('mongolianVert first column origin honors lIns (physical left), not bIns (§21.1.2.1.1)', () => {
    const firstColX = (lIns: number, bIns: number): number => {
      const { ctx, glyphs } = makeMatrixCtx();
      const shape = richTextbox([{ text: CJK, fontSizePt: 10, fontFamily: 'NotInMetrics' }], 'mongolianVert');
      const s = shape as unknown as {
        textInsetL: number; textInsetT: number; textInsetR: number; textInsetB: number;
      };
      s.textInsetL = lIns;
      s.textInsetT = 3;
      s.textInsetR = 7;
      s.textInsetB = bIns;
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const g = glyphs.find((gl) => gl.text.includes(CJK));
      expect(g, 'glyph drawn').toBeDefined();
      return g!.devX;
    };
    // +12pt of lIns moves the first (leftmost) column +12pt right.
    expect(firstColX(17, 3) - firstColX(5, 3), 'lIns owns the physical-left origin').toBeCloseTo(12, 5);
    // bIns must NOT move the physical-left first column.
    expect(firstColX(7, 20), 'bIns does not own the physical-left origin').toBeCloseTo(firstColX(7, 3), 5);
  });
});

// Compare cached and unavailable OMML geometry with the horizontal host rule.
it.each(['cached', 'no engine', 'conversion', 'rasterization'] as const)('%s preserves horizontal math geometry and diagnostics in both stacked modes', async (failure) => {
  const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
  const error = vi.spyOn(console, 'error').mockImplementation(() => {});
  if (failure === 'rasterization') vi.mocked(rasterizeMathSvg).mockRejectedValue(new Error('rasterization failed'));
  try {
    for (const display of [false, true]) {
      const outcomes = [];
      let horizontalGeometry: { advance: number; image?: ImageCall } | undefined;
      for (const textVert of ['horz', 'wordArtVert', 'wordArtVertRtl']) {
        warn.mockClear(); error.mockClear();
        const { ctx, glyphs, images } = makeMatrixCtx();
        const text = (value: string) => ({ type: 'text', text: value, fontSize: 10, fontFamily: 'NotInMetrics',
          bold: false, italic: false, underline: false, strikethrough: false });
        const paraProps = { alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
          spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [] };
        const shape = { ...richTextbox([], textVert), widthPt: 200, heightPt: 100,
          textBoxContent: [{ type: 'paragraph', ...paraProps, runs: [text('A'),
            { type: 'math', nodes: [{ kind: 'run', text: 'x+y', style: 'italic' }], display, fontSize: 10 }, text('B')] }] };
        const normalized = normalizeInternalDocumentModel({
          section: { pageWidth: 300, pageHeight: 200, marginTop: 0, marginRight: 0, marginBottom: 0,
            marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
          body: [{ type: 'paragraph', ...paraProps, runs: [shape] }],
          headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
          fontFamilyClasses: {},
        } as unknown as import('./types.js').DocxDocumentModel);
        const prepared = failure === 'no engine' ? undefined : await prepareMathResources(normalized.mathOccurrences, {
          loadMathJax: async () => {},
          mathMLToSvg: async () => {
            if (failure === 'conversion') throw new Error('conversion failed');
            return { svg: '<svg/>', widthEm: 3, ascentEm: 1.5, descentEm: .5 };
          },
        });
        const services = createLayoutServices(normalized.document, { measureContext: ctx,
          mathResources: prepared?.records, mathDrawables: prepared?.drawables });
        const layout = layoutDocument(normalized.document, services, { currentDateMs: 0 });
        const paragraph = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph');
        if (!paragraph || paragraph.kind !== 'paragraph') throw new Error('expected body paragraph');
        const registry = createPaintResourceRegistry(normalized.mathOccurrences.map(({ resourceKey }) => ({ kind: 'math', resourceKey })));
        const session = createPaintResourceSession(registry, normalized.mathOccurrences.map(({ resourceKey }) => ({
          kind: 'math', resourceKey, handle: unavailablePaintResourceHandle('optional or failed math'),
        })));
        paintTextBoxLayout(paragraph.textBoxes[0]!, { ctx, scale: 1, dpr: 1, resources:
          failure === 'cached' ? { paint(_key, _kind, bounds, target) {
            target.drawImage({} as CanvasImageSource, bounds.xPt, bounds.yPt, bounds.widthPt, bounds.heightPt);
          } } : createCanvasPaintResourcePainter(session, canonicalCanvasPaintResourceHandlers) });
        const diagnostics = services.math.resolve(normalized.mathOccurrences[0].resourceKey).diagnostics;
        const outcome = { text: glyphs.map((g) => g.text).join(''), images: images.length,
          diagnostics, warnings: [...warn.mock.calls], errors: [...error.mock.calls] };
        expect(outcome).toEqual({ text: 'AB', images: failure === 'cached' ? 1 : 0, diagnostics: failure === 'cached' ? [] : [{ code: 'UNSUPPORTED_FEATURE', severity: 'warning',
          message: failure === 'no engine'
            ? 'The optional math renderer is unavailable; using the deterministic text fallback'
            : 'Math conversion failed; using the deterministic text fallback' }], warnings: [], errors: [] });
        const [a, b] = glyphs;
        if (textVert === 'horz') {
          horizontalGeometry = { advance: b.devX - a.devX, image: images[0] };
          if (failure === 'cached') {
            expect(images[0]).toMatchObject({ w: 30, h: 20 });
            expect(images[0].devX - a.devX).toBeCloseTo(10);
          }
          // A non-square fallback detects confusing horizontal advance with
          // height: three 10 pt ems still reserve their inline extent.
          const inlineAdvance = failure === 'cached' ? 30 : 3 * 10;
          expect(b.devX - a.devX).toBeCloseTo(10 + inlineAdvance);
          expect(b.devY).toBeCloseTo(a.devY);
        } else {
          const inlineAdvance = failure === 'cached' ? 10 + horizontalGeometry!.image!.h
            : horizontalGeometry!.advance;
          expect(b.devY - a.devY).toBeCloseTo(inlineAdvance);
          expect(b.devX).toBeCloseTo(a.devX);
          if (failure === 'cached') {
            expect(images[0]).toMatchObject({ w: horizontalGeometry!.image!.w, h: horizontalGeometry!.image!.h });
            expect(images[0].devY - a.devY).toBeCloseTo(10);
            expect(norm(images[0].angleDeg)).toBeCloseTo(0);
          } else {
            expect(b.devY - a.devY).toBeCloseTo(horizontalGeometry!.advance);
          }
        }
        outcomes.push(outcome);
      }
      expect(outcomes.slice(1)).toEqual([outcomes[0], outcomes[0]]);
    }
  } finally {
    vi.mocked(rasterizeMathSvg).mockResolvedValue({ source: {} as CanvasImageSource, widthPx: 3, heightPx: 2 });
  }
});

describe('public textBlocks frames (WORD_VERTICAL_LINE_CENTRED_BOX)', () => {
  it.each(['vert', 'vert270', 'eaVert', 'mongolianVert'] as const)(
    'gives %s lines the vertical single line', (mode) => {
      const { ctx, glyphs } = makeMatrixCtx();
      const block = (text: string): ShapeText => ({
        text, fontSizePt: 10, alignment: 'left',
        runs: [{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }],
      });
      const shape = richTextbox([{ text: 'A', fontSizePt: 10, fontFamily: 'NotInMetrics' }], mode);
      (shape as unknown as { textBlocks: ShapeText[] }).textBlocks = [block('A'), block('B')];
      acquireAndPaintShapeTextBox(shape, 0, 0, 200, 100, ctx, 1, {});
      const a = glyphs.find((g) => g.text.includes('A'))!;
      const b = glyphs.find((g) => g.text.includes('B'))!;
      // The stub's 10pt box plus one thirtieth of the em, in whole twips.
      expect(Math.abs(b.devX - a.devX)).toBeCloseTo(Math.round((10 + 10 / 30) * 20) / 20, 5);
    },
  );
});

it.each([
  ['wordArtVert', 10, 8],
  ['wordArtVertRtl', 10, 8],
  ['vert', 10.35, 8.175],
] as const)('uses the %s line box in both text-box paths', (mode, advance, baseline) => {
  const { ctx } = makeMatrixCtx();
  const run = (text: string): ShapeTextRun => ({ text, fontSizePt: 10, fontFamily: 'NotInMetrics' });
  const para = (runs: unknown[]) => ({
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs,
  });
  const blocks = ['A', 'B'].map((text): ShapeText => ({
    text, fontSizePt: 10, alignment: 'left', runs: [run(text)],
  }));
  const shape = { ...richTextbox([], mode), textBlocks: blocks, widthPt: 200, heightPt: 100 };
  const completeShape = { ...shape, textBoxContent: blocks.map(({ text }) => para([{
    type: 'text', text, fontSize: 10, fontFamily: 'NotInMetrics',
    bold: false, italic: false, underline: false, strikethrough: false,
  }])) };
  const { document } = normalizeInternalDocumentModel({
    section: { pageWidth: 300, pageHeight: 200, marginTop: 0, marginRight: 0, marginBottom: 0,
      marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
    body: [para([completeShape])],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: {},
  } as unknown as import('./types.js').DocxDocumentModel);
  const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
  const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
  const checkGeometry = (box: TextBoxLayout) => {
    const lines = box.story.blocks.flatMap((block) => block.kind === 'paragraph' ? block.lines : []);
    expect(lines).toHaveLength(2);
    for (const line of lines) {
      expect(line.advancePt).toBeCloseTo(advance, 6);
      expect(line.baselinePt - line.bounds.yPt).toBeCloseTo(baseline, 6);
    }
  };
  checkGeometry(acquireShapeTextBoxForTest(shape, 0, 0, 200, 100, ctx, 1)!);
  checkGeometry(host.textBoxes[0]!);
});

// Issue #2563: the complete txbxContent story path honours bodyPr wrap="none"
// as the compatibility path does, for horizontal and vertical text boxes.
it.each([null, 'vert'] as const)('keeps a %s complete text-box story unwrapped under wrap=none', (mode) => {
  const { ctx } = makeMatrixCtx();
  const text = 'ABCDE FGHIJ KLMNO';
  const para = (runs: unknown[]) => ({
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs,
  });
  const acquireBox = (textWrap: string | null, textAutofit = 'none') => {
    const shape = {
      ...richTextbox([{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }], mode),
      widthPt: 60, heightPt: 60, textWrap, textAutofit,
      textBoxContent: [para([{
        type: 'text', text, fontSize: 10, fontFamily: 'NotInMetrics',
        bold: false, italic: false, underline: false, strikethrough: false,
      }])],
    };
    const { document } = normalizeInternalDocumentModel({
      section: { pageWidth: 300, pageHeight: 200, marginTop: 0, marginRight: 0, marginBottom: 0,
        marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [para([shape])],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
      fontFamilyClasses: {},
    } as unknown as import('./types.js').DocxDocumentModel);
    const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
    const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
    return host.textBoxes[0]!;
  };
  const lineCount = (textWrap: string | null) => acquireBox(textWrap).story.blocks
    .flatMap((block) => block.kind === 'paragraph' ? block.lines : []).length;
  expect(lineCount('square')).toBeGreaterThan(1);
  expect(lineCount('none')).toBe(1);
  // spAutoFit (§21.1.2.1.4) grows the complete story's box along its line too.
  const fitted = acquireBox('none', 'sp').flowBounds;
  expect(mode ? fitted.heightPt : fitted.widthPt).toBeGreaterThan(10 * text.length - 1);
});

// Issue #2563: an inline unwrapped spAutoFit box whose paragraphs break at
// the page column is fitted once: the retained text box, the painted shape
// and the inline advance agree, indented paragraphs included.
it.each([
  [0, 0, 0],
  [30, 0, 0],
  [0, 30, 0],
  [0, 0, 30],
  [30, 0, -30],
] as const)('keeps an inline unwrapped spAutoFit box, its shape and its advance equal (indents %d/%d/%d)', (
  indentLeft, indentRight, indentFirst,
) => {
  const { ctx } = makeMatrixCtx();
  const para = (runs: unknown[], indent: object = {}) => ({
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs, ...indent,
  });
  const texts = ['ABCD EFGHI', 'ABCDE FGHIJ KLMNO']; // 100pt and 170pt
  const indent = { indentLeft, indentRight, indentFirst };
  for (const complete of [false, true]) {
    const shape = {
      ...richTextbox([], null),
      inline: true, widthPt: 60, heightPt: 30, textWrap: 'none', textAutofit: 'sp',
      textBlocks: texts.map((text) => ({
        text, fontSizePt: 10, alignment: 'left', runs: [{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }], ...indent,
      })),
      ...(complete ? { textBoxContent: texts.map((text) => para([{
        type: 'text', text, fontSize: 10, fontFamily: 'NotInMetrics',
        bold: false, italic: false, underline: false, strikethrough: false,
      }], indent)) } : {}),
    };
    const { document } = normalizeInternalDocumentModel({
      // A 120pt page column.
      section: { pageWidth: 120, pageHeight: 400, marginTop: 0, marginRight: 0, marginBottom: 0,
        marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [para([shape])],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
      fontFamilyClasses: {},
    } as unknown as import('./types.js').DocxDocumentModel);
    const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
    const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
    const textBox = host.textBoxes[0]!;
    const drawing = host.drawings.find((node) => node.textBoxIds?.includes(textBox.id))!;
    const placed = host.lines.flatMap((line) => line.placements)
      .find((placement) => placement.kind === 'drawing' && placement.drawingId === drawing.id)!;
    // The 170pt paragraph breaks at the column, so the box takes its width.
    expect(textBox.flowBounds.widthPt).toBeCloseTo(120);
    expect(drawing.flowBounds.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
    expect(drawing.flowBounds.heightPt).toBeCloseTo(textBox.flowBounds.heightPt);
    expect(placed.bounds!.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
    expect(placed.bounds!.heightPt).toBeCloseTo(textBox.flowBounds.heightPt);
  }
});

// Issue #2563: a short numbered paragraph of a complete text-box story fits
// its column without the wrapped layout; a long one asks the line breaker.
it('lays out a fitting numbered paragraph of an unwrapped text box once', () => {
  const { ctx } = makeMatrixCtx();
  const para = (runs: unknown[], extra: object = {}) => ({
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs, ...extra,
  });
  const wrappedLayouts = (text: string) => {
    const shape = {
      ...richTextbox([{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }], null),
      inline: true, widthPt: 300, heightPt: 60, textWrap: 'none', textAutofit: 'none',
      textBoxContent: [para([{
        type: 'text', text, fontSize: 10, fontFamily: 'NotInMetrics',
        bold: false, italic: false, underline: false, strikethrough: false,
      }], { indentLeft: 30, indentFirst: -30,
        numbering: { numId: 1, level: 0, format: 'bullet', text: '*', indentLeft: 30, tab: 30, suff: 'tab' } })],
    };
    const { document } = normalizeInternalDocumentModel({
      section: { pageWidth: 120, pageHeight: 400, marginTop: 0, marginRight: 0, marginBottom: 0,
        marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [para([shape])],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
      fontFamilyClasses: {},
    } as unknown as import('./types.js').DocxDocumentModel);
    const before = noWrapMaximumWork.wrappedLayouts;
    const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
    const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
    const lineCount = host.textBoxes[0]!.story.blocks
      .flatMap((block) => block.kind === 'paragraph' ? block.lines : []).length;
    return { wrapped: noWrapMaximumWork.wrappedLayouts - before, lineCount };
  };
  expect(wrappedLayouts('AB')).toEqual({ wrapped: 0, lineCount: 1 });
  const long = wrappedLayouts('ABCD EFGHI');
  expect(long.wrapped).toBeGreaterThan(0);
  expect(long.lineCount).toBe(2);
});

// Issue #2563: fitting a fitted box changes nothing. A negative indent leaves
// a line past the box's fixed start edge, which growing the box does not
// cure, so it asks for no growth; a centred or end-aligned line does move
// with the growing band.
it.each([
  ['left', -10, 0, 'AB', 20],
  ['left', -10, 0, 'ABCDEFGHIJ', 90], // -10..90: the end passes the 60pt band by 30pt
  ['center', 0, 0, 'ABCDEFGHIJ', 100],
  ['right', 0, 0, 'ABCDEFGHIJ', 100],
  ['right', 0, -10, 'AB', 20],
  ['center', -10, 0, 'ABCDEFGHIJ', 110], // centred 5pt left of the band's centre
] as const)('fits an inline unwrapped spAutoFit box once (%s, indents %d/%d, %s)', (
  alignment, indentLeft, indentRight, text, widthPt,
) => {
  const { ctx } = makeMatrixCtx();
  const para = (runs: unknown[], extra: object = {}) => ({
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs, ...extra,
  });
  const indent = { alignment, indentLeft, indentRight };
  for (const complete of [false, true]) {
    const fit = (boxWidthPt: number) => {
      const shape = {
        ...richTextbox([], null),
        inline: true, widthPt: boxWidthPt, heightPt: 30, textWrap: 'none', textAutofit: 'sp',
        textBlocks: [{ text, fontSizePt: 10, runs: [{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }], ...indent }],
        ...(complete ? { textBoxContent: [para([{
          type: 'text', text, fontSize: 10, fontFamily: 'NotInMetrics',
          bold: false, italic: false, underline: false, strikethrough: false,
        }], indent)] } : {}),
      };
      const { document } = normalizeInternalDocumentModel({
        section: { pageWidth: 120, pageHeight: 400, marginTop: 0, marginRight: 0, marginBottom: 0,
          marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
        body: [para([shape])],
        headers: { default: null, first: null, even: null },
        footers: { default: null, first: null, even: null },
        fontFamilyClasses: {},
      } as unknown as import('./types.js').DocxDocumentModel);
      const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
      const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
      const textBox = host.textBoxes[0]!;
      const drawing = host.drawings.find((node) => node.textBoxIds?.includes(textBox.id))!;
      const placed = host.lines.flatMap((line) => line.placements)
        .find((placement) => placement.kind === 'drawing' && placement.drawingId === drawing.id)!;
      expect(drawing.flowBounds.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
      expect(placed.bounds!.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
      return textBox.flowBounds.widthPt;
    };
    expect(fit(60)).toBeCloseTo(widthPt);
    // Fitting the fitted box again leaves it as it is.
    expect(fit(widthPt)).toBeCloseTo(widthPt);
  }
});

// Issue #2563: the painted shape and the inline advance of a fitted inline
// box are the extent of the box laid out for the fit, so they agree with the
// retained text box whatever the fit measured; a tab whose width changes with
// the band (here in a right-to-left paragraph) is one such case.
it.each([false, true].flatMap((bidi) => ['left', 'center', 'right', 'decimal'].map((tab) => [bidi, tab] as const)))(
  'keeps a fitted inline box, its shape and its advance equal with a tab (bidi %s, %s stop)', (bidi, tab) => {
    const { ctx } = makeMatrixCtx();
    const para = (runs: unknown[], extra: object = {}) => ({
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs, ...extra,
    });
    const text = 'A\tAB';
    const settings = { bidi, tabStops: [{ pos: 59, alignment: tab, leader: 'none' }] };
    for (const complete of [false, true]) {
      const fit = (boxWidthPt: number, boxHeightPt: number) => {
        const shape = {
          ...richTextbox([], null),
          inline: true, widthPt: boxWidthPt, heightPt: boxHeightPt, textWrap: 'none', textAutofit: 'sp',
          textInsetL: 8, textInsetR: 15,
          textBlocks: [{ text, fontSizePt: 10, alignment: 'left',
            runs: [{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }], ...settings }],
          ...(complete ? { textBoxContent: [para([{
            type: 'text', text, fontSize: 10, fontFamily: 'NotInMetrics',
            bold: false, italic: false, underline: false, strikethrough: false,
          }], settings)] } : {}),
        };
        const { document } = normalizeInternalDocumentModel({
          section: { pageWidth: 120, pageHeight: 400, marginTop: 0, marginRight: 0, marginBottom: 0,
            marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
          body: [para([shape])],
          headers: { default: null, first: null, even: null },
          footers: { default: null, first: null, even: null },
          fontFamilyClasses: {},
        } as unknown as import('./types.js').DocxDocumentModel);
        const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
        const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
        const textBox = host.textBoxes[0]!;
        const drawing = host.drawings.find((node) => node.textBoxIds?.includes(textBox.id))!;
        const placed = host.lines.flatMap((line) => line.placements)
          .find((placement) => placement.kind === 'drawing' && placement.drawingId === drawing.id)!;
        expect(drawing.flowBounds.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
        expect(drawing.flowBounds.heightPt).toBeCloseTo(textBox.flowBounds.heightPt);
        expect(placed.bounds!.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
        expect(placed.bounds!.heightPt).toBeCloseTo(textBox.flowBounds.heightPt);
        return textBox.flowBounds;
      };
      const fitted = fit(60, 30);
      expect(fitted.widthPt).toBeLessThanOrEqual(120 + 1e-6);
      // Fitting the fitted box again leaves it as it is.
      const again = fit(fitted.widthPt, fitted.heightPt);
      expect(again.widthPt).toBeCloseTo(fitted.widthPt);
      expect(again.heightPt).toBeCloseTo(fitted.heightPt);
    }
  },
);

// Issue #2563: tabs make a line's width change with the band, so the fit only
// settles on an extent whose layout holds its lines and that fitting again
// returns; failing that it settles on the container's extent. With
// horzOverflow="clip" no text of the fitted box is cut.
it.each([
  [true, 'left', 'A\tA\tAB', [53, 65], 'center', 40],
  [true, 'left', 'A\tA\tAB', [53, 65], 'right', 40],
  [true, 'right', 'A\tA\tAB', [53, 65], 'decimal', 40],
  [false, 'left', 'A\tA\tAB', [53, 65], 'center', 40],
  [false, 'center', 'A\tA\tAB', [30, 90], 'right', 60],
  [true, 'center', 'A\tAB', [59], 'center', 60],
  // Set in the container's band the centre tab is held back and the line
  // fits unbroken; that layout is the one kept.
  [false, 'left', 'A\tA\tAB CD', [30, 90], 'center', 40],
  [false, 'left', 'A\tA\tAB CD', [30, 90], 'right', 60],
  // The line widens with the band: no extent holds it on one line, and the
  // box settles on the container's extent, where the paragraph breaks.
  [true, 'left', 'AB\tA\tA\tB', [30, 90], 'left', 80],
  [true, 'right', 'AB\tA\tA\tB', [45, 110], 'decimal', 40],
] as const)('settles a clipped inline spAutoFit box with tabs on an extent that holds its lines (bidi %s, %s, %j at %j %s)', (
  bidi, alignment, text, stops, tab, boxWidthPt,
) => {
  const { ctx } = makeMatrixCtx();
  const para = (runs: unknown[], extra: object = {}) => ({
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs, ...extra,
  });
  const settings = { bidi, alignment, tabStops: stops.map((pos) => ({ pos, alignment: tab, leader: 'none' })) };
  for (const complete of [false, true]) {
    const fit = (widthPt: number, heightPt: number) => {
      const shape = {
        ...richTextbox([], null),
        inline: true, widthPt, heightPt, textWrap: 'none', textAutofit: 'sp',
        textHorzOverflow: 'clip', textInsetL: 8, textInsetR: 15,
        textBlocks: [{ text, fontSizePt: 10, runs: [{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }], ...settings }],
        ...(complete ? { textBoxContent: [para([{
          type: 'text', text, fontSize: 10, fontFamily: 'NotInMetrics',
          bold: false, italic: false, underline: false, strikethrough: false,
        }], settings)] } : {}),
      };
      const { document } = normalizeInternalDocumentModel({
        section: { pageWidth: 120, pageHeight: 400, marginTop: 0, marginRight: 0, marginBottom: 0,
          marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
        body: [para([shape])],
        headers: { default: null, first: null, even: null },
        footers: { default: null, first: null, even: null },
        fontFamilyClasses: {},
      } as unknown as import('./types.js').DocxDocumentModel);
      const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
      const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
      const textBox = host.textBoxes[0]!;
      const drawing = host.drawings.find((node) => node.textBoxIds?.includes(textBox.id))!;
      const placed = host.lines.flatMap((line) => line.placements)
        .find((placement) => placement.kind === 'drawing' && placement.drawingId === drawing.id)!;
      expect(drawing.flowBounds.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
      expect(drawing.flowBounds.heightPt).toBeCloseTo(textBox.flowBounds.heightPt);
      expect(placed.bounds!.widthPt).toBeCloseTo(textBox.flowBounds.widthPt);
      expect(placed.bounds!.heightPt).toBeCloseTo(textBox.flowBounds.heightPt);
      return textBox;
    };
    const fitted = fit(boxWidthPt, 30);
    expect(fitted.flowBounds.widthPt).toBeLessThanOrEqual(120 + 1e-6);
    // Every line lies inside the horizontal clip.
    const clip = fitted.clipBounds!;
    const lineBoxes = fitted.story.blocks.flatMap((block) => block.kind === 'paragraph' ? block.lines : []);
    expect(lineBoxes.length).toBeGreaterThan(0);
    for (const line of lineBoxes) {
      expect(line.bounds.xPt).toBeGreaterThanOrEqual(clip.xPt - 1e-3);
      expect(line.bounds.xPt + line.bounds.widthPt).toBeLessThanOrEqual(clip.xPt + clip.widthPt + 1e-3);
    }
    // Fitting the fitted box again leaves it as it is.
    const again = fit(fitted.flowBounds.widthPt, fitted.flowBounds.heightPt);
    expect(again.flowBounds.widthPt).toBeCloseTo(fitted.flowBounds.widthPt);
    expect(again.flowBounds.heightPt).toBeCloseTo(fitted.flowBounds.heightPt);
  }
});

// Issue #2563: §21.1.2.1.4 spAutoFit — an inline (wp:inline) drawing whose
// unwrapped text box grows takes the fitted extent before its line is laid
// out, so the line, the painted shape and the text box agree.
it('fits an inline unwrapped spAutoFit drawing before its line is placed', () => {
  const { ctx } = makeMatrixCtx();
  const text = 'ABCDEFGHIJKLMNOPQ'; // 170pt in the 10px recording font
  const para = (runs: unknown[]) => ({
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs,
  });
  const shape = {
    ...richTextbox([{ text, fontSizePt: 10, fontFamily: 'NotInMetrics' }]),
    inline: true, widthPt: 60, heightPt: 30, textWrap: 'none', textAutofit: 'sp',
  };
  const { document } = normalizeInternalDocumentModel({
    section: { pageWidth: 300, pageHeight: 200, marginTop: 0, marginRight: 0, marginBottom: 0,
      marginLeft: 0, headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
    body: [para([shape, {
      type: 'text', text: 'Z', fontSize: 10, fontFamily: 'NotInMetrics',
      bold: false, italic: false, underline: false, strikethrough: false,
    }])],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: {},
  } as unknown as import('./types.js').DocxDocumentModel);
  const layout = layoutDocument(document, createLayoutServices(document, { measureContext: ctx }), { currentDateMs: 0 });
  const host = layout.pages[0].layers.body.find((node) => node.kind === 'paragraph')!;
  const textBox = host.textBoxes[0]!;
  expect(textBox.flowBounds.widthPt).toBeCloseTo(170);
  const drawing = host.drawings.find((node) => node.textBoxIds?.includes(textBox.id))!;
  expect(drawing.flowBounds.widthPt).toBeCloseTo(170);
  const placements = host.lines.flatMap((line) => line.placements);
  const placed = placements.find((placement) => placement.kind === 'drawing' && placement.drawingId === drawing.id)!;
  expect(placed.bounds!.widthPt).toBeCloseTo(170);
  const after = placements.find((placement) => placement.kind === 'text' && placement.text === 'Z')!;
  expect(after.bounds!.xPt).toBeGreaterThanOrEqual(170 - 1e-6);
});
