import { describe, it, expect } from 'vitest';
import { renderTextBody } from './renderer.js';
import { drawEaVertRun, drawEaVertRunWithCapability } from '@silurus/ooxml-core';
import type { TextBody, Paragraph } from './types';
import type { InternalTextRunInfo, TextRunCallback } from './render/context.js';
import type { TextRunData } from '@silurus/ooxml-core';

// ECMA-376 §20.1.10.83 ST_TextVerticalType `eaVert` ("East Asian Vertical"):
// "some fonts are displayed as if rotated by 90 degrees while some fonts (mostly
// East Asian) are displayed vertical." The renderer rotates the whole text body
// +90° and lays it out horizontally in the rotated frame — so a plain fillText
// paints each glyph lying on its side (rotated with the page). Before this fix
// EVERY glyph, including CJK ideographs/kana (UAX#50 vo=U), was left sideways —
// the issue #790 defect. The fix drives each glyph through the core UAX#50
// classifier (`verticalOrientation` + the two vertical-form substitution maps):
//   • vo=U / vo=Tu  → UPRIGHT: counter-rotate −90° about the cell centre so the
//     glyph stands up (net rotation 0), substituting the U+FE1x vertical form for
//     the corner-hanging comma / full stop.
//   • vo=Tr with a U+FE3x vertical form (（）「」…) → SUBSTITUTE that form, drawn
//     UPRIGHT (UAX#50 §5 Tr = "substitute a vertical glyph, rotate only as
//     fallback").
//   • vo=Tr with NO vertical form (ー U+30FC, quotes) → ROTATE with the page
//     (net rotation +90°, the fallback).
//   • vo=R (Latin / digits) → stay SIDEWAYS (net rotation +90°), the conventional
//     "縦中横 not applied" appearance.
// `vert` / `vert270` are unchanged (all glyphs rotate — that IS their spec
// meaning), and the horizontal path is byte-identical (all of this is gated on
// the eaVert flow).

const FONT_PX = 20;
const SCALE = 1 / 12700; // emuToPx(emu, SCALE) = emu·SCALE; PT_TO_EMU=12700 ⇒ 1pt → 1px

// Representative glyphs, one per UAX#50 class (verified against the core table).
const U_CJK = '国'; // vo=U  → upright
const U_KANA = 'あ'; // vo=U  → upright
const R_LATIN = 'A'; // vo=R  → sideways
const TR_BRACKET = '（'; // vo=Tr → substitute U+FE35 ︵, upright
const TR_BRACKET_FE = String.fromCodePoint(0xfe35); // ︵
const TU_COMMA = '、'; // vo=Tu → substitute U+FE11, upright
const TU_COMMA_FE = String.fromCodePoint(0xfe11);
const TR_ROTATE = 'ー'; // vo=Tr, no vertical form → rotate 90°
// vo=Tr white lenticular brackets with a U+FE1x form present in the substitute
// fonts (issue #969) — still substituted upright. The fullwidth colon ： /
// semicolon ； (FE13/FE14) were dropped from the substitute map (absent in most
// render fonts) and take a geometric fallback instead — see their own tests below.
const TR_VFORMS: Array<[string, string]> = [
  ['〖', String.fromCodePoint(0xfe17)], // left white lenticular → ︗
  ['〗', String.fromCodePoint(0xfe18)], // right white lenticular → ︘
];

interface DrawCall {
  text: string;
  x: number;
  y: number;
  /** Net canvas rotation in effect at draw time, normalised to (−π, π]. */
  rot: number;
  /** Accumulated translate-x in effect at draw time — the along-column cell
   *  centre for an upright glyph (translate(cx, …) precedes its fillText). */
  tx: number;
  /** Net scale-y in effect at draw time. −1 for a reflected Tr long-stroke mark
   *  (ー 〜 ～ → `scale(1, -1)`); +1 otherwise. */
  sy: number;
  feature: string;
}

interface TransformMatrix {
  a: number;
  b: number;
  c: number;
  d: number;
  e: number;
  f: number;
}

/** Normalise an angle to (−π, π] so 0 (upright) and π/2 (sideways) compare cleanly. */
function norm(a: number): number {
  return Math.atan2(Math.sin(a), Math.cos(a));
}

/** Recording 2D context that tracks the accumulated rotation through a
 *  save/restore stack, so each fillText records the NET rotation the glyph is
 *  painted under — 0 ≈ upright, +π/2 ≈ sideways/rotated. */
function mockCtx(shearSlope?: number): {
  ctx: CanvasRenderingContext2D;
  calls: DrawCall[];
  transforms: TransformMatrix[];
} {
  let font = `${FONT_PX}px serif`;
  let fillStyle = '';
  let letterSpacing = '0px';
  let direction: CanvasDirection = 'ltr';
  let textAlign: CanvasTextAlign = 'left';
  let textBaseline: CanvasTextBaseline = 'alphabetic';
  let rotation = 0;
  let tx = 0;
  let sy = 1;
  const stack: { rotation: number; tx: number; sy: number }[] = [];
  const px = (): number => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? String(FONT_PX));
  const calls: DrawCall[] = [];
  const transforms: TransformMatrix[] = [];
  const style = { fontFeatureSettings: 'normal' };
  class ScratchCanvas {
    width: number;
    height: number;
    style = style;
    constructor(width: number, height: number) { this.width = width; this.height = height; }
    getContext() {
      const canvas = this;
      return {
        canvas, font: '', fillStyle: '#000', textAlign: 'center', textBaseline: 'middle',
        clearRect() {}, fillText() {},
        getImageData() {
          const data = new Uint8ClampedArray(canvas.width * canvas.height * 4);
          for (let x = 128; x <= 384; x += 1) {
            const y = Math.round(256 + (shearSlope ?? 0) * (x - 256));
            data[(y * canvas.width + x) * 4 + 3] = 255;
          }
          return { data };
        },
      };
    }
  }
  const metricsFor = (s: string): TextMetrics => {
    const p = px();
    // Full-width EA glyphs advance one em; ASCII ~half em.
    let w = 0;
    for (const ch of s) w += (ch.codePointAt(0) ?? 0) < 0x80 ? p * 0.5 : p;
    return {
      width: w,
      actualBoundingBoxAscent: p * 0.8,
      actualBoundingBoxDescent: p * 0.2,
      fontBoundingBoxAscent: p * 0.8,
      fontBoundingBoxDescent: p * 0.2,
    } as TextMetrics;
  };
  const ctx = {
    canvas: shearSlope === undefined ? { style } : new ScratchCanvas(1, 1),
    get font() { return font; }, set font(v: string) { font = v; },
    get fillStyle() { return fillStyle; }, set fillStyle(v: string) { fillStyle = v; },
    get letterSpacing() { return letterSpacing; }, set letterSpacing(v: string) { letterSpacing = v; },
    get direction() { return direction; }, set direction(v: CanvasDirection) { direction = v; },
    get textAlign() { return textAlign; }, set textAlign(v: CanvasTextAlign) { textAlign = v; },
    get textBaseline() { return textBaseline; }, set textBaseline(v: CanvasTextBaseline) { textBaseline = v; },
    measureText: (s: string) => metricsFor(s),
    fillText: (t: string, x: number, y: number) => calls.push({ text: t, x, y, rot: rotation, tx, sy, feature: style.fontFeatureSettings }),
    strokeText: (t: string, x: number, y: number) => calls.push({ text: t, x, y, rot: rotation, tx, sy, feature: style.fontFeatureSettings }),
    save: () => { stack.push({ rotation, tx, sy }); },
    restore: () => { const s = stack.pop(); if (s) { rotation = s.rotation; tx = s.tx; sy = s.sy; } },
    translate: (x: number) => { tx += x; },
    rotate: (a: number) => { rotation += a; },
    scale: (_sx: number, syArg: number) => { sy *= syArg; },
    transform: (a: number, b: number, c: number, d: number, e: number, f: number) => {
      transforms.push({ a, b, c, d, e, f });
      sy *= d;
    },
    beginPath: () => {}, moveTo: () => {}, lineTo: () => {}, stroke: () => {},
    clip: () => {}, rect: () => {}, fillRect: () => {}, drawImage: () => {},
    setLineDash: () => {}, closePath: () => {}, arc: () => {},
    strokeStyle: '#000', lineWidth: 1, lineJoin: 'miter' as CanvasLineJoin,
  };
  return { ctx: ctx as unknown as CanvasRenderingContext2D, calls, transforms };
}

function run(text: string): TextRunData {
  return {
    type: 'text', text, bold: null, italic: null, underline: false,
    strikethrough: false, fontSize: 20, color: '000000', fontFamily: 'Serif',
  } as TextRunData;
}

function eaVertBody(text: string, alignment: Paragraph['alignment'] = 'l'): TextBody {
  const para: Paragraph = {
    alignment, marL: 0, marR: 0, indent: 0,
    spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
    bullet: { type: 'none' }, defFontSize: null, defColor: null, defBold: null, defItalic: null,
    defFontFamily: null, tabStops: [], eaLnBrk: true, runs: [run(text)],
  } as Paragraph;
  return {
    verticalAnchor: 't', paragraphs: [para], defaultFontSize: 20,
    defaultBold: null, defaultItalic: null,
    lIns: 0, rIns: 0, tIns: 0, bIns: 0,
    wrap: 'none', vert: 'eaVert', autoFit: 'none',
  };
}

function renderEaVert(text: string, alignment: Paragraph['alignment'] = 'l', boxH = 400): DrawCall[] {
  const { ctx, calls } = mockCtx();
  // In eaVert the column length is the box HEIGHT; a tall box lets a `dist` line
  // stretch. bw is the cross-axis (column thickness).
  renderTextBody(ctx, eaVertBody(text, alignment), 0, 0, 200, boxH, SCALE);
  return calls;
}

const UPRIGHT = 0;
const SIDEWAYS = Math.PI / 2;

describe('pptx eaVert — UAX#50 per-glyph orientation (§20.1.10.83, issue #790)', () => {
  it('draws vo=U CJK ideographs UPRIGHT (net rotation 0), not sideways', () => {
    const calls = renderEaVert(U_CJK);
    const cjk = calls.filter((c) => c.text === U_CJK);
    expect(cjk.length, 'the ideograph is painted as its own glyph').toBe(1);
    expect(norm(cjk[0].rot), 'CJK stands upright (net rotation ≈ 0)').toBeCloseTo(UPRIGHT, 5);
  });

  it('draws vo=U kana UPRIGHT (net rotation 0)', () => {
    const calls = renderEaVert(U_KANA);
    const kana = calls.filter((c) => c.text === U_KANA);
    expect(kana.length).toBe(1);
    expect(norm(kana[0].rot)).toBeCloseTo(UPRIGHT, 5);
  });

  it('leaves vo=R Latin SIDEWAYS (net rotation +90°)', () => {
    const calls = renderEaVert(R_LATIN);
    const latin = calls.filter((c) => c.text === R_LATIN);
    expect(latin.length).toBe(1);
    expect(norm(latin[0].rot), 'Latin rotates with the page (sideways)').toBeCloseTo(SIDEWAYS, 5);
  });

  it('SUBSTITUTES a vo=Tr fullwidth bracket with its vertical form, drawn upright', () => {
    const calls = renderEaVert(TR_BRACKET);
    // No un-substituted fullwidth bracket is painted.
    expect(calls.some((c) => c.text === TR_BRACKET), 'original （ is not painted').toBe(false);
    const fe = calls.filter((c) => c.text === TR_BRACKET_FE);
    expect(fe.length, 'the U+FE35 vertical form ︵ is painted').toBe(1);
    expect(norm(fe[0].rot), 'substituted bracket is upright').toBeCloseTo(UPRIGHT, 5);
  });

  it('SUBSTITUTES a vo=Tu comma with its U+FE11 vertical form, drawn upright', () => {
    const calls = renderEaVert(TU_COMMA);
    expect(calls.some((c) => c.text === TU_COMMA), 'original 、 is not painted').toBe(false);
    const fe = calls.filter((c) => c.text === TU_COMMA_FE);
    expect(fe.length, 'the U+FE11 vertical form is painted').toBe(1);
    expect(norm(fe[0].rot)).toBeCloseTo(UPRIGHT, 5);
  });

  it.each(TR_VFORMS)(
    'SUBSTITUTES the vo=Tr white lenticular %s with its U+FE1x vertical form, drawn upright (issue #969)',
    (orig, fe) => {
      const calls = renderEaVert(orig);
      expect(calls.some((c) => c.text === orig), `original ${orig} is not painted`).toBe(false);
      const sub = calls.filter((c) => c.text === fe);
      expect(sub.length, `the vertical form ${fe} is painted`).toBe(1);
      expect(norm(sub[0].rot), 'substituted form is upright').toBeCloseTo(UPRIGHT, 5);
    },
  );

  it('ROTATES the vo=Tr colon ： (geometric fallback → FE13 side-by-side dots) (issue #969)', () => {
    // FE13 is absent from most render fonts, so the colon is NOT substituted; it
    // rotates with the page like ー — a 90° rotation turns the base ：'s two
    // vertically-stacked dots into FE13's side-by-side dots (Word-verified).
    const calls = renderEaVert('：');
    const mark = calls.filter((c) => c.text === '：');
    expect(mark.length, '： is painted as its own glyph (not substituted)').toBe(1);
    expect(norm(mark[0].rot), '： rotates 90° (the Tr fallback)').toBeCloseTo(SIDEWAYS, 5);
  });

  it('draws the vo=Tr semicolon ； UPRIGHT (geometric fallback → FE14 dot-over-comma) (issue #969)', () => {
    // FE14 is an upright dot-over-comma, NOT a rotation, so the semicolon's fallback
    // is UPRIGHT (Word/JIS-verified) rather than the generic Tr rotate.
    const calls = renderEaVert('；');
    const mark = calls.filter((c) => c.text === '；');
    expect(mark.length, '； is painted as its own glyph (not substituted)').toBe(1);
    expect(norm(mark[0].rot), '； stays upright (the FE14 fallback)').toBeCloseTo(UPRIGHT, 5);
  });

  it.each(['ー', '〜', '～'])(
    'plain-rotates the unreachable vo=Tr long-stroke mark %s',
    (mk) => {
      const mark = renderEaVert(mk).filter((c) => c.text === mk);
      expect(mark.length, `${mk} is painted as its own glyph`).toBe(1);
      expect(norm(mark[0].rot), `${mk} rotates 90° (the Tr fallback)`).toBeCloseTo(SIDEWAYS, 5);
      expect(mark[0].sy, `${mk} is not reflected`).toBe(1);
    },
  );

  it('does NOT reflect the vo=Tr colon ： (rotation matches its designed vertical form)', () => {
    // The colon's FE13 side-by-side dots fall out of the plain rotation (symmetric
    // under the mirror), so it must NOT get the scale(1,-1) reflection.
    const mark = renderEaVert('：').filter((c) => c.text === '：');
    expect(mark.length).toBe(1);
    expect(mark[0].sy, '： is not reflected (scale-y = +1)').toBe(1);
  });

  it('orients a mixed column: CJK upright, Latin sideways, bracket substituted, comma substituted, ー rotated', () => {
    const calls = renderEaVert(`${U_CJK}${R_LATIN}${TR_BRACKET}${TU_COMMA}${TR_ROTATE}`);
    const at = (t: string) => calls.find((c) => c.text === t);
    expect(norm(at(U_CJK)!.rot)).toBeCloseTo(UPRIGHT, 5);
    expect(norm(at(R_LATIN)!.rot)).toBeCloseTo(SIDEWAYS, 5);
    expect(at(TR_BRACKET_FE), 'bracket substituted').toBeTruthy();
    expect(norm(at(TR_BRACKET_FE)!.rot)).toBeCloseTo(UPRIGHT, 5);
    expect(at(TU_COMMA_FE), 'comma substituted').toBeTruthy();
    expect(norm(at(TU_COMMA_FE)!.rot)).toBeCloseTo(UPRIGHT, 5);
    expect(norm(at(TR_ROTATE)!.rot)).toBeCloseTo(SIDEWAYS, 5);
    expect(at(TR_ROTATE)!.sy, 'ー is not reflected in the mixed column').toBe(1);
  });
});

// Justified / distributed vertical columns: `dist` (and `just` on a non-last
// pure-CJK line) opens a uniform pitch between glyphs to fill the column length.
// The eaVert draw must apply that pitch so the column SPREADS instead of bunching
// at the top (issue #790 codex review, finding 2 — the fully-distributed case).
describe('pptx eaVert — distributed columns spread the glyph pitch', () => {
  it('draws a `dist` pure-CJK column with a wider cell pitch than a left-aligned one', () => {
    const TEXT = 'あいうえお';
    const leftCol = renderEaVert(TEXT, 'l', 400).filter((c) => norm(c.rot) === 0 && [...TEXT].includes(c.text));
    const distCol = renderEaVert(TEXT, 'dist', 400).filter((c) => norm(c.rot) === 0 && [...TEXT].includes(c.text));
    expect(leftCol.length, 'all CJK glyphs upright').toBe(5);
    expect(distCol.length).toBe(5);
    const pitch = (col: DrawCall[]) => col[1].tx - col[0].tx; // along-column cell-centre step
    // Left-aligned: natural pitch ≈ one em (FONT_PX). Distributed: stretched to
    // fill the 400px column, so the pitch is materially larger.
    expect(pitch(leftCol)).toBeCloseTo(FONT_PX, 2);
    expect(pitch(distCol), 'distributed pitch fills the column').toBeGreaterThan(FONT_PX * 1.5);
  });
});

// Focused unit test of the draw helper in isolation (no page rotation installed,
// so the helper's OWN counter-rotation is what stands the glyph up). Here an
// upright glyph nets −90° (the helper's counter-rotation) and a sideways glyph
// nets 0 (the helper leaves it as the page would have drawn it).
describe('drawEaVertRun — per-glyph orientation helper', () => {
  function runHelper(text: string): DrawCall[] {
    const { ctx, calls } = mockCtx();
    drawEaVertRun(ctx, text, 0, 100, FONT_PX, 0, 'fill');
    return calls;
  }
  it('uses vert only for long marks and keeps other glyphs on manual paths', () => {
    const { ctx, calls } = mockCtx();
    drawEaVertRunWithCapability(
      ctx,
      'ー〜～、。：；「」“”A',
      0,
      100,
      FONT_PX,
      0,
      'fill',
      () => true,
    );
    expect(calls.map((call) => call.text)).toEqual([
      'ー', '〜', '～', '︑', '︒', '：', '；', '﹁', '﹂', '“', '”', 'A',
    ]);
    expect(calls.map((call) => call.feature)).toEqual([
      '"vert" 1', '"vert" 1', '"vert" 1',
      'normal', 'normal', 'normal', 'normal', 'normal', 'normal', 'normal', 'normal', 'normal',
    ]);
    expect(calls.slice(0, 5).every((call) => norm(call.rot) === -Math.PI / 2)).toBe(true);
    expect(norm(calls[5].rot)).toBe(0);
    expect(calls.slice(6, 9).every((call) => norm(call.rot) === -Math.PI / 2)).toBe(true);
    expect(calls.slice(9).every((call) => norm(call.rot) === 0)).toBe(true);
    expect(calls.every((call) => call.sy === 1)).toBe(true);
  });
  it('keeps a glyph without vert coverage on the plain geometric fallback', () => {
    const { ctx, calls } = mockCtx();
    drawEaVertRunWithCapability(
      ctx,
      'ー〜',
      0,
      100,
      FONT_PX,
      0,
      'fill',
      (cp) => cp === 0x30fc,
    );
    expect(calls.map((call) => call.feature)).toEqual(['"vert" 1', 'normal']);
    expect(calls.map((call) => call.sy)).toEqual([1, 1]);
  });
  it('does not install a fallback mirror or shear matrix', () => {
    const { ctx, transforms } = mockCtx(0.125);
    drawEaVertRun(ctx, 'ー', 0, 100, FONT_PX, 0, 'fill');
    expect(transforms).toEqual([]);
  });
  it('counter-rotates vo=U glyphs by −90° (upright in the +90° page frame)', () => {
    const calls = runHelper(U_CJK);
    expect(norm(calls[0].rot)).toBeCloseTo(-Math.PI / 2, 5);
    expect(calls[0].text).toBe(U_CJK);
  });
  it('does not counter-rotate vo=R Latin (stays with the page)', () => {
    const calls = runHelper(R_LATIN);
    expect(norm(calls[0].rot)).toBeCloseTo(0, 5);
    expect(calls[0].text).toBe(R_LATIN);
  });
  it('substitutes vo=Tr brackets and vo=Tu commas, counter-rotated upright', () => {
    expect(runHelper(TR_BRACKET)[0].text).toBe(TR_BRACKET_FE);
    expect(norm(runHelper(TR_BRACKET)[0].rot)).toBeCloseTo(-Math.PI / 2, 5);
    expect(runHelper(TU_COMMA)[0].text).toBe(TU_COMMA_FE);
    expect(norm(runHelper(TU_COMMA)[0].rot)).toBeCloseTo(-Math.PI / 2, 5);
  });
  it('leaves vo=Tr ー plain-rotated with the page (no local transform or substitution)', () => {
    const calls = runHelper(TR_ROTATE);
    expect(calls[0].text).toBe(TR_ROTATE);
    expect(norm(calls[0].rot)).toBeCloseTo(0, 5);
    expect(calls[0].sy, 'ー is not reflected').toBe(1);
  });
  it('advances each cell by measure + letterSpacingPx (the justification pitch)', () => {
    const { ctx: c0, calls: k0 } = mockCtx();
    drawEaVertRun(c0, '国国', 0, 100, FONT_PX, 0, 'fill');
    const { ctx: c1, calls: k1 } = mockCtx();
    drawEaVertRun(c1, '国国', 0, 100, FONT_PX, 8, 'fill');
    // Cell-centre step = advance = measure(国)=FONT_PX plus the per-glyph pitch.
    expect(k0[1].tx - k0[0].tx).toBeCloseTo(FONT_PX, 5);
    expect(k1[1].tx - k1[0].tx).toBeCloseTo(FONT_PX + 8, 5);
  });
});

// ECMA-376 §20.1.10.83 `mongolianVert`: eaVert's glyph orientation with the
// lines advancing left to right (tests/corpus pptx-021 slide 7, V3 against V6
// in the PowerPoint PDFs). In the +90° frame each line box is eaVert's,
// reflected across the inset rectangle.
describe('pptx vertical text — insets stay on the sides of the shape', () => {
  // §21.1.2.1.1 lIns/tIns/rIns/bIns: 1, 2, 4 and 8 px on a 100 × 200 px box.
  const first = (vert: string) => {
    const runs: { x: number; y: number }[] = [];
    renderTextBody(mockCtx().ctx, { ...eaVertBody('AB'), vert, verticalAnchor: 't',
      lIns: 12700, tIns: 2 * 12700, rIns: 4 * 12700, bIns: 8 * 12700 }, 0, 0, 100, 200, SCALE, null, 0, false, false,
    '#000000', undefined, undefined, (r) => runs.push({ x: r.inShapeX, y: r.inShapeY }));
    // From the text-layer frame back to the turned frame (its own origin).
    return { along: runs[0].x + 200 / 2 - 100 / 2, across: runs[0].y - 200 / 2 + 100 / 2 };
  };

  it.each([
    ['vert', 2, 4],
    ['eaVert', 2, 4],
    ['vert270', 8, 1],
  ])('%s: the line starts at inset %i and the first line at inset %i', (vert, along, across) => {
    const run = first(vert);
    expect(run.along).toBeCloseTo(along, 6);
    expect(run.across).toBeCloseTo(across, 6);
  });
});

describe('pptx mongolianVert — eaVert lines reflected across the inset rectangle', () => {
  const para = (text: string, size: number, spacing: Partial<Paragraph> = {}): Paragraph => ({
    ...eaVertBody(text).paragraphs[0],
    ...spacing,
    runs: [{ ...run(text), fontSize: size }],
  } as Paragraph);
  const body = (vert: string, anchor: TextBody['verticalAnchor'], fitted: boolean): TextBody => ({
    ...eaVertBody(''),
    vert,
    verticalAnchor: anchor,
    // Unequal insets: the reflection keeps the inset rectangle in place.
    lIns: 3 * 12700, tIns: 15 * 12700, rIns: 30 * 12700, bIns: 0,
    // Stored normAutofit scaling, applied before the lines are placed.
    ...(fitted ? { autoFit: 'norm', fontScale: 0.625, lnSpcReduction: 0.2 } : {}),
    paragraphs: [
      para('縦書きAB', 20, { spaceAfter: 900 }),
      para('二行目CD', 32, { spaceBefore: 600 }),
    ],
  });
  const paint = (vert: string, anchor: TextBody['verticalAnchor'], fitted: boolean) => {
    const { ctx, calls } = mockCtx();
    const runs: { text: string; y: number; h: number }[] = [];
    renderTextBody(ctx, body(vert, anchor, fitted), 0, 0, 200, 400, SCALE, null, 0, false, false, '#000000', undefined,
      undefined, (r) => runs.push({ text: r.text, y: r.inShapeY, h: r.h }));
    return { calls, runs };
  };

  for (const fitted of [false, true]) {
    for (const anchor of ['t', 'ctr', 'b'] as const) {
      it(`anchor ${anchor}${fitted ? ', normAutofit' : ''}: eaVert's glyphs and orientation, each line box reflected`, () => {
        const ea = paint('eaVert', anchor, fitted);
        const mongolian = paint('mongolianVert', anchor, fitted);
        expect(mongolian.calls.map((c) => [c.text, norm(c.rot)])).toEqual(ea.calls.map((c) => [c.text, norm(c.rot)]));
        expect(mongolian.runs.map((r) => r.text)).toEqual(ea.runs.map((r) => r.text));
        expect(new Set(ea.runs.map((r) => r.h)).size, 'the two lines differ in height').toBe(2);
        // Text-layer frame: box 200 × 400 px. The lines advance between the
        // right (30 px) and left (3 px) insets of the shape: a line box
        // [y, y + h] reflects to [bh + rIns - lIns - y - h].
        for (const [i, r] of mongolian.runs.entries()) {
          expect(r.y + ea.runs[i].y + ea.runs[i].h).toBeCloseTo(400 + 30 - 3, 6);
        }
        // First line on the left: +y of the turned frame points to the page's left.
        expect(mongolian.runs[0].y).toBeGreaterThan(mongolian.runs[mongolian.runs.length - 1].y);
        expect(ea.runs[0].y).toBeLessThan(ea.runs[ea.runs.length - 1].y);
        // The canvas paint moves with the reported line box: each sideways Latin
        // run keeps eaVert's baseline offset inside its line box (the turned
        // frame's origin is -bw/2, the text-layer frame adds bh/2 - bw/2).
        for (const [glyph, text] of [['A', 'AB'], ['C', '二行目CD']]) {
          const at = (paint: { calls: DrawCall[]; runs: { text: string; y: number }[] }) => {
            const call = paint.calls.find((c) => c.text.startsWith(glyph));
            const box = paint.runs.find((r) => r.text === text);
            expect(call && box, text).toBeTruthy();
            return call!.y - (box!.y - 200);
          };
          expect(at(mongolian), text).toBeCloseTo(at(ea), 6);
        }
      });
    }
  }

  it('reflects across the authored inset edges when the insets cross', () => {
    const crossed = (vert: string) => {
      const runs: { y: number; h: number }[] = [];
      // Turned frame 100 px across the lines, rIns and lIns 70 px each.
      renderTextBody(mockCtx().ctx, { ...body(vert, 'b', false), lIns: 70 * 12700, rIns: 70 * 12700 }, 0, 0, 100, 400,
        SCALE, null, 0, false, false, '#000000', undefined, undefined, (r) => runs.push({ y: r.inShapeY, h: r.h }));
      return runs;
    };
    const ea = crossed('eaVert');
    const mongolian = crossed('mongolianVert');
    // Inset edges at 70 and 100 - 70 = 30 px; the text layer adds bh/2 - bw/2.
    for (const [i, r] of mongolian.entries()) {
      expect(r.y + ea[i].y + ea[i].h).toBeCloseTo(70 + 30 + 2 * (200 - 50), 6);
    }
  });
});

describe('pptx upright digits of vertical table text', () => {
  const paint = (text: string, vert: string, cell = true, boxH = 400, letterSpacing?: number, onRun?: TextRunCallback) => {
    const { ctx, calls } = mockCtx();
    const body = { ...eaVertBody(text), vert, wrap: 'square' } as TextBody;
    if (letterSpacing) (body.paragraphs[0].runs[0] as { letterSpacing?: number }).letterSpacing = letterSpacing;
    renderTextBody(ctx, body, 0, 0, 200, boxH, SCALE, null, 0, false, false, '#000000', undefined, undefined,
      onRun, false, undefined, false, false, cell ? {} : undefined);
    return calls;
  };
  const digits = (calls: DrawCall[]) => calls.filter((c) => /[0-9]/.test(c.text));

  it.each(['eaVert', 'mongolianVert'])('sets the digits of a %s cell upright, two at a time', (vert) => {
    const calls = paint('第123章v1', vert);
    expect(digits(calls).map((c) => c.text)).toEqual(['12', '3', '1']);
    for (const call of digits(calls)) expect(norm(call.rot)).toBeCloseTo(UPRIGHT, 5);
    // Letters stay sideways.
    expect(norm(calls.find((c) => c.text === 'v')!.rot)).toBeCloseTo(SIDEWAYS, 5);
    // 第 at 0-20 px; each group is as long as its font's line is high (16 + 4 px).
    const at = (text: string) => calls.find((c) => c.text === text)!.tx;
    expect(at('12') - at('第')).toBeCloseTo(20, 5);
    expect(at('3') - at('12')).toBeCloseTo(20, 5);
    expect(at('章') - at('3')).toBeCloseTo(20, 5);
  });

  it('reports the painted advance of upright digits to the overlays', () => {
    const runs: InternalTextRunInfo[] = [];
    paint('章12', 'eaVert', true, 400, undefined, (run) => { runs.push(run); });
    expect(runs.map((run) => [run.text, run.__upright])).toEqual([['章', undefined], ['12', true]]);
    expect(runs[1].w).toBeCloseTo(20, 5);
  });

  it('never breaks a line inside a pair', () => {
    // 45 px hold two groups of 20 px.
    const calls = digits(paint('123456', 'eaVert', true, 45));
    expect(calls.map((c) => c.text)).toEqual(['12', '34', '56']);
    expect(calls[2].tx).toBeCloseTo(calls[0].tx, 5);
    expect(calls[1].tx - calls[0].tx).toBeCloseTo(20, 5);
  });

  /** The painted pieces of each line. */
  const linesOf = (texts: string[], boxH: number, letterSpacing?: number) => {
    const { ctx } = mockCtx();
    const body = { ...eaVertBody(''), vert: 'eaVert', wrap: 'square' } as TextBody;
    body.paragraphs[0].runs = texts.map((text) =>
      ({ ...run(text), ...(letterSpacing ? { letterSpacing } : {}) })) as Paragraph['runs'];
    const lines: string[][] = [];
    let y: number | undefined;
    renderTextBody(ctx, body, 0, 0, 200, boxH, SCALE, null, 0, false, false, '#000000', undefined, undefined,
      (r) => {
        if (r.inShapeY !== y) lines.push([]);
        y = r.inShapeY;
        lines.at(-1)!.push(r.text);
      }, false, undefined, false, false, {});
    return lines;
  };
  const joined = (lines: string[][]) => lines.map((line) => line.join(''));

  it.each([
    '第一章は12％。', '(注12)。次', '10:30、12:45。', '漢字漢字79。、、', '番号123456789012、次',
  ])('moves a whole pair when a line may not start with what follows it: %s', (text) => {
    for (const letterSpacing of [undefined, -0.5]) {
      for (let boxH = 40; boxH <= 260; boxH += 5) {
        const lines = joined(linesOf([text], boxH, letterSpacing));
        expect(lines.join('')).toBe(text);
        let at = 0;
        for (const line of lines.slice(0, -1)) {
          at += line.length;
          const before = /[0-9]*$/.exec(text.slice(0, at))![0].length;
          expect(before % 2 === 1 && /[0-9]/.test(text[at]), `${boxH}: ${lines.join('/')}`).toBe(false);
        }
      }
    }
  });

  it('measures a long number with negative spacing pair by pair', () => {
    // Five groups of 20 px, 0.5 px closer together, fit 100 px.
    expect(joined(linesOf(['1234567890'], 100, -0.5))).toEqual(['1234567890']);
    expect(joined(linesOf(['12345678901234'], 100, -0.5))).toEqual(['1234567890', '1234']);
  });

  it('forms pairs within one run', () => {
    expect(linesOf(['第1', '23章'], 400)).toEqual([['第', '1', '23', '章']]);
    // Two groups per line: the border costs a position when lines are broken.
    expect(linesOf(['1', '2', '3'], 45)).toEqual([['1', '2'], ['3']]);
    // Without digits on both sides the runs still shape together.
    expect(linesOf(['ab', 'cd12', '章'], 400)).toEqual([['abcd', '12', '章']]);
  });

  it('keeps a keycap whole', () => {
    expect(linesOf(['1\ufe0f\u20e3'], 400)).toEqual([['1\ufe0f\u20e3']]);
  });

  it('leaves the digits of a shape and of vert and vert270 cells on their side', () => {
    for (const calls of [paint('第12章', 'eaVert', false), paint('第12章', 'vert'), paint('第12章', 'vert270')]) {
      expect(digits(calls).every((c) => Math.abs(norm(c.rot)) > 1)).toBe(true);
    }
  });
});
