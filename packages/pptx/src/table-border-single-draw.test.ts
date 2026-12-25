import { describe, it, expect } from 'vitest';
import type { Stroke } from '@silurus/ooxml-core';
import { orderTableMerges, prepareSlideMath, probeCallLayoutsForTest, renderTable, renderTableWithLayoutMemo, renderTextBody, type TableLayoutMemo } from './renderer.js';
import { presentFacesContext } from './test-support/present-faces.js';
import { hostFontBox } from './test-support/host-font-boxes.js';
import type { TableCell, TableElement, TableRow, TextBody } from './types';

// DrawingML `<a:tbl>` — end-to-end render: an interior gridline SHARED by two
// adjacent cells is drawn exactly ONCE (not once per cell), and when the two
// cells DISAGREE the drawn line is the conflict WINNER, not the later-painted
// cell. The spec is SILENT for PresentationML (no §17.4.66 analog), so this is
// the pptx leg / structural mirror of docx PR #811.
//
// We record each stroked segment (endpoints + width + colour) from a fake 2D
// context (the pptx renderer strokes borders via beginPath/moveTo/lineTo/stroke
// after applyStroke sets strokeStyle + lineWidth), then read the shared line.

interface StrokeSeg { x1: number; y1: number; x2: number; y2: number; width: number; color: string; }
interface FillRect { x: number; y: number; width: number; height: number; color: string; }

function makeRecordingCtx(onMeasure?: () => void, fontBox: { ascent: number; descent: number; inkAscent?: number; inkDescent?: number; inkFor?: (text: string) => number | undefined } = { ascent: 8, descent: 2 }): { ctx: CanvasRenderingContext2D; strokes: StrokeSeg[]; fills: FillRect[]; texts: Array<{ text: string; x: number; y: number; font: string }> } {
  const strokes: StrokeSeg[] = [];
  const fills: FillRect[] = [];
  const texts: Array<{ text: string; x: number; y: number; font: string }> = [];
  let cur = { x: 0, y: 0 };
  let pending: { x1: number; y1: number; x2: number; y2: number } | null = null;
  let lineWidth = 1;
  let strokeStyle = '#000000';
  const ctx = {
    canvas: { width: 1000, height: 1000 },
    get lineWidth() { return lineWidth; },
    set lineWidth(v: number) { lineWidth = v; },
    get strokeStyle() { return strokeStyle as string; },
    set strokeStyle(v: string) { strokeStyle = v; },
    fillStyle: '#000000',
    lineCap: 'butt' as CanvasLineCap,
    lineJoin: 'miter' as CanvasLineJoin,
    globalAlpha: 1,
    save() {}, restore() {},
    beginPath() { pending = null; }, closePath() {},
    moveTo(x: number, y: number) { cur = { x, y }; },
    lineTo(x: number, y: number) { pending = { x1: cur.x, y1: cur.y, x2: x, y2: y }; cur = { x, y }; },
    stroke() {
      if (pending) strokes.push({ ...pending, width: lineWidth, color: String(strokeStyle) });
    },
    fill() {},
    fillRect(x: number, y: number, width: number, height: number) {
      fills.push({ x, y, width, height, color: String(this.fillStyle) });
    },
    strokeRect() {}, clearRect() {}, clip() {}, rect() {},
    scale() {}, translate() {}, rotate() {}, setTransform() {}, transform() {}, resetTransform() {},
    setLineDash() {}, getLineDash() { return []; },
    drawImage() {}, arc() {}, arcTo() {}, ellipse() {},
    quadraticCurveTo() {}, bezierCurveTo() {},
    createLinearGradient() { return { addColorStop() {} }; },
    createPattern() { return null; },
    // Deterministic advances: every character is half the font's px size
    // wide, so wrapping happens the same way on every host.
    measureText(text: string) {
      onMeasure?.();
      const sizePx = Number(/(\d+(?:\.\d+)?)px/.exec(String(this.font))?.[1] ?? 10);
      // A kerned "AV" pair is a quarter of the size narrower.
      const kerned = text.split('AV').length - 1;
      // A face of the test host reports its own font box (host-font-boxes.ts);
      // any other font reports the configured box.
      return { width: (text.length * 0.5 - kerned * 0.25) * sizePx, fontBoundingBoxAscent: fontBox.ascent, fontBoundingBoxDescent: fontBox.descent, actualBoundingBoxAscent: fontBox.inkFor?.(text) ?? fontBox.inkAscent ?? 8, actualBoundingBoxDescent: fontBox.inkDescent ?? 2, ...hostFontBox(String(this.font)) } as TextMetrics;
    },
    fillText(text: string, x: number, y: number) { texts.push({ text, x, y, font: String(this.font) }); }, strokeText() {},
    font: '10px sans-serif',
    textAlign: 'left' as CanvasTextAlign,
    textBaseline: 'alphabetic' as CanvasTextBaseline,
    direction: 'ltr' as CanvasDirection,
    letterSpacing: '0px',
    globalCompositeOperation: 'source-over' as GlobalCompositeOperation,
  };
  return { ctx: ctx as unknown as CanvasRenderingContext2D, strokes, fills, texts };
}

const EMU = 12700; // 1 pt

// A stroke helper. width defaults to 1pt; colour is 6-hex without '#'.
const ln = (over: Partial<Stroke> = {}): Stroke => ({ color: '000000', width: EMU, ...over });

function cell(over: Partial<TableCell> = {}): TableCell {
  return {
    textBody: null, fill: null,
    borderL: null, borderR: null, borderT: null, borderB: null,
    diagonalTl: null, diagonalTr: null,
    gridSpan: 1, rowSpan: 1, hMerge: false, vMerge: false,
    ...over,
  } as TableCell;
}

function tableOf(rows: TableCell[][], cols: number[]): TableElement {
  const rowH = 20 * EMU;
  const tableRows: TableRow[] = rows.map((cells) => ({ height: rowH, cells }));
  return {
    type: 'table', x: 0, y: 0,
    width: cols.reduce((a, b) => a + b, 0), height: rowH * rows.length,
    rotation: 0, flipH: false, flipV: false,
    cols, rows: tableRows,
  };
}

// scale=1 ⇒ emuToPx is identity; a 60pt (60*EMU) column ⇒ 60px wide. Two 60pt
// columns put the shared vertical gridline at x=60. Rows are 20pt ⇒ shared
// horizontal line at y=20.
const SCALE = 1 / EMU; // makes 1 EMU → (1/EMU)px; so 60*EMU → 60px, widths in EMU → px
const COL = 60 * EMU;

function render(t: TableElement): StrokeSeg[] {
  const { ctx, strokes } = makeRecordingCtx();
  renderTable(ctx, t, SCALE, undefined, { themeMajorFont: null, themeMinorFont: null, dpr: 1 });
  return strokes;
}

function renderRecording(t: TableElement): { strokes: StrokeSeg[]; fills: FillRect[] } {
  const recording = makeRecordingCtx();
  renderTable(
    recording.ctx,
    t,
    SCALE,
    undefined,
    { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  );
  return recording;
}

function verticalAt(strokes: StrokeSeg[], x: number): StrokeSeg[] {
  return strokes.filter((s) => Math.abs(s.x1 - s.x2) < 0.5 && Math.abs(s.x1 - x) <= 1);
}
function horizontalAt(strokes: StrokeSeg[], y: number): StrokeSeg[] {
  return strokes.filter((s) => Math.abs(s.y1 - s.y2) < 0.5 && Math.abs(s.y1 - y) <= 1);
}

// applyStroke sets ctx.strokeStyle via hexToRgba, so a recorded segment colour is
// `rgba(r,g,b,a)`. Convert a 6-hex authoring colour to that form for comparison.
function rgba(hex: string): string {
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  return `rgba(${r},${g},${b},1)`;
}

/** An engine that fails to load, and the context of a render with it. */
const FAILING_MATH = {
  loadMathJax: async () => { throw new Error('no engine'); },
  mathMLToSvg: async () => { throw new Error('no engine'); },
};
const MATH_RC = { themeMajorFont: null, themeMinorFont: null, dpr: 1, math: FAILING_MATH };

describe('PowerPoint table-cell paragraph boundaries', () => {
  it('ignores first and last paragraph edge gaps even with spcFirstLastPara=1', () => {
    // PowerPoint PDF controls: a centred 24pt Arial cell with 12pt spcAft or
    // 50% spcAft keeps the same glyph position for absent/0/1. Two paragraphs
    // in the same cell retain the authored gap between them.
    const tableY = (
      spaceAfter: number | null,
      second: boolean,
      spaceBefore: number | null = null,
      spaceAfterPct: number | null = null,
    ): number[] => {
      const para = (text: string, after: number | null) => ({
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: text === 'first' ? spaceBefore : null,
        spaceAfter: after, spaceAfterPct: text === 'first' ? spaceAfterPct : null,
        spaceLine: null,
        runs: [{ type: 'text', text, fontSize: 24, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      });
      const textBody = {
        verticalAnchor: 'ctr', spcFirstLastPara: true,
        paragraphs: [para('first', spaceAfter), ...(second ? [para('second', null)] : [])],
        defaultFontSize: null, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0,
        wrap: 'square', vert: 'horz', autoFit: 'none',
      } as unknown as TextBody;
      const t = tableOf([[cell({ textBody })]], [COL]);
      t.rows[0].height = 100 * EMU;
      const { ctx, texts } = makeRecordingCtx();
      renderTable(ctx, t, SCALE);
      return texts.map(({ y }) => y);
    };

    expect(tableY(1200, false)[0]).toBeCloseTo(tableY(null, false)[0], 5);
    expect(tableY(null, false, 1200)[0]).toBeCloseTo(tableY(null, false)[0], 5);
    expect(tableY(null, false, null, 50000)[0]).toBeCloseTo(tableY(null, false)[0], 5);
    const plain = tableY(null, true);
    const spaced = tableY(1200, true);
    expect(spaced[1] - spaced[0] - (plain[1] - plain[0])).toBeCloseTo(12, 5);
  });

  it('does not grow an automatic row from the last paragraph gap when the flag is true', () => {
    // PowerPoint PDF control with a:tr@h=0: the following row starts at the
    // same position for 0pt and 12pt spcAft, including flag=1.
    const boundaryY = (spaceAfter: number | null): number => {
      const textBody = {
        verticalAnchor: 't', spcFirstLastPara: true,
        paragraphs: [{
          alignment: 'l', marL: 0, marR: 0, indent: 0,
          spaceBefore: null, spaceAfter, spaceLine: null,
          runs: [{ type: 'text', text: 'first', fontSize: 24, fontFamily: 'Arial' }],
          bullet: { type: 'none' }, eaLnBrk: true,
        }],
        defaultFontSize: null, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0,
        wrap: 'square', vert: 'horz', autoFit: 'none',
      } as unknown as TextBody;
      const t = tableOf([
        [cell({ textBody, borderB: ln() })],
        [cell({ borderT: ln() })],
      ], [COL]);
      t.rows[0].height = 0;
      const border = render(t).find((s) => s.y1 === s.y2 && s.y1 > 0);
      expect(border).toBeDefined();
      return (border as StrokeSeg).y1;
    };

    expect(boundaryY(1200)).toBeCloseTo(boundaryY(null), 5);
  });
});

describe('DrawingML <a:tbl> — shared interior gridline drawn once (spec-silent)', () => {
  it('grows a positive header row for explicit percentage line spacing and cell margins', () => {
    // PowerPoint PDF of a table with 16pt text, 36.85pt header minimum,
    // 8.5pt top/bottom margins and 120% lnSpc grows the header. The same
    // table at 100% lnSpc, or with zero vertical margins, keeps the minimum.
    const boundary = (pct: number, marginPt: number): number => {
      const textBody = {
        verticalAnchor: 'b', paragraphs: [{
          alignment: 'ctr', marL: 0, marR: 0, indent: 0,
          spaceBefore: null, spaceAfter: 300,
          spaceLine: { type: 'pct', val: pct },
          runs: [{ type: 'text', text: 'Header', fontSize: 16, fontFamily: 'Yu Gothic' }],
          bullet: { type: 'none' }, eaLnBrk: true,
        }],
        defaultFontSize: null, defaultBold: null, defaultItalic: null,
        lIns: 108000, rIns: 108000,
        tIns: marginPt * EMU, bIns: marginPt * EMU,
        wrap: 'square', vert: 'horz', autoFit: 'none',
      } as unknown as TextBody;
      const t = tableOf([
        [cell({ textBody, borderB: ln() })],
        [cell({ borderT: ln() })],
      ], [200 * EMU]);
      t.rows[0].height = 36.85 * EMU;
      t.height = 60 * EMU; // authored frame exceeds the row minima
      return render(t).find((s) => s.y1 === s.y2 && s.y1 > 0)?.y1 ?? -1;
    };

    expect(boundary(120000, 8.5) - boundary(100000, 8.5)).toBeCloseTo(4, 2);
    expect(boundary(120000, 0)).toBeCloseTo(boundary(100000, 8.5), 2);
  });

  it('composes a table background below translucent cell bands', () => {
    const t = tableOf([[cell({ fill: { fillType: 'solid', color: '4472C466' } })]], [COL]);
    t.background = { fillType: 'solid', color: '22BBCC' };
    const { fills } = renderRecording(t);
    expect(fills.map((f) => f.color)).toEqual([rgba('22BBCC'), 'rgba(68,114,196,0.4)']);
    expect(fills[0].height).toBe(20);
  });

  it('does not grow an authored row from substituted-font design metrics', () => {
    // ECMA-376 §21.1.2.2.5/.11: 120% line spacing is based on the largest
    // authored natural line box. The terminal 3pt spcAft is suppressed:
    // 16pt * 120% natural * 120% authored + 2 * 8.5pt insets = 40.04pt,
    // so the authored 40.6pt row already fits. The old measure-only path used
    // Meiryo's ~1.596em design line box and moved this boundary down to 42.5pt.
    const textBody = {
      verticalAnchor: 'ctr',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: 300,
        spaceLine: { type: 'pct', val: 120000 },
        runs: [{ type: 'text', text: '流動負債', fontSize: 16, fontFamily: 'Meiryo' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 108000, rIns: 108000, tIns: 108000, bIns: 108000,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const rowH = 40.6 * EMU;
    const t = tableOf([
      [cell({ textBody, borderB: ln() })],
      [cell({ borderT: ln() })],
    ], [COL]);
    t.rows[0].height = rowH;

    expect(horizontalAt(render(t), 40.6)).toHaveLength(1);
  });

  it('uses the natural 120% line box when table line spacing is omitted', () => {
    // ECMA-376 leaves omitted line spacing to the text font. Current
    // PowerPoint grows a zero-height table row from the natural single-line
    // box: 16pt * 120% + 1pt top + 1pt bottom = 21.2pt. An authored
    // `<a:spcPct val="120000"/>` scales that natural line box again.
    const textBody = {
      verticalAnchor: 'ctr',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'auto', fontSize: 16, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: EMU, bIns: EMU,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody, borderB: ln() })]], [COL]);
    t.rows[0].height = 0;

    expect(horizontalAt(render(t), 21.2)).toHaveLength(1);
  });

  it('grows a positive row to the 120% line box when line spacing is omitted', () => {
    // PowerPoint PDF controls (Windows and Mac) grow a 20pt minimum holding
    // one 20pt line to 24pt: an omitted lnSpc line takes 1.2 x size in a
    // positive row too. Here 16pt * 1.2 + 1pt top + 1pt bottom = 21.2pt
    // exceeds the 18pt minimum.
    const textBody = {
      verticalAnchor: 'ctr',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'fixed', fontSize: 16, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: EMU, bIns: EMU,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody, borderB: ln() })]], [COL]);
    t.rows[0].height = 18 * EMU;

    const lines = render(t);
    expect(horizontalAt(lines, 18)).toHaveLength(0);
    expect(horizontalAt(lines, 21.2)).toHaveLength(1);
  });

  it('grows a positive row for every painted line box', () => {
    // PowerPoint grows a positive row to its content (observed). Every line,
    // the last included, consumes the line box used by paint. Three 18pt lines at explicit 100% use 3 * 21.6pt plus
    // 3.6pt top/bottom insets = 72pt.
    const textBody = {
      verticalAnchor: 'ctr',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null,
        spaceLine: { type: 'pct', val: 100000 },
        runs: [
          { type: 'text', text: 'one', fontSize: 18, fontFamily: 'Arial' },
          { type: 'break' },
          { type: 'text', text: 'two', fontSize: 18, fontFamily: 'Arial' },
          { type: 'break' },
          { type: 'text', text: 'three', fontSize: 18, fontFamily: 'Arial' },
        ],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 3.6 * EMU, bIns: 3.6 * EMU,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody, borderB: ln() })]], [COL]);
    t.rows[0].height = 60 * EMU;
    t.height = 72 * EMU;

    expect(horizontalAt(render(t), 72)).toHaveLength(1);
  });

  it('grows a positive row even when the row minima already fill the frame', () => {
    // #2345: generators such as python-pptx write equal a:tr@h minima whose
    // sum equals the graphic-frame extent. PowerPoint still grows the row
    // (observed; ECMA-376 §21.1.3.18 only defines the height) to its
    // wrapped text, pushing the next row down; the frame extent is not a
    // reason to let the text overflow into the following row.
    // One unbroken run that must wrap: at 9px per 18px character,
    // "aaaa bbbb cccc" breaks into three lines in the 60px column, so
    // 3 * 21.6pt + 3.6pt top and bottom = 72pt.
    const textBody = {
      verticalAnchor: 'ctr',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null,
        spaceLine: { type: 'pct', val: 100000 },
        runs: [{ type: 'text', text: 'aaaa bbbb cccc', fontSize: 18, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 3.6 * EMU, bIns: 3.6 * EMU,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([
      [cell({ textBody, borderB: ln() })],
      [cell({ borderT: ln(), borderB: ln() })],
    ], [COL]);
    t.rows[0].height = 60 * EMU;
    t.rows[1].height = 40 * EMU;
    t.height = 100 * EMU;

    const { ctx, strokes, texts } = makeRecordingCtx();
    renderTable(ctx, t, SCALE, undefined, { themeMajorFont: null, themeMinorFont: null, dpr: 1 });
    expect(texts.map((entry) => entry.text.trim())).toEqual(['aaaa', 'bbbb', 'cccc']);
    expect(horizontalAt(strokes, 60)).toHaveLength(0);
    expect(horizontalAt(strokes, 72)).toHaveLength(1);
    // The next row keeps its 40pt minimum below the grown row.
    expect(horizontalAt(strokes, 100)).toHaveLength(0);
    expect(horizontalAt(strokes, 112)).toHaveLength(1);
  });

  it('keeps a positive row for a warped body, whose paint does not wrap', () => {
    // a:prstTxWarp textInflate (ECMA-376 §20.1.9.19): paint fits the text
    // into the warp envelope without wrapping, so the flat wrapped measure
    // is not its extent. With the minima filling the frame the 24pt row
    // stays, as before this growth rule.
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'aaaa bbbb cccc dddd eeee', fontSize: 24, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
      textWarp: { preset: 'textInflate' },
    } as unknown as TextBody;
    const t = tableOf([
      [cell({ textBody, borderB: ln() })],
      [cell({ borderT: ln() })],
    ], [COL]);
    t.rows[0].height = 24 * EMU;
    t.height = 44 * EMU;
    const strokes = render(t);
    expect(horizontalAt(strokes, 24)).toHaveLength(1);
    expect(horizontalAt(strokes, 144)).toHaveLength(0);
    // textNoShape is no warp: it grows like ordinary text.
    textBody.textWarp = { preset: 'textNoShape' };
    expect(horizontalAt(render(t), 24)).toHaveLength(0);
  });

  it('paints a fontAlgn paragraph by the model its body falls back to', () => {
    // A 20pt Arial paragraph with fontAlgn="t" resolves in the metric pass,
    // but the next paragraph's face has no reference metrics, so the whole
    // body is laid out again with the ordinary model (baseline 0.8 x 24pt
    // per 24pt line). The discarded pass's alignment offset must not move
    // the first baseline (it would be 37.2pt).
    const para = (text: string, fontFamily: string, fontAlgn?: string) => ({
      alignment: 'l', marL: 0, marR: 0, indent: 0,
      spaceBefore: null, spaceAfter: null, spaceLine: null,
      ...(fontAlgn ? { fontAlgn } : {}),
      runs: [{ type: 'text', text, fontSize: 20, fontFamily }],
      bullet: { type: 'none' }, eaLnBrk: true,
    });
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [para('top', 'Arial', 't'), para('next', 'No Reference Metrics Face')],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody })]], [COL]);
    t.rows[0].height = 100 * EMU;
    t.height = 100 * EMU;
    const { ctx, texts } = makeRecordingCtx();
    // Arial present (its reference metrics apply); the other face is not.
    renderTable(ctx, t, SCALE, undefined, presentFacesContext({
      ...textBody, paragraphs: textBody.paragraphs.slice(0, 1),
    } as TextBody));
    expect(texts.map((entry) => entry.text)).toEqual(['top', 'next']);
    expect(texts[0].y).toBeCloseTo(19.2, 5);
    expect(texts[1].y).toBeCloseTo(43.2, 5);
  });

  it('keeps only row-sizing layouts, and only until their cell is painted', () => {
    // Row sizing records each measured paragraph layout for the paint of
    // that cell (one per cell here); paint drops it. A shrink-to-fit cell
    // (ODF style:shrink-to-fit) is skipped by row sizing, and the font
    // scales its paint tries are never retained; a warped cell, whose paint
    // does not reuse its flat layout, is not recorded either.
    const shrinking = {
      verticalAnchor: 't', shrinkOnOverflow: true,
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'aaaa bbbb cccc dddd eeee ffff gggg', fontSize: 24, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'norm',
    } as unknown as TextBody;
    const warped = { ...lines(2), textWarp: { preset: 'textInflate' } } as TextBody;
    const t = tableOf([
      [cell({ textBody: lines(1) }), cell({ textBody: lines(1) }), cell({ textBody: shrinking })],
      [cell({ textBody: lines(1) }), cell({ textBody: warped }), cell()],
    ], [COL, COL, COL]);
    t.height = 60 * EMU; // frame slack: the warped cell is measured too
    const memo: TableLayoutMemo = { layouts: new Map(), payload: 0 };
    const sizes: number[] = [];
    const { ctx, texts } = makeRecordingCtx(() => sizes.push(memo.layouts.size));
    renderTableWithLayoutMemo(memo, ctx, t, SCALE, undefined);
    expect(texts.some((entry) => entry.text.startsWith('aaaa'))).toBe(true);
    // Three measured one-line cells, never more; each painted cell gives its
    // layout up, so nothing is held once the table is painted.
    expect(Math.max(...sizes)).toBe(3);
    expect(memo.payload).toBe(0);
    expect(memo.layouts.size).toBe(0);
  });

  it('bounds the layouts a table retains by their payload, font strings included', () => {
    // Retention charges what a layout holds: lines, segments, metric marks,
    // the characters of their text, and each distinct CSS font string once
    // (interned, shared by every retained segment using it).
    const glyph = (text: string, fontFamily: string) => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text, fontSize: 10, fontFamily }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody);
    const peakOf = (t: TableElement) => {
      const memo: TableLayoutMemo = { layouts: new Map(), payload: 0 };
      let held = 0;
      let payload = 0;
      const recording = makeRecordingCtx(() => {
        held = Math.max(held, memo.layouts.size);
        payload = Math.max(payload, memo.payload);
      });
      renderTableWithLayoutMemo(memo, recording.ctx, t, SCALE, undefined);
      expect(memo.payload).toBe(0);
      return { held, payload, texts: recording.texts };
    };
    // Admission: one glyph under a 70,000-character family name exceeds the
    // bound alone and is not retained; under a short name it is.
    const long = 'F'.repeat(70_000);
    expect(peakOf(tableOf([[cell({ textBody: glyph('x', long) })]], [COL])).held).toBe(0);
    expect(peakOf(tableOf([[cell({ textBody: glyph('x', 'Arial') })]], [COL])).held).toBe(1);
    // Aggregate: four one-glyph rows under distinct 20,000-character names,
    // a little over 20,000 units each. Recording stops at three, below the
    // bound, and every row still paints its glyph on its own 12pt line (20pt
    // rows, baseline 0.8 x 12pt).
    const rows = ['a', 'b', 'c', 'd'].map((text) =>
      [cell({ textBody: glyph(text, `${text}${'G'.repeat(20_000)}`) })]);
    const { held, payload, texts } = peakOf(tableOf(rows, [COL]));
    expect(held).toBe(3);
    expect(payload).toBeGreaterThan(60_000);
    expect(payload).toBeLessThanOrEqual(65_536);
    expect(texts.map(({ text, y }) => [text, Math.round(y * 10) / 10]))
      .toEqual([['a', 9.6], ['b', 29.6], ['c', 49.6], ['d', 69.6]]);
    // One shared name is charged once: all four rows are retained.
    const shared = 'H'.repeat(20_000);
    const sharedRows = ['a', 'b', 'c', 'd'].map((text) => [cell({ textBody: glyph(text, shared) })]);
    expect(peakOf(tableOf(sharedRows, [COL])).held).toBe(4);
  });

  it('lets no other text body see the measured layouts of a table cell', () => {
    // An onTextRun consumer renders the same paragraph on a second canvas
    // with another theme font while the cell paints. It must get its own
    // layout (Courier New), not the table's measured one (Arial).
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'theme', fontSize: 18, fontFamily: '+mn-lt' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody })]], [COL]);
    const outer = makeRecordingCtx();
    const nested = makeRecordingCtx();
    let rendered = false;
    renderTable(outer.ctx, t, SCALE, undefined, { themeMajorFont: null, themeMinorFont: 'Arial', dpr: 1 }, () => {
      if (rendered) return;
      rendered = true;
      renderTextBody(nested.ctx, textBody, 0, 0, COL * SCALE, 20, SCALE, null, 0, false, false,
        '#000000', undefined, { themeMajorFont: null, themeMinorFont: 'Courier New', dpr: 1 });
    });
    expect(rendered).toBe(true);
    expect(outer.texts[0].font).toMatch(/px "?Arial"?,/u);
    expect(nested.texts.map((entry) => entry.text)).toEqual(['theme']);
    expect(nested.texts[0].font).toMatch(/px "Courier New",/u);
  });

  it('keeps a positive row for rotated cell text, whose measure is the box width', () => {
    // measureOnly reports a rotated or stacked body by its cell width, not by
    // its laid-out extent. Growing a positive row to that width would invent
    // height, so a positive row keeps its minimum for these bodies.
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'v', fontSize: 10, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'vert', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([
      [cell({ textBody, borderB: ln() })],
      [cell({ borderT: ln() })],
    ], [COL]);

    expect(horizontalAt(render(t), 20)).toHaveLength(1);
  });

  // n 18pt lines at explicit 100%: n * 21.6pt plus 3.6pt top and bottom.
  const lines = (n: number, vert = 'horz') => ({
    verticalAnchor: 't',
    paragraphs: [{
      alignment: 'l', marL: 0, marR: 0, indent: 0,
      spaceBefore: null, spaceAfter: null,
      spaceLine: { type: 'pct', val: 100000 },
      runs: Array.from({ length: n }, (_, i) => [
        ...(i > 0 ? [{ type: 'break' }] : []),
        { type: 'text', text: `l${i}`, fontSize: 18, fontFamily: 'Arial' },
      ]).flat(),
      bullet: { type: 'none' }, eaLnBrk: true,
    }],
    defaultFontSize: null, defaultBold: null, defaultItalic: null,
    lIns: 0, rIns: 0, tIns: 3.6 * EMU, bIns: 3.6 * EMU,
    wrap: 'square', vert, autoFit: 'none',
  } as unknown as TextBody);
  const threeLines = (vert = 'horz') => lines(3, vert);

  it('keeps every non-horizontal vert token on the earlier rule', () => {
    // ST_TextVerticalType (ECMA-376 §20.1.10.83): mongolianVert is vertical
    // text too, and an xsd:token value padded with collapsible whitespace is
    // the same token. Only an effectively horizontal body (omitted or `horz`,
    // padded or not) takes the growth rule; with the minima filling the
    // frame every other value keeps the 20pt row.
    for (const vert of ['mongolianVert', ' vert ', '\teaVert\n', ' wordArtVert', 'vert270 ', 'unknown']) {
      const t = tableOf([
        [cell({ textBody: threeLines(vert), borderB: ln() })],
        [cell({ borderT: ln() })],
      ], [COL]);
      expect(horizontalAt(render(t), 20), vert).toHaveLength(1);
    }
    for (const vert of [' horz', 'horz\t']) {
      const t = tableOf([
        [cell({ textBody: threeLines(vert), borderB: ln() })],
        [cell({ borderT: ln() })],
      ], [COL]);
      expect(horizontalAt(render(t), 72), vert).toHaveLength(1);
    }
  });

  it('adds a rowSpan deficit to the last spanned row', () => {
    // PowerPoint PDF controls: a merged cell taller than its rows keeps every
    // earlier row at its own height and grows only the last. Two 20pt minima
    // (frame = their sum) under a 72pt merged cell: the neighbour's shared
    // edge stays at 20pt and the merged area ends at 72pt.
    const t = tableOf([
      [cell({ textBody: threeLines(), rowSpan: 2, borderB: ln() }), cell({ borderB: ln() })],
      [cell({ vMerge: true }), cell({ borderT: ln() })],
      [cell({ borderT: ln() }), cell({ borderT: ln() })],
    ], [COL, COL]);
    t.rows[2].height = 0;
    t.height = 40 * EMU;
    const strokes = render(t);
    expect(horizontalAt(strokes, 20)).toHaveLength(1);
    expect(horizontalAt(strokes, 36)).toHaveLength(0);
    // One segment per column.
    expect(horizontalAt(strokes, 72)).toHaveLength(2);
  });

  it('grows rotated cell text only under frame slack, as before', () => {
    // The box-width measure keeps the earlier rule: with the frame extent
    // above the row sum the row grows to that measure (the cell width here).
    const textBody = { ...threeLines('vert') } as TextBody;
    const t = tableOf([
      [cell({ textBody, borderB: ln() })],
      [cell({ borderT: ln() })],
    ], [COL]);
    t.height = 50 * EMU;
    expect(horizontalAt(render(t), 20)).toHaveLength(0);
  });

  it('keeps the earlier rule for a fixedUnlessSlack table', () => {
    // OpenDocument row heights (OpenDocument 1.3 Part 3 §20.348) are not covered by
    // the PowerPoint controls: with the minima filling the frame the row
    // keeps its height, and with frame slack it grows as before.
    const t = tableOf([
      [cell({ textBody: threeLines(), borderB: ln() })],
      [cell({ borderT: ln() })],
    ], [COL]);
    t.rowHeightRule = 'fixedUnlessSlack';
    expect(horizontalAt(render(t), 20)).toHaveLength(1);
    // Every table of a slide keeps the rule when source admission set it for
    // the slide (RenderContext.tableRowHeightRule), marked or not.
    const unmarked = tableOf([
      [cell({ textBody: threeLines(), borderB: ln() })],
      [cell({ borderT: ln() })],
    ], [COL]);
    const { ctx: sourceCtx, strokes: sourceStrokes } = makeRecordingCtx();
    renderTable(sourceCtx, unmarked, SCALE, undefined, { themeMajorFont: null, themeMinorFont: null, dpr: 1, tableRowHeightRule: 'fixedUnlessSlack' });
    expect(horizontalAt(sourceStrokes, 20)).toHaveLength(1);
    t.height = 92 * EMU;
    const grown = render(t);
    expect(horizontalAt(grown, 20)).toHaveLength(0);
    expect(horizontalAt(grown, 72)).toHaveLength(1);
    // A taller frame stretches both rows in proportion, as LibreOffice does,
    // and also rows without a height; a lower one leaves them.
    t.height = 184 * EMU;
    expect(horizontalAt(render(t), 144)).toHaveLength(1);
    t.rows[0].height = 0;
    expect(horizontalAt(render(t), 144)).toHaveLength(1);
    t.height = 10 * EMU;
    expect(horizontalAt(render(t), 72)).toHaveLength(1);
  });

  it('resolves nested merged cells by the row they end on, whatever the column order', () => {
    // A five-line cell over rows 1-3 (115.2pt) and a four-line cell over
    // rows 1-2 (93.6pt), three 20pt minima. The inner merge grows row 2 to
    // 73.6pt; the outer one then needs only 1.6pt more in row 3, so the table
    // ends at 115.2pt in either column order.
    const outer = () => cell({ textBody: lines(5), rowSpan: 3 });
    const inner = () => cell({ textBody: lines(4), rowSpan: 2 });
    const edge = () => cell({ borderB: ln() });
    for (const order of [[outer, inner, edge], [inner, outer, edge]]) {
      const merged = (make: () => TableCell, row: number) =>
        make === edge ? edge() : make === inner && row === 2 ? cell() : cell({ vMerge: true });
      const t = tableOf([
        order.map((make) => make()),
        order.map((make) => merged(make, 1)),
        order.map((make) => merged(make, 2)),
      ], [COL, COL, COL]);
      const strokes = render(t);
      expect(horizontalAt(strokes, 115.2)).toHaveLength(1);
      expect(horizontalAt(strokes, 168.8)).toHaveLength(0);
    }
  });

  it('resolves staggered merges by end row, not by span length (control4 J/K)', () => {
    // PowerPoint for Mac control4 (2026-11-29), four rows of 24pt minima,
    // 24pt leading (20pt text), zero margins, frame equal to the row sum:
    // eight lines over rows 1-3 beside five lines over rows 3-4 exports as
    // 24/24/144/24 in both column orders (J, and K with the columns
    // swapped). Shortest span first would give 24/24/144/96.
    const body = (n: number): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: Array.from({ length: n }, (_, i) => [
          ...(i > 0 ? [{ type: 'break' }] : []),
          { type: 'text', text: `l${i}`, fontSize: 20, fontFamily: 'Arial' },
        ]).flat(),
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody);
    // Column a: eight lines over rows 1-3. Column b: five lines over rows 3-4.
    const a = [cell({ textBody: body(8), rowSpan: 3 }), cell({ vMerge: true }), cell({ vMerge: true }), cell()];
    const b = [cell(), cell(), cell({ textBody: body(5), rowSpan: 2 }), cell({ vMerge: true })];
    for (const swapped of [false, true]) {
      const t = tableOf([0, 1, 2, 3].map((r) => swapped
        ? [b[r], a[r], cell({ borderB: ln() })]
        : [a[r], b[r], cell({ borderB: ln() })]), [COL, COL, COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = 96 * EMU;
      const edges = render(t)
        .filter((s) => Math.abs(s.y1 - s.y2) < 0.5 && s.x1 >= 120)
        .map((s) => Math.floor(s.y1)); // strokes sit on half-pixel centres
      expect(edges, swapped ? 'K' : 'J').toEqual([24, 48, 192, 216]);
    }
  });

  it('resolves earlier-rule merges after every growth-rule merge, whatever the column order', () => {
    // A one-line merge over rows 1-4 (fits, adds nothing), a rotated merge
    // over rows 1-2 and a four-line merge over rows 2-3. The growth-rule
    // merge goes first: its 45.6pt deficit (93.6pt over 24 + 24pt) grows
    // row 3. The rotated cell then spreads its 12pt deficit (60pt box width
    // over 48pt) evenly over rows 1-2. Swapping the fitting and the rotated
    // merge changes nothing.
    const fitting = [cell({ textBody: lines(1), rowSpan: 4 }), cell({ vMerge: true }), cell({ vMerge: true }), cell({ vMerge: true })];
    const rotated = [cell({ textBody: threeLines('vert'), rowSpan: 2 }), cell({ vMerge: true }), cell(), cell()];
    const tall = [cell(), cell({ textBody: lines(4), rowSpan: 2 }), cell({ vMerge: true }), cell()];
    const result = (swapped: boolean) => {
      const t = tableOf([0, 1, 2, 3].map((r) => [
        ...(swapped ? [rotated[r], fitting[r]] : [fitting[r], rotated[r]]),
        tall[r], cell({ borderB: ln() }),
      ]), [COL, COL, COL, COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = 100 * EMU; // frame slack: the rotated cell is measured
      return render(t)
        .filter((s) => Math.abs(s.y1 - s.y2) < 0.5 && s.x1 >= 180)
        .map((s) => Math.floor(s.y1)); // strokes sit on half-pixel centres
    };
    // 30 / 30 / 69.6 / 24pt rows: edges 30, 60, 129.6, 153.6.
    expect(result(false)).toEqual([30, 60, 129, 153]);
    expect(result(true)).toEqual(result(false));
  });

  it('lets an earlier-rule merge change nothing the growth-rule merges resolve', () => {
    // An eight-line merge over rows 1-3 beside a five-line merge over rows
    // 1-2 give 24/96/72/24 (edges 24/120/192/216). A rotated merge over rows
    // 3-4 needs its 60pt box width, more than the 48pt those rows start
    // with, but resolved after the growth-rule merges it finds 96pt and adds
    // nothing, before or after the other merges in column order (frame
    // slack, so the earlier rule measures it).
    const body = (n: number): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: Array.from({ length: n }, (_, i) => [
          ...(i > 0 ? [{ type: 'break' }] : []),
          { type: 'text', text: `l${i}`, fontSize: 20, fontFamily: 'Arial' },
        ]).flat(),
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody);
    const eight = [cell({ textBody: body(8), rowSpan: 3 }), cell({ vMerge: true }), cell({ vMerge: true }), cell()];
    const five = [cell({ textBody: body(5), rowSpan: 2 }), cell({ vMerge: true }), cell(), cell()];
    const rotated = [cell(), cell(), cell({ textBody: { ...body(1), vert: 'vert' } as TextBody, rowSpan: 2 }), cell({ vMerge: true })];
    for (const rotatedFirst of [false, true]) {
      const t = tableOf([0, 1, 2, 3].map((r) => [
        ...(rotatedFirst ? [rotated[r], eight[r], five[r]] : [eight[r], five[r], rotated[r]]),
        cell({ borderB: ln() }),
      ]), [COL, COL, COL, COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = 100 * EMU;
      const edges = render(t)
        .filter((s) => Math.abs(s.y1 - s.y2) < 0.5 && s.x1 >= 180)
        .map((s) => Math.floor(s.y1)); // strokes sit on half-pixel centres
      expect(edges, rotatedFirst ? 'rotated first' : 'rotated last').toEqual([24, 120, 192, 216]);
    }
  });

  it('sizes a growth-rule spAutoFit cell by the painted line box, not the font bbox', () => {
    // spAutoFit's allowance for the resolved font's design box is shape
    // autofit. A table row measures the line advance paint uses: changing
    // only the font bounding box the canvas reports (same advances and ink)
    // moves no row edge. One 20pt line: 24pt rows.
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'fit', fontSize: 20, fontFamily: 'No Reference Metrics Face' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'sp',
    } as unknown as TextBody;
    const edges = (bboxAscent: number, bboxDescent: number) => {
      const t = tableOf([
        [cell({ textBody, borderB: ln() })],
        [cell({ textBody, borderB: ln() })],
      ], [COL]);
      t.rows[0].height = 10 * EMU;
      t.rows[1].height = 10 * EMU;
      const recording = makeRecordingCtx(undefined, { ascent: bboxAscent, descent: bboxDescent });
      renderTable(recording.ctx, t, SCALE);
      return recording.strokes
        .filter((s) => Math.abs(s.y1 - s.y2) < 0.5)
        .map((s) => Math.floor(s.y1));
    };
    expect(edges(8, 2)).toEqual([24, 48]);
    expect(edges(40, 10)).toEqual([24, 48]);
  });

  it('places a growth-rule spAutoFit cell\'s glyphs by the same line box it was sized by', () => {
    // One 20pt line in a 10pt row grows the row to 24pt. Paint must seat the
    // glyph in that box (baseline 0.8 x 24pt = 19.2pt) for every anchor,
    // whatever font bounding box the canvas reports: the design-box
    // allowance of spAutoFit stays out of table cells in paint too.
    for (const anchor of ['t', 'ctr', 'b']) {
      for (const box of [{ ascent: 8, descent: 2 }, { ascent: 40, descent: 10 }]) {
        const textBody = {
          verticalAnchor: anchor,
          paragraphs: [{
            alignment: 'l', marL: 0, marR: 0, indent: 0,
            spaceBefore: null, spaceAfter: null, spaceLine: null,
            runs: [{ type: 'text', text: 'fit', fontSize: 20, fontFamily: 'No Reference Metrics Face' }],
            bullet: { type: 'none' }, eaLnBrk: true,
          }],
          defaultFontSize: null, defaultBold: null, defaultItalic: null,
          lIns: 0, rIns: 0, tIns: 0, bIns: 0,
          wrap: 'square', vert: 'horz', autoFit: 'sp',
        } as unknown as TextBody;
        const t = tableOf([[cell({ textBody, borderB: ln() })]], [COL]);
        t.rows[0].height = 10 * EMU;
        t.height = 10 * EMU;
        const recording = makeRecordingCtx(undefined, box);
        renderTable(recording.ctx, t, SCALE);
        const label = `${anchor} ${box.ascent}/${box.descent}`;
        expect(recording.strokes.filter((st) => Math.abs(st.y1 - st.y2) < 0.5).map((st) => Math.floor(st.y1)), label)
          .toEqual([24]);
        expect(recording.texts.map(({ text }) => text), label).toEqual(['fit']);
        expect(recording.texts[0]!.y, label).toBeCloseTo(19.2, 5);
      }
    }
  });

  it('sizes rows from a:tr@h and content alone, whatever the frame extent (control5 M-Q)', () => {
    // PowerPoint for Mac control (2 columns x 3 rows, a:tr@h 24pt, zero
    // margins, exact 24pt leading, 20pt text): a middle row holding three
    // lines exports 24/72/24 with frames of 72 (M), 120 (N) and 48pt (O);
    // single lines export 24/24/24 with frames of 120 (P) and 48pt (Q).
    const body = (n: number): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: { type: 'pts', val: 24 },
        runs: Array.from({ length: n }, (_, i) => [
          ...(i > 0 ? [{ type: 'break' }] : []),
          { type: 'text', text: `l${i}`, fontSize: 20, fontFamily: 'Arial' },
        ]).flat(),
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody);
    const cases: [string, number, number, number[]][] = [
      ['M', 72, 3, [24, 96, 120]],
      ['N', 120, 3, [24, 96, 120]],
      ['O', 48, 3, [24, 96, 120]],
      ['P', 120, 1, [24, 48, 72]],
      ['Q', 48, 1, [24, 48, 72]],
    ];
    for (const [label, frame, middleLines, edges] of cases) {
      const t = tableOf([
        [cell({ textBody: body(1) }), cell({ borderB: ln() })],
        [cell({ textBody: body(middleLines) }), cell({ borderB: ln() })],
        [cell({ textBody: body(1) }), cell({ borderB: ln() })],
      ], [COL, COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = frame * EMU;
      const found = render(t)
        .filter((st) => Math.abs(st.y1 - st.y2) < 0.5 && st.x1 >= 60)
        .map((st) => Math.floor(st.y1));
      expect(found, label).toEqual(edges);
    }
  });

  it('keeps only the current font scale\'s layouts while a shrink search runs', () => {
    // ODF style:shrink-to-fit tries up to eleven (font, spacing) levels; a
    // renderTextBody call keeps the layouts of the scale it is trying only.
    const textBody = {
      verticalAnchor: 't', shrinkOnOverflow: true,
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text: 'aaaa bbbb cccc dddd eeee ffff gggg hhhh', fontSize: 24, fontFamily: 'Arial' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'norm',
    } as unknown as TextBody;
    const retained: number[] = [];
    probeCallLayoutsForTest((count) => retained.push(count));
    try {
      const { ctx } = makeRecordingCtx();
      renderTextBody(ctx, textBody, 0, 0, COL * SCALE, 10, SCALE);
    } finally {
      probeCallLayoutsForTest(undefined);
    }
    expect(retained.length).toBeGreaterThan(3);
    expect(Math.max(...retained)).toBe(1);
  });

  it('sizes rows by line boxes and lets ink overflow (control6 R-U)', () => {
    // PowerPoint for Mac control6: 1 column x 3 rows, a:tr@h 24pt, zero
    // margins, Arial; rows 1 and 3 hold 10pt text, row 2 the case:
    // R two 20pt "AVAg" lines at exact 16pt -> 32.55pt (ink -2.31..32.28);
    // S 20pt "H" + subscript "g" (baseline -30%) -> 24pt (ink to 26.74);
    // T 20pt "ÂÊ" at exact 14pt -> 24pt (ink top -6.88);
    // U one 20pt "AVAg" line at exact 16pt -> 24pt (ink top -2.31).
    const run = (text: string, extra: Record<string, unknown> = {}) =>
      ({ type: 'text', text, fontSize: 20, fontFamily: 'Arial', ...extra });
    const body = (runs: unknown[], spaceLine: unknown, size = 20): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine,
        runs, bullet: { type: 'none' }, eaLnBrk: true, defFontSize: size,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody);
    const exact = (pt: number) => ({ type: 'pts', val: pt });
    const cases: [string, TextBody, number][] = [
      ['R', body([run('AVAg'), { type: 'break', fontSize: 20, fontFamily: 'Arial' }, run('AVAg')], exact(16)), 32.55],
      ['S', body([run('H'), run('g', { baseline: -30000 })], null), 24],
      ['T', body([run('ÂÊ')], exact(14)), 24],
      ['U', body([run('AVAg')], exact(16)), 24],
    ];
    for (const [label, middle, row2] of cases) {
      const small = (text: string) => body([{ type: 'text', text, fontSize: 10, fontFamily: 'Arial' }], null, 10);
      const t = tableOf([
        [cell({ textBody: small(`${label}1`), borderB: ln() })],
        [cell({ textBody: middle, borderB: ln() })],
        [cell({ textBody: small(`${label}3`), borderB: ln() })],
      ], [COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = 72 * EMU;
      // Tall ink that would overflow the rows in every case.
      const recording = makeRecordingCtx(undefined, { ascent: 8, descent: 2, inkAscent: 22, inkDescent: 8 });
      // 100 px per point: the half-pixel stroke snap is below 0.01pt.
      renderTable(recording.ctx, t, 100 * SCALE, undefined, presentFacesContext(middle));
      const edges = recording.strokes.filter((st) => Math.abs(st.y1 - st.y2) < 0.5).map((st) => st.y1 / 100);
      expect(edges[0], label).toBeCloseTo(24, 1);
      expect(edges[1]! - edges[0]!, label).toBeCloseTo(row2, 1);
      expect(edges[2]! - edges[1]!, label).toBeCloseTo(24, 1);
    }
  });

  it('seats a grown cell\'s lines by their line boxes whatever their ink', () => {
    // Ordinary line model (no reference metrics): two 20pt lines, the first
    // with ordinary ink, the second with ink taller than its 24pt box. Both
    // baselines sit at 0.8 of their line boxes (19.2 and 43.2pt), as sizing
    // assumed; the tall ink crosses the row edge (control6).
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [
          { type: 'text', text: 'low', fontSize: 20, fontFamily: 'No Reference Metrics Face' },
          { type: 'break' },
          { type: 'text', text: 'TALL', fontSize: 20, fontFamily: 'No Reference Metrics Face' },
        ],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody, borderB: ln() })]], [COL]);
    t.rows[0].height = 10 * EMU;
    t.height = 10 * EMU;
    const recording = makeRecordingCtx(undefined, {
      ascent: 8, descent: 2, inkFor: (text) => (text === 'TALL' ? 30 : 10),
    });
    renderTable(recording.ctx, t, SCALE);
    expect(recording.texts.map(({ text, y }) => [text, Math.round(y * 10) / 10]))
      .toEqual([['low', 19.2], ['TALL', 43.2]]);
    expect(recording.strokes.filter((st) => Math.abs(st.y1 - st.y2) < 0.5).map((st) => Math.floor(st.y1)))
      .toEqual([48]);
  });

  it('keeps an equation line of a grown cell on the ordinary placement', async () => {
    // An equation object (here its unavailable-equation fallback, a box one
    // em tall) is taller than 0.8 of its 24pt line box. The line-box
    // baseline is for glyph runs only (control6): the equation's box still
    // starts at the line's origin, the row top.
    const nodes: never[] = [];
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'math', nodes, display: false, fontSize: 20, fallbackText: 'eq' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody, borderB: ln() })]], [COL]);
    t.rows[0].height = 10 * EMU;
    t.height = 10 * EMU;
    // A math engine that fails to load marks the equation unavailable.
    await prepareSlideMath({ elements: [t] } as never, FAILING_MATH);
    const recording = makeRecordingCtx();
    renderTable(recording.ctx, t, SCALE, undefined, MATH_RC);
    const equation = recording.texts.find(({ text }) => text === 'eq');
    expect(equation).toBeDefined();
    // The fallback paints from the box top (textBaseline top).
    expect(equation!.y).toBeCloseTo(0, 5);
  });

  it('keeps a mixed text and equation line of a spAutoFit cell on its previous placement', async () => {
    // spAutoFit, a fallback face whose resolved design box (30 + 10) is
    // taller than the 24pt line, and an equation beside 20pt text. The
    // growth rule drops the design-box allowance for glyph-only lines only:
    // this line paints exactly as the same body does outside a table.
    const nodes: never[] = [];
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [
          { type: 'text', text: 'x', fontSize: 20, fontFamily: 'No Reference Metrics Face' },
          { type: 'math', nodes, display: false, fontSize: 20, fallbackText: 'eq' },
        ],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'sp',
    } as unknown as TextBody;
    await prepareSlideMath({ elements: [{ type: 'shape', textBody }] } as never, FAILING_MATH);
    const box = { ascent: 30, descent: 10 };
    for (const anchor of ['t', 'ctr', 'b']) {
      const body = { ...textBody, verticalAnchor: anchor } as TextBody;
      const t = tableOf([[cell({ textBody: body })]], [COL]);
      t.rows[0].height = 60 * EMU;
      t.height = 60 * EMU;
      const inTable = makeRecordingCtx(undefined, box);
      renderTable(inTable.ctx, t, SCALE, undefined, MATH_RC);
      const inShape = makeRecordingCtx(undefined, box);
      renderTextBody(inShape.ctx, body, 0, 0, COL * SCALE, 60, SCALE, null, 0, false, false, '#000000', undefined, MATH_RC);
      const place = (texts: { text: string; y: number }[]) => texts.map(({ text, y }) => [text, y]);
      expect(place(inTable.texts), anchor).toEqual(place(inShape.texts));
      expect(inTable.texts.map(({ text }) => text), anchor).toEqual(['x', 'eq']);
    }
  });

  it('keeps a whole multiline spAutoFit cell with an equation on its previous layout', async () => {
    // An equation line followed by a glyph-only line, in a 60pt row
    // centred and bottom-aligned. The whole cell keeps its previous layout
    // (design-box allowance, baselines, block height), so the glyph line
    // cannot shrink the anchored block and move the equation: every piece
    // paints exactly as the same body outside a table.
    const nodes: never[] = [];
    const textBody = {
      verticalAnchor: 'ctr',
      paragraphs: [
        {
          alignment: 'l', marL: 0, marR: 0, indent: 0,
          spaceBefore: null, spaceAfter: null, spaceLine: null,
          runs: [{ type: 'math', nodes, display: false, fontSize: 20, fallbackText: 'eq' }],
          bullet: { type: 'none' }, eaLnBrk: true,
        },
        {
          alignment: 'l', marL: 0, marR: 0, indent: 0,
          spaceBefore: null, spaceAfter: null, spaceLine: null,
          runs: [{ type: 'text', text: 'after', fontSize: 20, fontFamily: 'No Reference Metrics Face' }],
          bullet: { type: 'none' }, eaLnBrk: true,
        },
      ],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'sp',
    } as unknown as TextBody;
    await prepareSlideMath({ elements: [{ type: 'shape', textBody }] } as never, FAILING_MATH);
    const box = { ascent: 30, descent: 10 };
    for (const anchor of ['ctr', 'b']) {
      const body = { ...textBody, verticalAnchor: anchor } as TextBody;
      const t = tableOf([[cell({ textBody: body, borderB: ln() })]], [COL]);
      t.rows[0].height = 60 * EMU;
      t.height = 60 * EMU;
      const inTable = makeRecordingCtx(undefined, box);
      renderTable(inTable.ctx, t, SCALE, undefined, MATH_RC);
      // The cell's row (grown if its previous sizing asks for it) is the box.
      const rowHeight = Math.floor(inTable.strokes.find((st) => Math.abs(st.y1 - st.y2) < 0.5)!.y1);
      const inShape = makeRecordingCtx(undefined, box);
      renderTextBody(inShape.ctx, body, 0, 0, COL * SCALE, rowHeight, SCALE, null, 0, false, false, '#000000', undefined, MATH_RC);
      const place = (texts: { text: string; y: number }[]) => texts.map(({ text, y }) => [text, y]);
      expect(place(inTable.texts), anchor).toEqual(place(inShape.texts));
      expect(inTable.texts.map(({ text }) => text), anchor).toEqual(['eq', 'after']);
    }
  });

  it('keeps a table cell with an equation on the earlier rule (rows and placement as before)', async () => {
    // No PowerPoint control covers equations: such a cell keeps the earlier
    // rule's sizing and paint. Two 20pt lines (an equation, then text) with
    // omitted spacing, no autofit, a 40pt row in a 60pt frame: the earlier
    // rule measures each line by its text size, so the row stays 40pt
    // (the growth rule would make it 48pt and move the equation).
    const nodes: never[] = [];
    const paragraph = (runs: unknown[]) => ({
      alignment: 'l', marL: 0, marR: 0, indent: 0,
      spaceBefore: null, spaceAfter: null, spaceLine: null,
      runs, bullet: { type: 'none' }, eaLnBrk: true,
    });
    const textBody = {
      verticalAnchor: 'ctr',
      paragraphs: [
        paragraph([{ type: 'math', nodes, display: false, fontSize: 20, fallbackText: 'eq' }]),
        paragraph([{ type: 'text', text: 'after', fontSize: 20, fontFamily: 'No Reference Metrics Face' }]),
      ],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    await prepareSlideMath({ elements: [{ type: 'shape', textBody }] } as never, FAILING_MATH);
    const found: Record<string, unknown> = {};
    for (const anchor of ['ctr', 'b']) {
      const body = { ...textBody, verticalAnchor: anchor } as TextBody;
      const t = tableOf([[cell({ textBody: body, borderB: ln() })], [cell()]], [COL]);
      t.rows[0].height = 40 * EMU;
      t.rows[1].height = 0;
      t.height = 60 * EMU;
      const recording = makeRecordingCtx();
      renderTable(recording.ctx, t, SCALE, undefined, MATH_RC);
      found[anchor] = {
        edge: Math.floor(recording.strokes.find((st) => Math.abs(st.y1 - st.y2) < 0.5)!.y1),
        equation: recording.texts.find(({ text }) => text === 'eq')!.y,
      };
    }
    // origin/main's values: the row edge and the equation's box top.
    expect(found).toEqual({ ctr: { edge: 40, equation: -4 }, b: { edge: 40, equation: -8 } });
  });

  it('keeps a shrink-to-fit cell on its own paint geometry under the default rule', () => {
    // Row sizing skips shrink-to-fit cells, so their paint keeps the
    // ordinary placement too: 20pt text at exact 16pt with 18pt glyph ink
    // seats its baseline at the ink top (18pt), as outside a table, not at
    // the 12.8pt line-box baseline with the ink 5.2pt above the row.
    const textBody = {
      verticalAnchor: 't', shrinkOnOverflow: true,
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: { type: 'pts', val: 16 },
        runs: [{ type: 'text', text: 'x', fontSize: 20, fontFamily: 'No Reference Metrics Face' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'norm',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody })]], [COL]);
    t.rows[0].height = 24 * EMU;
    t.height = 24 * EMU;
    const ink = { ascent: 8, descent: 2, inkAscent: 18, inkDescent: 2 };
    const inTable = makeRecordingCtx(undefined, ink);
    renderTable(inTable.ctx, t, SCALE);
    const inShape = makeRecordingCtx(undefined, ink);
    renderTextBody(inShape.ctx, textBody, 0, 0, COL * SCALE, 24, SCALE);
    expect(inTable.texts.map(({ text, y }) => [text, y])).toEqual(inShape.texts.map(({ text, y }) => [text, y]));
    expect(inTable.texts[0]!.y).toBeCloseTo(18, 5);
  });

  it('ignores spAutoFit in a table cell: rows and baselines as without it (control7)', () => {
    // PowerPoint for Mac control7: 1 column x 3 rows, a:tr@h 24pt, zero
    // margins, rows 1 and 3 with 10pt text; row 2 holds the case, with and
    // without <a:spAutoFit/>. A: two Arial 20pt "AVAg" lines at exact 16pt
    // -> rows 24/32.55/24, baselines 12.00 and 28.08pt below the row top.
    // B: 20pt Cambria Math "Hg" (a tall design box), default spacing ->
    // 24/24/24, baseline 18.96pt, the same as 20pt Arial "Hg" (C).
    const run = (text: string, fontFamily: string) => ({ type: 'text', text, fontSize: 20, fontFamily });
    const body = (runs: unknown[], spaceLine: unknown, autoFit: string, size = 20): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine,
        runs, bullet: { type: 'none' }, eaLnBrk: true, defFontSize: size,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit,
    } as unknown as TextBody);
    const paint = (middle: TextBody, fontBox: { ascent: number; descent: number }) => {
      const small = (text: string) => body([{ type: 'text', text, fontSize: 10, fontFamily: 'Arial' }], null, 'none', 10);
      const t = tableOf([
        [cell({ textBody: small('r1'), borderB: ln() })],
        [cell({ textBody: middle, borderB: ln() })],
        [cell({ textBody: small('r3'), borderB: ln() })],
      ], [COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = 72 * EMU;
      const recording = makeRecordingCtx(undefined, fontBox);
      // 100 px per point: the half-pixel stroke snap is below 0.01pt.
      renderTable(recording.ctx, t, 100 * SCALE, undefined, presentFacesContext(middle));
      const edges = recording.strokes.filter((st) => Math.abs(st.y1 - st.y2) < 0.5).map((st) => Math.round(st.y1) / 100);
      const baselines = recording.texts.filter(({ text }) => text !== 'r1' && text !== 'r3')
        .map(({ y }) => Math.round(y - edges[0]! * 100) / 100);
      return { rows: [edges[0], edges[1]! - edges[0]!, edges[2]! - edges[1]!], baselines };
    };
    const tall = { ascent: 40, descent: 15 };
    const ordinary = { ascent: 8, descent: 2 };
    const caseA = (autoFit: string) => body([run('AVAg', 'Arial'), { type: 'break', fontSize: 20, fontFamily: 'Arial' }, run('AVAg', 'Arial')],
      { type: 'pts', val: 16 }, autoFit);
    const a = paint(caseA('none'), tall);
    expect(paint(caseA('sp'), tall)).toEqual(a);
    expect(a.rows[1]).toBeCloseTo(32.55, 1);
    expect(a.baselines[0]).toBeCloseTo(12, 1);
    // The renderer steps exactly 16pt (28.00); the export reads 28.08, a
    // 0.08pt residual this rule does not model.
    expect(Math.abs(a.baselines[1]! - 28.08)).toBeLessThan(0.1);
    for (const face of ['Cambria Math', 'Arial']) {
      const caseB = (autoFit: string) => body([run('Hg', face)], null, autoFit);
      const b = paint(caseB('none'), ordinary);
      // spAutoFit changes neither the row nor the baseline.
      expect(paint(caseB('sp'), ordinary), face).toEqual(b);
      expect(b.rows, face).toEqual([24, 24, 24]);
      // A taller box of the painting face keeps the 1.2 × size row. Arial
      // reports its own host box, so the configured box leaves it alone;
      // Cambria Math has no host box here and reports the configured one,
      // whose ascent share places its baseline (each render measures it).
      const tallB = paint(caseB('sp'), tall);
      expect(tallB.rows, face).toEqual(b.rows);
      if (face === 'Arial') expect(tallB, face).toEqual(b);
      else expect(tallB.baselines[0]!, face).toBeCloseTo(24 * 40 / 55, 1);
    }
  });

  it('wraps a spAutoFit growth cell like a plain one (default tab stops)', () => {
    // A 60pt cell, 24pt rows, the 45pt default tab grid (defTabSz 571500),
    // 10pt per character: "AA\tBBB" wraps to three 24pt lines (72pt) as a
    // plain cell. spAutoFit must not keep it on one line (control7: spAutoFit
    // table cells lay out like plain cells).
    const body = (autoFit: string): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null, defTabSz: 571500,
        runs: [{ type: 'text', text: 'AA\tBBB', fontSize: 20, fontFamily: 'No Reference Metrics Face' }],
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit,
    } as unknown as TextBody);
    const paint = (autoFit: string) => {
      const t = tableOf([[cell({ textBody: body(autoFit), borderB: ln() })], [cell({ borderB: ln() })]], [COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = 48 * EMU;
      const recording = makeRecordingCtx();
      renderTable(recording.ctx, t, SCALE);
      return {
        edges: recording.strokes.filter((st) => Math.abs(st.y1 - st.y2) < 0.5).map((st) => Math.floor(st.y1)),
        lines: recording.texts.map(({ text, y }) => [text, Math.round(y * 10) / 10]),
      };
    };
    const plain = paint('none');
    expect(plain.edges).toEqual([72, 96]);
    expect(plain.lines).toHaveLength(3);
    expect(paint('sp')).toEqual(plain);
  });

  it('sizes and seats a growth cell line by its text runs, not its bullet (control8)', () => {
    // PowerPoint for Mac control8: 1 x 3, 24pt rows, zero margins, 20pt Arial
    // "Hg", marL 342900 / indent -342900. No bullet, "•" at 100/200/300%,
    // "1." at 200% and a Cambria Math "•" at 200% all keep rows 24/24/24 and
    // the same text baseline; the marker's ink may overflow the row. The
    // mock gives the bullet probe tall ink, which must not count.
    const bullets: [string, unknown][] = [
      ['P0', { type: 'none' }],
      ['P1', { type: 'char', char: '•', color: null, sizePct: 100, fontFamily: 'Arial' }],
      ['P2', { type: 'char', char: '•', color: null, sizePct: 200, fontFamily: 'Arial' }],
      ['P3', { type: 'char', char: '•', color: null, sizePct: 300, fontFamily: 'Arial' }],
      ['P4', { type: 'autoNum', numType: 'arabicPeriod', startAt: null, color: null, sizePct: 200 }],
      ['P5', { type: 'char', char: '•', color: null, sizePct: 200, fontFamily: 'Cambria Math' }],
    ];
    const small = (text: string) => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0, spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: [{ type: 'text', text, fontSize: 10, fontFamily: 'Arial' }], bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody);
    const results = bullets.map(([label, bullet]) => {
      const middle = {
        verticalAnchor: 't',
        paragraphs: [{
          alignment: 'l', marL: 342900, marR: 0, indent: -342900,
          spaceBefore: null, spaceAfter: null, spaceLine: null,
          runs: [{ type: 'text', text: 'Hg', fontSize: 20, fontFamily: 'Arial' }],
          bullet, eaLnBrk: true,
        }],
        defaultFontSize: null, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
      } as unknown as TextBody;
      const t = tableOf([
        [cell({ textBody: small(`${label}1`), borderB: ln() })],
        [cell({ textBody: middle, borderB: ln() })],
        [cell({ textBody: small(`${label}3`), borderB: ln() })],
      ], [200 * EMU]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = 72 * EMU;
      const recording = makeRecordingCtx(undefined, {
        ascent: 8, descent: 2, inkFor: (text) => (text === 'M' ? 60 : undefined),
      });
      renderTable(recording.ctx, t, SCALE, undefined, presentFacesContext(middle));
      const edges = recording.strokes.filter((st) => Math.abs(st.y1 - st.y2) < 0.5).map((st) => Math.floor(st.y1));
      const baseline = recording.texts.find(({ text }) => text === 'Hg')!.y;
      return { label, edges, baseline };
    });
    for (const result of results) {
      expect(result.edges, result.label).toEqual([24, 48, 72]);
      expect(result.baseline, result.label).toBeCloseTo(results[0]!.baseline, 5);
    }
  });

  it('measures an earlier-rule cell with the earlier sizing input', () => {
    // A cell of a fixedUnlessSlack table keeps the earlier rule. Its runs
    // alternate an explicit red "A" with a "V " that inherits the cell's
    // red tcTxStyle colour. The earlier rule measured with the black
    // default, so the pairs stay separate segments and do not kern (the
    // mock narrows a kerned "AV"): the row grows to 80pt, as before, not
    // to the 40pt a red, coalesced measure would give.
    const runs = Array.from({ length: 4 }, () => [
      { type: 'text', text: 'A', fontSize: 20, fontFamily: 'Arial', color: 'FF0000' },
      { type: 'text', text: 'V ', fontSize: 20, fontFamily: 'Arial' },
    ]).flat();
    const textBody = {
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs, bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    const t = tableOf([[cell({ textBody, textColor: 'FF0000', borderB: ln() })]], [40 * EMU]);
    t.rowHeightRule = 'fixedUnlessSlack';
    t.height = 41 * EMU; // frame slack: the earlier rule measures the cell
    const strokes = render(t);
    expect(horizontalAt(strokes, 80)).toHaveLength(1);
    expect(horizontalAt(strokes, 40)).toHaveLength(0);
  });

  it('leaves merges that add no height out of the merge groups', () => {
    // An eight-line merge over rows 1-3 beside a five-line merge over rows
    // 1-2 resolve by end row: 24/96/72/24 (edges 24/120/192/216). A rotated
    // merge over rows 3-4 adds nothing, so it must not join them into a
    // reading-order group (24/96/144/24, edges 24/120/264/288): without
    // frame slack the earlier rule skips it; with slack (100pt frame) it is
    // measured by its 40pt box width, which the two 24pt rows already hold.
    const body = (n: number): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: null,
        runs: Array.from({ length: n }, (_, i) => [
          ...(i > 0 ? [{ type: 'break' }] : []),
          { type: 'text', text: `l${i}`, fontSize: 20, fontFamily: 'Arial' },
        ]).flat(),
        bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody);
    const eight = [cell({ textBody: body(8), rowSpan: 3 }), cell({ vMerge: true }), cell({ vMerge: true }), cell()];
    const five = [cell({ textBody: body(5), rowSpan: 2 }), cell({ vMerge: true }), cell(), cell()];
    const rotated = [cell(), cell(), cell({ textBody: { ...body(1), vert: 'vert' } as TextBody, rowSpan: 2 }), cell({ vMerge: true })];
    for (const [frame, rotatedWidth] of [[96, 60], [100, 40]]) {
      const t = tableOf([0, 1, 2, 3].map((r) => [eight[r], five[r], rotated[r], cell({ borderB: ln() })]),
        [COL, COL, rotatedWidth * EMU, COL]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.height = frame * EMU;
      const edges = render(t)
        .filter((s) => Math.abs(s.y1 - s.y2) < 0.5 && s.x1 >= 120 + rotatedWidth)
        .map((s) => Math.floor(s.y1)); // strokes sit on half-pixel centres
      expect(edges, `frame ${frame}`).toEqual([24, 120, 192, 216]);
    }
  });

  it('orders many merges without overflowing the stack', () => {
    // 1000 columns of non-overlapping two-row merges over 260 rows plus a
    // staggered column: 130,000+ interacting merges.
    const merges: { ri: number; last: number; earlierRule: boolean }[] = [];
    for (let ri = 0; ri < 260; ri += 2) {
      for (let ci = 0; ci < 1000; ci++) merges.push({ ri, last: ri + 1, earlierRule: false });
    }
    for (let ri = 1; ri < 259; ri += 2) merges.push({ ri, last: ri + 1, earlierRule: false });
    const order = orderTableMerges(merges);
    expect(order).toHaveLength(merges.length);
    expect(order.every((merge, k) => k === 0 || order[k - 1].last <= merge.last)).toBe(true);
    // Earlier-rule merges follow every growth-rule merge, in reading order.
    merges[0].earlierRule = true;
    merges[5].earlierRule = true;
    const mixed = orderTableMerges(merges);
    expect(mixed).toHaveLength(merges.length);
    expect(mixed.slice(-2)).toEqual([merges[0], merges[5]]);
    expect(mixed.slice(0, -2).every((merge) => !merge.earlierRule)).toBe(true);
  });

  // This package's PPTX parser paths set tableCellTextColumns 'single'.
  const PPTX_PARSER_RC = { themeMajorFont: null, themeMinorFont: null, dpr: 1, tableCellTextColumns: 'single' } as const;

  it('lays a multi-column cell of PPTX parser input out as one column at its full width', () => {
    // numCol=2 is ignored in a PowerPoint table cell (control9 N2): four
    // 21.6pt lines and the 7.2pt insets grow the 54pt row, which two columns
    // would fill, to the one-column 93.6pt, every line at the cell's left.
    const textBody = { ...lines(4), numCol: 2 } as TextBody;
    const t = tableOf([[cell({ textBody, borderB: ln() })], [cell()]], [2 * COL]);
    t.rows[0].height = 54 * EMU;
    t.height = 74 * EMU;
    const { ctx, strokes, texts } = makeRecordingCtx();
    renderTable(ctx, t, SCALE, undefined, PPTX_PARSER_RC);
    expect(horizontalAt(strokes, 54)).toHaveLength(0);
    expect(horizontalAt(strokes, 93.6)).toHaveLength(1);
    const at = (text: string) => texts.find((entry) => entry.text === text)!;
    for (let i = 1; i < 4; i++) {
      expect(at(`l${i}`).y).toBeGreaterThan(at(`l${i - 1}`).y);
      expect(at(`l${i}`).x).toBe(at('l0').x);
    }
  });

  it('lays a multi-column cell out by source admission, whatever its row rule', () => {
    // Column layout follows the source that claimed the input, not the
    // table's row rule. Without tableCellTextColumns (a model source such as
    // legacyPpt or odp, or a caller model), a numCol=2 cell keeps its
    // columns under contentGrows and fixedUnlessSlack alike, on the earlier
    // row rule. PPTX parser input lays it out as one column even in a
    // fixedUnlessSlack table, whose row (no frame slack) stays at 54pt.
    const SOURCE_RC = { themeMajorFont: null, themeMinorFont: null, dpr: 1 } as const;
    const variants: [string, Parameters<typeof renderTable>[4], boolean, boolean][] = [
      ['model source, contentGrows', SOURCE_RC, false, true],
      ['model source, fixedUnlessSlack', SOURCE_RC, true, true],
      ['PPTX parser input, fixedUnlessSlack', PPTX_PARSER_RC, true, false],
    ];
    for (const [label, rc, fixed, columns] of variants) {
      const textBody = { ...lines(4), numCol: 2 } as TextBody;
      const t = tableOf([[cell({ textBody, borderB: ln() })], [cell()]], [2 * COL]);
      t.rows[0].height = 54 * EMU;
      t.height = 74 * EMU;
      if (fixed) t.rowHeightRule = 'fixedUnlessSlack';
      const { ctx, strokes, texts } = makeRecordingCtx();
      renderTable(ctx, t, SCALE, undefined, rc);
      expect(horizontalAt(strokes, 54), label).toHaveLength(1);
      const at = (text: string) => texts.find((entry) => entry.text === text)!;
      if (columns) {
        expect(at('l2').y, label).toBe(at('l0').y);
        expect(at('l3').y, label).toBe(at('l1').y);
        expect(at('l2').x, label).toBeGreaterThan(at('l0').x);
      } else {
        for (let i = 1; i < 4; i++) {
          expect(at(`l${i}`).y, label).toBeGreaterThan(at(`l${i - 1}`).y);
          expect(at(`l${i}`).x, label).toBe(at('l0').x);
        }
      }
    }
  });

  describe('PowerPoint controls pptx-021 (Windows and Mac) and control9 (Mac)', () => {
    // Every table: a:tr@h 24pt x3, frame 72pt, zero margins, 20pt text,
    // exact 24pt leading. Edges are the bottom borders of the three rows.
    const exact24 = (runs: unknown[], body: Partial<TextBody> = {}): TextBody => ({
      verticalAnchor: 't',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0,
        spaceBefore: null, spaceAfter: null, spaceLine: { type: 'pts', val: 24 },
        runs, bullet: { type: 'none' }, eaLnBrk: true,
      }],
      defaultFontSize: null, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0,
      wrap: 'square', vert: 'horz', autoFit: 'none',
      ...body,
    } as unknown as TextBody);
    const text = (value: string) => ({ type: 'text', text: value, fontSize: 20, fontFamily: 'Arial' });
    const renderMiddle = (middle: TextBody, width: number, middleRow = 24) => {
      const label = exact24([text('X')]);
      const t = tableOf([
        [cell({ textBody: label, borderB: ln() })],
        [cell({ textBody: middle, borderB: ln() })],
        [cell({ textBody: label, borderB: ln() })],
      ], [width * EMU]);
      for (const row of t.rows) row.height = 24 * EMU;
      t.rows[1].height = middleRow * EMU;
      t.height = 72 * EMU;
      const recording = makeRecordingCtx();
      renderTable(recording.ctx, t, SCALE, undefined, PPTX_PARSER_RC);
      const edges = recording.strokes
        .filter((st) => Math.abs(st.y1 - st.y2) < 0.5)
        .map((st) => Math.floor(st.y1)); // strokes sit on half-pixel centres
      return { edges, texts: recording.texts };
    };

    it('grows a numCol="2" cell to its stacked lines: rows 24/48/24 (slide 8, W2)', () => {
      const middle = exact24([text('c1'), { type: 'break' }, text('c2')], { numCol: 2, spcCol: 6 * EMU } as Partial<TextBody>);
      const { edges, texts } = renderMiddle(middle, 216);
      expect(edges).toEqual([24, 72, 96]);
      // Both lines in the first column, one 24pt line box apart.
      const c1 = texts.find((entry) => entry.text === 'c1')!;
      const c2 = texts.find((entry) => entry.text === 'c2')!;
      expect(c2.y - c1.y).toBeCloseTo(24, 5);
    });

    it('ignores numCol in a table cell: one column at the full cell width (control9 N1-N4)', () => {
      const columns = { numCol: 2, spcCol: 0 } as Partial<TextBody>;
      const four = [text('n1'), { type: 'break' }, text('n2'), { type: 'break' }, text('n3'), { type: 'break' }, text('n4')];
      // N1 (row 24) and N2 (row 54, which two columns would fill): 24/96/24,
      // the four lines in one column at the cell's left edge.
      for (const middleRow of [24, 54]) {
        const { edges, texts } = renderMiddle(exact24(four, columns), 216, middleRow);
        expect(edges, `row ${middleRow}`).toEqual([24, 120, 144]);
        const at = (value: string) => texts.find((entry) => entry.text === value)!;
        for (const [i, name] of ['n2', 'n3', 'n4'].entries()) {
          expect(at(name).x, `row ${middleRow} ${name}`).toBe(at('n1').x);
          expect(at(name).y - at('n1').y, `row ${middleRow} ${name}`).toBeCloseTo(24 * (i + 1), 5);
        }
      }
      // N3 (numCol=2) and N4 (no numCol) in a 3in cell: identical, wrapped
      // at the full width (mango lemon grape / melon), rows 24/48/24.
      for (const body of [columns, {}]) {
        const { edges, texts } = renderMiddle(exact24([text('mango lemon grape melon')], body), 216);
        expect(edges).toEqual([24, 72, 96]);
        const painted = texts.filter((entry) => entry.text !== 'X');
        expect(painted.map((entry) => entry.text.trim())).toEqual(['mango lemon grape', 'melon']);
        expect(painted[1].x).toBe(painted[0].x);
      }
    });

  });

  describe('PowerPoint lone-tab table row growth', () => {
    it.each([
      { text: 'AA\tBBB', autoFit: 'none', tabStops: [], defTabSz: undefined },
      { text: 'AA\tBBB', autoFit: 'sp', tabStops: [], defTabSz: undefined },
      { text: 'AA\tBBB CC', autoFit: 'none', tabStops: [], defTabSz: undefined },
      { text: 'AA\tBBB CC', autoFit: 'none', tabStops: [{ pos: 72 * EMU, algn: 'l' }], defTabSz: 36 * EMU },
    ] as const)('keeps a 24pt line for the tab in a 75pt cell ($text, $autoFit, $tabStops)', ({ text, autoFit, tabStops, defTabSz }) => {
      // pptx-021 slide 5 (D/D2) and control9 (T1/T2): AA / tab / BBB [CC].
      const body = (value: string): TextBody => ({
        verticalAnchor: 't',
        paragraphs: [{
          alignment: 'l', marL: 0, marR: 0, indent: 0,
          spaceBefore: null, spaceAfter: null, spaceLine: { type: 'pts', val: 24 },
          runs: [{ type: 'text', text: value, fontSize: 20, fontFamily: 'Arial' }],
          bullet: { type: 'none' }, eaLnBrk: true, tabStops, defTabSz,
        }],
        defaultFontSize: null, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0,
        wrap: 'square', vert: 'horz', autoFit,
      } as unknown as TextBody);
      const table = tableOf([
        [cell({ textBody: body('X'), borderB: ln() })],
        [cell({ textBody: body(text), borderB: ln() })],
        [cell({ textBody: body('X'), borderB: ln() })],
      ], [75 * EMU]);
      table.height = 72 * EMU;
      for (const row of table.rows) row.height = 24 * EMU;

      const { ctx, strokes, texts } = makeRecordingCtx();
      renderTable(ctx, table, SCALE, undefined, { themeMajorFont: null, themeMinorFont: null, dpr: 1, loneTabAtLeftStop: true });
      expect(strokes.filter((stroke) => stroke.y1 === stroke.y2).map((stroke) => Math.floor(stroke.y1)))
        .toEqual([24, 96, 120]);
      expect(texts.map((entry) => entry.text)).toEqual(['X', 'AA', text.split('\t')[1], 'X']);
      expect(texts[2].y - texts[1].y).toBeCloseTo(48, 5);
    });
  });

  it('keeps row-major order for interacting merges on the earlier rule', () => {
    // A fixedUnlessSlack table with frame slack: a six-line merge over rows 1-3, then a
    // five-line merge over rows 1-2 beside it. The earlier rule resolves
    // them in reading order, as before.
    const t = tableOf([
      [cell({ textBody: lines(6), rowSpan: 3 }), cell({ textBody: lines(5), rowSpan: 2 }), cell({ borderB: ln() })],
      [cell({ vMerge: true }), cell({ vMerge: true }), cell({ borderB: ln() })],
      [cell({ vMerge: true }), cell(), cell({ borderB: ln() })],
    ], [COL, COL, COL]);
    t.height = 70 * EMU;
    t.rowHeightRule = 'fixedUnlessSlack';
    const strokes = render(t);
    // Row edges in the right-hand column (main and this renderer agree).
    expect(strokes.filter((s) => Math.abs(s.y1 - s.y2) < 0.5 && s.x1 >= 120).map((s) => s.y1))
      .toEqual([57.5, 115.5, 160.5]);
  });

  it('spreads a rotated merged cell evenly, as before, over a zero-height row', () => {
    // The box-width measure (60pt, the cell width) keeps the earlier even
    // split when a spanned row has h=0: rows of 20pt and 0pt each take half
    // of the 40pt deficit, so the boundary moves to 40pt.
    const t = tableOf([
      [cell({ textBody: threeLines('vert'), rowSpan: 2 }), cell({ borderB: ln() })],
      [cell({ vMerge: true }), cell()],
    ], [COL, COL]);
    t.rows[1].height = 0;
    t.height = 20 * EMU;
    expect(horizontalAt(render(t), 40)).toHaveLength(1);
  });

  it('shared VERTICAL gridline is drawn exactly ONCE (not once per cell)', () => {
    // Left cell right = 1pt; right cell left = 1pt (same). Previously TWO strokes
    // at x=60 (one per cell); now exactly one.
    const strokes = render(tableOf([
      [cell({ borderR: ln() }), cell({ borderL: ln() })],
    ], [COL, COL]));
    expect(verticalAt(strokes, 60)).toHaveLength(1);
  });

  it('wider line wins the shared gridline (rule #1), ignoring paint order', () => {
    // Left cell right = 1pt red; right cell left = 3pt blue ⇒ blue (wider) wins.
    const strokes = render(tableOf([
      [cell({ borderR: ln({ width: EMU, color: 'ff0000' }) }),
       cell({ borderL: ln({ width: 3 * EMU, color: '0000ff' }) })],
    ], [COL, COL]));
    const shared = verticalAt(strokes, 60);
    expect(shared).toHaveLength(1);
    expect(shared[0].color).toBe(rgba('0000ff')); // wider blue wins
    expect(Math.abs(shared[0].width - 3)).toBeLessThan(0.6); // winner's 3pt width
  });

  it('null on one side leaves the OTHER side visible (rule #0)', () => {
    // Left cell right = null (no line); right cell left = 1pt. The real line shows.
    const strokes = render(tableOf([
      [cell({ borderR: null }), cell({ borderL: ln({ color: '112233' }) })],
    ], [COL, COL]));
    const shared = verticalAt(strokes, 60);
    expect(shared).toHaveLength(1);
    expect(shared[0].color).toBe(rgba('112233'));
  });

  it('null on BOTH sides suppresses the shared gridline entirely', () => {
    const strokes = render(tableOf([
      [cell({ borderR: null }), cell({ borderL: null })],
    ], [COL, COL]));
    expect(verticalAt(strokes, 60)).toHaveLength(0);
  });

  it('shared HORIZONTAL gridline resolves between stacked rows (wider wins)', () => {
    // Row0 cell bottom = 1pt red; row1 cell top = 3pt green ⇒ green wins. Shared
    // line at y=20 (rows 20pt tall).
    const strokes = render(tableOf([
      [cell({ borderB: ln({ width: EMU, color: 'ff0000' }) })],
      [cell({ borderT: ln({ width: 3 * EMU, color: '00ff00' }) })],
    ], [COL]));
    const shared = horizontalAt(strokes, 20);
    expect(shared).toHaveLength(1);
    expect(shared[0].color).toBe(rgba('00ff00')); // wider green wins
  });

  it('outer table edges are unaffected (non-regression: each drawn once)', () => {
    // Single-cell table with all four outer borders → 4 edges, each once.
    const strokes = render(tableOf([
      [cell({ borderT: ln(), borderB: ln(), borderL: ln(), borderR: ln() })],
    ], [COL]));
    expect(verticalAt(strokes, 0)).toHaveLength(1);   // outer left
    expect(verticalAt(strokes, 60)).toHaveLength(1);  // outer right
    expect(horizontalAt(strokes, 0)).toHaveLength(1); // outer top
    expect(horizontalAt(strokes, 20)).toHaveLength(1);// outer bottom
  });

  it('paints cmpd=dbl table borders as two separated rails', () => {
    const recording = renderRecording(tableOf([
      [cell({ borderB: ln({ width: 3 * EMU, color: '1D6FA8', cmpd: 'dbl' }) })],
    ], [COL]));

    expect(horizontalAt(recording.strokes, 20)).toHaveLength(0);
    const rails = recording.fills.filter((fill) => fill.color === rgba('1D6FA8'));
    expect(rails).toEqual([
      { x: 0, y: 19, width: 60, height: 1, color: rgba('1D6FA8') },
      { x: 0, y: 21, width: 60, height: 1, color: rgba('1D6FA8') },
    ]);
  });

  it('gridSpan: a horizontally-merged cell spans the shared vertical line region', () => {
    // Row0: one cell spanning both columns (gridSpan=2) + hMerge continuation.
    // Row1: two separate cells sharing a vertical line at x=60.
    // The spanning cell has NO interior vertical line inside it (x=60 within the
    // merged cell must not be drawn from row0), and row1's shared line at x=60 is
    // drawn once. Also the horizontal line between the rows at y=20 under x∈[0,60]
    // and x∈[60,120] must not double up where row0's single wide cell meets the
    // two row1 cells.
    const strokes = render(tableOf([
      [cell({ gridSpan: 2, borderT: ln(), borderB: ln() }), cell({ hMerge: true })],
      [cell({ borderR: ln(), borderB: ln() }), cell({ borderL: ln(), borderB: ln() })],
    ], [COL, COL]));
    // Row1 interior vertical shared line at x=60 drawn exactly once.
    expect(verticalAt(strokes, 60)).toHaveLength(1);
  });

  it('rtl (§21.1.3.13): shared vertical gridline still drawn once with the winner', () => {
    // A right-to-left table places logical column 0 at the physical RIGHT. Two
    // cells, logical [a, b]: a is physically RIGHT (x=60..120), b physically LEFT
    // (x=0..60), so the shared interior line is at x=60. At that line a's PHYSICAL-
    // left edge is its logical-RIGHT border (a.borderR), and b's PHYSICAL-right
    // edge is its logical-LEFT border (b.borderL) — these face each other.
    // a.borderR=1pt vs b.borderL=3pt ⇒ the wider (b's) wins, drawn once.
    const t = tableOf([
      [cell({ borderR: ln({ width: EMU, color: 'ff0000' }) }),
       cell({ borderL: ln({ width: 3 * EMU, color: '0000ff' }) })],
    ], [COL, COL]);
    t.rtl = true;
    const strokes = render(t);
    const shared = verticalAt(strokes, 60);
    expect(shared).toHaveLength(1);
    expect(shared[0].color).toBe(rgba('0000ff')); // wider (b's borderR) wins
    // Outer physical edges (x=0 = b's physical left / logical right side of grid,
    // x=120 = a's physical right) carry no authored border here, so none drawn.
    expect(verticalAt(strokes, 0)).toHaveLength(0);
    expect(verticalAt(strokes, 120)).toHaveLength(0);
  });

  it('rowSpan: a vertically-merged cell spans the shared horizontal line region', () => {
    // Col0 row0 rowSpan=2 (+ vMerge continuation in row1); col1 has two cells that
    // share a horizontal line at y=20. The merged cell must not draw an interior
    // horizontal line at y=20 within its own footprint.
    const strokes = render(tableOf([
      [cell({ rowSpan: 2, borderR: ln() }), cell({ borderB: ln() })],
      [cell({ vMerge: true }), cell({ borderT: ln() })],
    ], [COL, COL]));
    // Col1's shared horizontal line at y=20 (x in [60,120]) drawn exactly once.
    const shared = horizontalAt(strokes, 20).filter((s) => Math.min(s.x1, s.x2) >= 59);
    expect(shared).toHaveLength(1);
  });
  it('#824: a gridSpan cell resolves EACH below sub-segment against its own neighbour', () => {
    // A cell spanning both columns (gridSpan=2, no bottom border) faces TWO below
    // cells with DIFFERENT top borders. The shared horizontal edge must be split at
    // the column boundary: left half → the left neighbour's border, right half →
    // the right neighbour's. Before the fix only the span-origin (left) neighbour
    // was consulted and the right half's border was dropped.
    const strokes = render(tableOf([
      [cell({ gridSpan: 2 }), cell({ hMerge: true })],
      [cell({ borderT: ln({ width: EMU, color: '111111' }) }),
       cell({ borderT: ln({ width: 3 * EMU, color: '222222' }) })],
    ], [COL, COL]));
    const seg = horizontalAt(strokes, 20);
    const left = seg.filter((s) => Math.min(s.x1, s.x2) < 30);
    const right = seg.filter((s) => Math.max(s.x1, s.x2) > 90);
    expect(left.some((s) => s.color === rgba('111111'))).toBe(true);
    expect(right.some((s) => s.color === rgba('222222'))).toBe(true);
  });

  it('#824: a rowSpan cell resolves EACH right sub-segment against its own neighbour', () => {
    // A cell spanning both rows (rowSpan=2, no right border) faces TWO right
    // neighbours with DIFFERENT left borders. Its shared vertical edge must be split
    // at the row boundary: top half → the upper neighbour's border, bottom half →
    // the lower neighbour's. Before the fix only the span-origin (upper) neighbour
    // was consulted and the bottom half's border was dropped.
    const strokes = render(tableOf([
      [cell({ rowSpan: 2 }), cell({ borderL: ln({ width: EMU, color: '111111' }) })],
      [cell({ vMerge: true }), cell({ borderL: ln({ width: 3 * EMU, color: '222222' }) })],
    ], [COL, COL]));
    const seg = verticalAt(strokes, 60);
    const top = seg.filter((s) => Math.min(s.y1, s.y2) < 10);
    const bot = seg.filter((s) => Math.max(s.y1, s.y2) > 30);
    expect(top.some((s) => s.color === rgba('111111'))).toBe(true);
    expect(bot.some((s) => s.color === rgba('222222'))).toBe(true);
  });

});

describe('PowerPoint table-cell diagonal borders', () => {
  it('strokes the parser-named diagonalTl / diagonalTr lines', () => {
    // The parser JSON names these `diagonalTl` / `diagonalTr` (a:lnTlToBr /
    // a:lnBlToTr); a renderer reading any other spelling draws nothing.
    const t = tableOf([[cell({ diagonalTl: ln({ color: 'FF0000' }), diagonalTr: ln({ color: '0000FF' }) })]], [COL]);
    const diagonals = render(t).filter((s) => Math.abs(s.x1 - s.x2) > 0.5 && Math.abs(s.y1 - s.y2) > 0.5);
    expect(diagonals.map((s) => s.color).sort()).toEqual([rgba('0000FF'), rgba('FF0000')].sort());
    const tl = diagonals.find((s) => s.color === rgba('FF0000'));
    expect(tl && Math.sign(tl.x2 - tl.x1) === Math.sign(tl.y2 - tl.y1)).toBe(true);
  });
});
