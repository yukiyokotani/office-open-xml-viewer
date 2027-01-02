import { describe, expect, it } from 'vitest';
import type { Cell, CellFont, Row, Styles, Worksheet } from '../../types.js';
import { applyAutoRowHeights, derivedAutoRowHeights } from '../../render/auto-row-height.js';
import { bindPrintFonts, bindXlsxCanvasFonts, buildFont } from '../../render/cell-fonts.js';
import { drawWrappedPlainText, drawWrappedRichText } from '../../render/cell-text.js';
import { planSheet } from './print-sheet.js';

/** A canvas whose faces have lines of 1.5 em, "Tall" of 2 em, and digits of 0.5 em. */
function canvas() {
  let font = '10px sans-serif';
  const drawn: { text: string; font: string; y: number }[] = [];
  const px = () => Number(/([\d.]+)px/.exec(font)![1]);
  const ctx = {
    canvas: { width: 1, height: 1 },
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText: (text: string) => ({
      width: [...text].length * px() / 2,
      fontBoundingBoxAscent: px() * (font.includes('Tall') ? 1.5 : 1), fontBoundingBoxDescent: px() / 2,
    }),
    fillText: (text: string, _: number, y: number) => { drawn.push({ text, font, y }); },
    save() {}, restore() {},
  } as unknown as CanvasRenderingContext2D;
  return { ctx, drawn };
}

const font = (size: number, name = 'Plain'): CellFont =>
  ({ bold: false, italic: false, underline: false, strike: false, size, color: null, name });
const xf = (fontId: number, wrapText = false) =>
  ({ fontId, fillId: 0, borderId: 0, numFmtId: 0, alignH: null, alignV: null, wrapText });
const STYLES: Styles = {
  fonts: [font(9), font(18), font(9, 'Tall')], fills: [], borders: [], numFmts: [], dxfs: [],
  cellXfs: [xf(0), xf(1), xf(2), xf(0, true)],
};
const row = (index: number, text: string, styleIndex: number, runs?: unknown): Row => ({
  index, height: null, cells: [{ row: index, col: 1, styleIndex, value: { type: 'text', text, runs } } as Cell],
});
/** With a default height that is set by hand and lower than the lines. */
const sheet = (): Worksheet => ({
  name: 'S', colWidths: {}, rowHeights: { 5: 36 }, defaultColWidth: 9, defaultRowHeight: 12, defaultRowHeightCustom: true,
  defaultFontFamily: 'Plain', defaultFontSize: 9,
  rows: [row(1, 'a', 0), row(2, 'a', 1), row(3, 'a', 2), row(4, 'a\nb', 3),
    row(6, 'ab', 0, [{ text: 'a', font: null }, { text: 'b', font: { ...font(9, 'Tall') } }])],
  mergeCells: [], freezeRows: 0, freezeCols: 0, conditionalFormats: [], images: [], charts: [],
});

describe('planSheet', () => {
  it('fits rows without a height by the lines of the fonts', () => {
    const { ctx } = canvas();
    const { plan } = planSheet(ctx, sheet(), { styles: STYLES, cjkFallback: 'kr', regionalFormat: 'en-US' });
    // 9 pt are 12 px and 75 dots: a row of the Normal font has 1.5 * 12 + 2 = 20 px on
    // the screen and 1.5 * 75 + 12.5 = 125 dots in print, the same height.
    const dots = (px: number) => Math.floor(px * 6.25 + 1 / 8);
    const rows = [1, 2, 3, 4, 5, 6, 7].map((index) => plan.rowAxis.sizeOf(index));
    expect(rows).toEqual([dots(20), dots(1.5 * 24 + 2), dots(2 * 12 + 2), dots(2 * 18 + 4), 300, dots(2 * 12 + 2), 100]);
  });

  it('leaves the heights of the screen alone', () => {
    const { ctx } = canvas();
    const worksheet = sheet();
    bindXlsxCanvasFonts(ctx, worksheet);
    applyAutoRowHeights(ctx, worksheet, STYLES, 'kr', 'en-US');
    // round(12 * 1.2) + 2 = 16 px are the default.
    expect([...derivedAutoRowHeights(worksheet)]).toEqual([[2, 23.25], [4, 24]]);
  });
});

describe('fonts of a page', () => {
  const geom = { alignH: 'left', alignV: 'top', cx: 0, cy: 0, cellW: 100, cellH: 100, leftPad: 3, paddingX: 3, paddingY: 2 };
  it('have their stated size and the lines of the face', () => {
    const { ctx, drawn } = canvas();
    const own = font(11);
    expect(buildFont(ctx, own)).toMatch(/\b15px/);
    bindPrintFonts(ctx, false);
    expect(buildFont(ctx, own)).toMatch(/\b15px/);
    // No smaller than on the page, or a text may wrap there once more.
    expect(buildFont(ctx, font(10))).toMatch(/\b13\.33\d*px/);
    bindPrintFonts(ctx, true);
    expect(buildFont(ctx, own)).toMatch(/\b14\.66\d*px/);
    ctx.font = buildFont(ctx, own);
    drawWrappedPlainText(ctx, 'a\nb', 3, own, geom, 1);
    expect(drawn[1]!.y - drawn[0]!.y).toBeCloseTo(1.5 * 44 / 3);
    drawn.length = 0;
    drawWrappedRichText(ctx, [{ text: 'a', font: { ...font(11, 'Tall') } }, { text: '\nb' }] as never, own, geom, 1, 1);
    expect(drawn[1]!.y - drawn[0]!.y).toBeCloseTo(2 * 44 / 3);
  });
});
