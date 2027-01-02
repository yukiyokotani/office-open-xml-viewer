/** Slicers anchored to the worksheet. */
import { type CjkLang, EMU_PER_PX, isSymbolFontFamily } from '@silurus/ooxml-core';
import type { Worksheet, CellFont, SlicerItem, SlicerStyle, SlicerElementStyle } from '../types.js';
import { symbolPaint, type SymbolPaint } from '../symbol-paint.js';
import type { GridAxisGeometry } from '../internal/grid-axis-geometry.js';
import {
  themeCellFontByContext, symbolOracle, contextScoped, cachedThemeCellFont, cellFontFamilies,
  SYMBOL_UNICODE_FAMILIES,
} from './cell-fonts.js';
import { sheetAnchoredRectX, sheetXForCol, sheetYForRow } from './sheet-position.js';

// ── renderSlicers ───────────────────────────────────────────────────────────
//
// Office 2010+ pivot / table slicer. We don't own a slicer engine, so this
// renders a static button bank: header with the slicer caption, then one
// button per saved item using the selection flags from the slicerCache. The
// visual language (pale blue outline, white "selected" buttons on a darker
// background, gray "deselected" buttons) intentionally mirrors Excel's
// default slicer style. Custom styles resolve from the workbook's standard
// table-style dxfs (frame/header) plus x14 slicer-style dxfs (item states).

// Text of a slicer style element without a font (§18.8.40 dxf; a built-in or
// absent style) paints in the workbook's default font, `<fonts>[0]`, as a
// cell font naming no face does: SpreadsheetML names no other slicer face,
// and the application's own slicer faces are not document data. The library's
// default size and weight for that text are drawing policy.
const SLICER_HEADER_FONT = { weight: 600, sizePx: 12 } as const;
const SLICER_ITEM_FONT   = { weight: 400, sizePx: 11 } as const;
const SLICER_BG           = '#FFFFFF';
const SLICER_BORDER       = '#BFBFBF';
const SLICER_HEADER_BG    = '#F2F2F2';
const SLICER_HEADER_FG    = '#404040';
const SLICER_ITEM_SEL_BG  = '#FFFFFF';
const SLICER_ITEM_SEL_FG  = '#000000';
const SLICER_ITEM_SEL_BD  = '#A5A5A5';
const SLICER_ITEM_OFF_BG  = '#E7E6E6';
const SLICER_ITEM_OFF_FG  = '#A6A6A6';
const SLICER_ITEM_OFF_BD  = '#C6C6C6';

export function renderSlicers(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  cs: number,
  startRow: number,
  startCol: number,
  scrollOffsetX: number,
  scrollOffsetY: number,
  scrollAreaX: number,
  scrollAreaY: number,
  scrollAreaW: number,
  scrollAreaH: number,
  rtl: boolean,
  canvasW: number,
  cjkFallback?: CjkLang,
): void {
  if (scrollAreaW <= 0 || scrollAreaH <= 0) return;
  const slicers = ws.slicers;
  if (!slicers) return;

  const scrollOriginSheetX = sheetXForCol(colAxis, startCol);
  const scrollOriginSheetY = sheetYForRow(rowAxis, startRow);
  const clipX = sheetAnchoredRectX(scrollAreaX, scrollAreaW, canvasW, rtl);

  for (const anchor of slicers) {
    const fromCol1 = anchor.fromCol + 1;
    const fromRow1 = anchor.fromRow + 1;
    const toCol1   = anchor.toCol   + 1;
    const toRow1   = anchor.toRow   + 1;

    const shX1 = sheetXForCol(colAxis, fromCol1) + (anchor.fromColOff * cs) / EMU_PER_PX;
    const shY1 = sheetYForRow(rowAxis, fromRow1) + (anchor.fromRowOff * cs) / EMU_PER_PX;
    const shX2 = sheetXForCol(colAxis, toCol1) + (anchor.toColOff * cs) / EMU_PER_PX;
    const shY2 = sheetYForRow(rowAxis, toRow1) + (anchor.toRowOff * cs) / EMU_PER_PX;

    const w = shX2 - shX1;
    const h = shY2 - shY1;
    if (w <= 0 || h <= 0) continue;

    const logicalX = scrollAreaX + (shX1 - scrollOriginSheetX) - scrollOffsetX;
    const x = sheetAnchoredRectX(logicalX, w, canvasW, rtl);
    const y = scrollAreaY + (shY1 - scrollOriginSheetY) - scrollOffsetY;

    if (x + w <= clipX || x >= clipX + scrollAreaW) continue;
    if (y + h <= scrollAreaY || y >= scrollAreaY + scrollAreaH) continue;

    ctx.save();
    ctx.beginPath();
    ctx.rect(clipX, scrollAreaY, scrollAreaW, scrollAreaH);
    ctx.clip();

    drawSlicerFrame(ctx, anchor.caption, anchor.items, x, y, w, h, cs, anchor.style, cjkFallback);

    ctx.restore();
  }
}

export function drawSlicerFrame(
  ctx: CanvasRenderingContext2D,
  caption: string,
  items: SlicerItem[],
  x: number,
  y: number,
  w: number,
  h: number,
  cs: number,
  style?: SlicerStyle,
  cjkFallback?: CjkLang,
): void {
  const custom = style != null;
  // Outer frame. For a custom style, an absent border/fill contributes no
  // formatting (§18.5.1.2); do not invent the fallback gray hairline.
  ctx.fillStyle = style?.whole?.fillColor ?? SLICER_BG;
  ctx.fillRect(x, y, w, h);
  const outerBorder = custom ? style.whole?.borderColor : SLICER_BORDER;
  if (outerBorder) {
    ctx.strokeStyle = outerBorder;
    ctx.lineWidth = 1;
    ctx.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1);
  }

  // Header band with caption.
  const headerH = Math.max(20 * cs, 14);
  const headerFill = custom ? style.header?.fillColor : SLICER_HEADER_BG;
  if (headerFill) {
    ctx.fillStyle = headerFill;
    ctx.fillRect(x + 1, y + 1, w - 2, headerH);
  }
  ctx.fillStyle = style?.header?.fontColor ?? SLICER_HEADER_FG;
  ctx.font = slicerFont(ctx, style?.header, SLICER_HEADER_FONT, cs, caption, cjkFallback);
  const captionPaint = slicerSymbolPaint(ctx, style?.header, SLICER_HEADER_FONT, cs, caption);
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'left';
  const headerPad = 6 * cs;
  drawClippedText(ctx, caption, x + headerPad, y + headerH / 2 + 1, w - 2 * headerPad, captionPaint);

  // Item buttons. Items expand to fill the available height (up to a
  // minimum button size) and are clipped by the slicer rect. We don't
  // implement scroll arrows because this renderer is non-interactive.
  if (items.length === 0) return;
  const gap = Math.max(1, Math.round(2 * cs));
  const innerPad = 4 * cs;
  const listX = x + innerPad;
  const listY = y + headerH + innerPad;
  const listW = w - 2 * innerPad;
  const listH = h - headerH - 2 * innerPad;
  if (listW <= 0 || listH <= 0) return;

  // Prefer Excel's rough row height (~20 sheet-px) but compress if the
  // slicer is shallow so at least the first items fit.
  const preferredItemH = Math.max(18 * cs, 16);
  const maxVisibleByH = Math.max(1, Math.floor((listH + gap) / (preferredItemH + gap)));
  const visible = Math.min(items.length, maxVisibleByH);
  const itemH = Math.min(preferredItemH, (listH - gap * (visible - 1)) / visible);
  if (itemH <= 0) return;

  const itemPad = 8 * cs;
  for (let i = 0; i < visible; i++) {
    const item = items[i];
    const iy = listY + i * (itemH + gap);
    const selected = item.selected;
    const itemStyle = selected
      ? style?.selectedItemWithData
      : style?.unselectedItemWithData;
    const fill = itemStyle?.fillColor ??
      (selected ? SLICER_ITEM_SEL_BG : SLICER_ITEM_OFF_BG);
    const border = custom
      ? itemStyle?.borderColor
      : (selected ? SLICER_ITEM_SEL_BD : SLICER_ITEM_OFF_BD);
    ctx.fillStyle = fill;
    if (custom) {
      roundedRectPath(ctx, listX, iy, listW, itemH, Math.min(4 * cs, itemH / 4));
      ctx.fill();
      if (border) {
        ctx.strokeStyle = border;
        ctx.lineWidth = 1;
        ctx.stroke();
      }
    } else {
      ctx.fillRect(listX, iy, listW, itemH);
      if (border) {
        ctx.strokeStyle = border;
        ctx.lineWidth = 1;
        ctx.strokeRect(listX + 0.5, iy + 0.5, listW - 1, itemH - 1);
      }
    }
    ctx.font = slicerFont(ctx, itemStyle, SLICER_ITEM_FONT, cs, item.name, cjkFallback);
    const itemPaint = slicerSymbolPaint(ctx, itemStyle, SLICER_ITEM_FONT, cs, item.name);
    ctx.fillStyle = itemStyle?.fontColor ??
      (selected ? SLICER_ITEM_SEL_FG : SLICER_ITEM_OFF_FG);
    drawClippedText(ctx, item.name, listX + itemPad, iy + itemH / 2 + 1, listW - 2 * itemPad, itemPaint);
  }
}

function roundedRectPath(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  radius: number,
): void {
  const r = Math.max(0, Math.min(radius, w / 2, h / 2));
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.lineTo(x + w - r, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + r);
  ctx.lineTo(x + w, y + h - r);
  ctx.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
  ctx.lineTo(x + r, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - r);
  ctx.lineTo(x, y + r);
  ctx.quadraticCurveTo(x, y, x + r, y);
  ctx.closePath();
}

/** A slicer label in an authored symbol-encoded face (§18.8.22 font names in
 *  the slicer style's dxfs) as it paints (symbol-paint.ts): its stretches,
 *  each with the Canvas font it paints in (the context's current font, from
 *  slicerFont, or the Unicode fallback face). */
interface SlicerPaint {
  readonly paint: SymbolPaint['paint'];
  readonly segments: readonly { readonly authored: string; readonly font: string }[];
}

function slicerSymbolPaint(
  ctx: CanvasRenderingContext2D, style: SlicerElementStyle | undefined,
  fallback: typeof SLICER_HEADER_FONT | typeof SLICER_ITEM_FONT, cs: number, text: string,
): SlicerPaint {
  const kept = ctx.font;
  // The face the label paints with (slicerFont): the authored one, or with
  // none the workbook default font.
  const family = slicerFaceFamily(ctx, style);
  if (!family || !isSymbolFontFamily(family)) {
    return { paint: (value) => value, segments: [{ authored: text, font: kept }] };
  }
  const painted = symbolPaint(symbolOracle(ctx), text, family, kept,
    () => slicerFont(ctx, { ...style, fontSize: 24 }, fallback, 1, '', undefined, true));
  const unicode = slicerFont(ctx, style, fallback, cs, text, undefined, true);
  return {
    paint: painted.paint,
    segments: painted.segments.map((segment) => ({ authored: segment.authored, font: segment.unicode ? unicode : kept })),
  };
}

/** The family slicer text in `style` paints with: its own face, or with none
 *  the workbook default font's (as {@link cellFontFamilies} selects it). */
function slicerFaceFamily(ctx: CanvasRenderingContext2D, style: SlicerElementStyle | undefined): string | null {
  return cachedThemeCellFont(slicerCellFont(style, SLICER_ITEM_FONT), themeCellFontByContext.get(ctx)).family ?? null;
}

/** The cell font slicer text in `style` paints as (slicerFont). */
function slicerCellFont(
  style: SlicerElementStyle | undefined,
  fallback: { readonly weight: number; readonly sizePx: number },
): CellFont {
  const weightValue = style ? (style.fontBold ? 700 : 400) : fallback.weight;
  return {
    name: style?.fontFamily ?? null, bold: weightValue >= 700, italic: false,
    underline: false, strike: false, size: style?.fontSize ?? fallback.sizePx, color: null,
  };
}

function slicerFont(
  ctx: CanvasRenderingContext2D,
  style: SlicerElementStyle | undefined,
  fallback: { readonly weight: number; readonly sizePx: number },
  cs: number,
  text: string,
  cjkFallback?: CjkLang,
  symbolUnicode = false,
): string {
  const size = Math.round((style ? style.fontSize ?? 11 : fallback.sizePx) * cs);
  const weightValue = style ? (style.fontBold ? 700 : 400) : fallback.weight;
  const weight = !style ? (weightValue === 400 ? '' : `${weightValue} `) : style.fontBold ? 'bold ' : '';
  if (symbolUnicode) return `${weight}${size}px ${contextScoped(ctx, SYMBOL_UNICODE_FAMILIES)}`;
  // An authored slicer face, or with none the workbook default font, takes
  // the stack a cell font takes (its loaded substitute, script fallbacks and
  // class from its own records), so no named face is chosen in its place.
  return `${weight}${size}px ${cellFontFamilies(ctx, slicerCellFont(style, fallback), cjkFallback, text)}`;
}

function drawClippedText(
  ctx: CanvasRenderingContext2D,
  text: string,
  x: number,
  y: number,
  maxWidth: number,
  painted: SlicerPaint = { paint: (value) => value, segments: [{ authored: text, font: ctx.font }] },
): void {
  if (maxWidth <= 0) return;
  // Clipped on the authored code points; measured and painted stretch by
  // stretch in their painted form and font, the ellipsis in the font of the
  // stretch it follows. Full stretches are painted and measured once, and a
  // candidate prefix measures only its last, partial stretch.
  const stretches = painted.segments.map((segment) => ({ chars: [...segment.authored], font: segment.font }));
  const measure = (value: string, font: string) => {
    ctx.font = font;
    return ctx.measureText(value).width;
  };
  const fullText = stretches.map((stretch) => painted.paint(stretch.chars.join('')));
  /** Widths of the full stretches before each stretch, filled on demand. */
  const before: number[] = [0];
  const widthBefore = (index: number) => {
    for (let i = before.length; i <= index; i++) before[i] = before[i - 1]! + measure(fullText[i - 1]!, stretches[i - 1]!.font);
    return before[index]!;
  };
  /** The stretch holding authored code point `count - 1`, and how many of
   *  its code points the first `count` take. */
  const starts: number[] = [];
  stretches.reduce((sum, stretch) => { starts.push(sum); return sum + stretch.chars.length; }, 0);
  const locate = (count: number): { index: number; take: number } => {
    // The last stretch starting before code point `count` (binary search).
    let low = 0;
    let high = stretches.length - 1;
    while (low < high) {
      const mid = (low + high + 1) >> 1;
      if (starts[mid]! < count) low = mid;
      else high = mid - 1;
    }
    return { index: low, take: count - starts[low]! };
  };
  const tailOf = (index: number, take: number, ellipsis: string) => (take === stretches[index]!.chars.length
    ? fullText[index]! : painted.paint(stretches[index]!.chars.slice(0, take).join(''))) + ellipsis;
  /** Width of the first `count` code points plus `ellipsis`: one partial
   *  stretch measured, the full ones before it from the cache. */
  const widthOf = (count: number, ellipsis: string) => {
    const { index, take } = locate(count);
    return widthBefore(index) + measure(tailOf(index, take, ellipsis), stretches[index]!.font);
  };
  const partsOf = (count: number, ellipsis: string) => {
    const { index, take } = locate(count);
    return [...stretches.slice(0, index).map((full, i) => ({ text: fullText[i]!, font: full.font })),
      { text: tailOf(index, take, ellipsis), font: stretches[index]!.font }];
  };
  const chars = stretches.reduce((sum, stretch) => sum + stretch.chars.length, 0);
  if (stretches.length === 0 || chars === 0) return;
  let parts = partsOf(chars, '');
  if (widthOf(chars, '') > maxWidth) {
    let count = chars;
    while (count > 0 && widthOf(count, '…') > maxWidth) count--;
    parts = count > 0 ? partsOf(count, '…') : [];
  }
  let pen = x;
  for (const part of parts) {
    ctx.font = part.font;
    ctx.fillText(part.text, pen, y);
    pen += ctx.measureText(part.text).width;
  }
}
