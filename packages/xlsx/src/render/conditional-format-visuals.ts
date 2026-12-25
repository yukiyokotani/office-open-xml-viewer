/** Data bars and icon sets of conditional formats. */
import { hexToRgba } from '@silurus/ooxml-core';
import { interpolateHex, type CfResult } from '../conditional-format.js';

/**
 * Fill a data-bar rectangle. A bar is a horizontal gradient unless
 * `x14:dataBar@gradient="0"` makes it one flat colour. The gradient runs from
 * the bar colour itself to that colour at 15 % over white, and hides the fill
 * of the cell: a Windows Excel PDF of the demo workbook gives 100 % and 15 %
 * at the ends of bars of five lengths, over white and over tinted rows alike.
 */
export function fillDataBar(
  ctx: CanvasRenderingContext2D,
  color: string,
  x: number, y: number, w: number, h: number,
  gradient: boolean,
): void {
  if (w <= 0 || h <= 0) return;
  if (gradient) {
    const grad = ctx.createLinearGradient(x, y, x + w, y);
    grad.addColorStop(0, hexToRgba(color));
    grad.addColorStop(1, interpolateHex('#FFFFFF', color, 0.15));
    ctx.fillStyle = grad;
  } else {
    ctx.fillStyle = hexToRgba(color);
  }
  ctx.fillRect(x, y, w, h);
}

/** The width a conditional-format icon takes at the left of its cell (the
 *  icon square with a 2 px margin on each side), or 0 without an icon. Every
 *  measurement and both paint paths of a cell reserve it. */
export function cellIconPad(icon: CfResult['iconSet'], cellW: number, cellH: number): number {
  return icon ? Math.max(8, Math.round(Math.min(cellW, cellH) * 0.55)) + 4 : 0;
}

/** Paints the icon of a cell inside the cell's rectangle: at the left, or where
 *  `align` puts the content of a cell that shows the icon alone. */
export function paintCellIcon(
  ctx: CanvasRenderingContext2D, icon: CfResult['iconSet'], x: number, y: number, cellW: number, cellH: number,
  align = 'left',
): void {
  const size = cellIconPad(icon, cellW, cellH) - 4;
  if (!icon || size <= 0) return;
  ctx.save();
  ctx.beginPath();
  ctx.rect(x, y, cellW, cellH);
  ctx.clip();
  const room = cellW - size - 4;
  const left = align === 'right' ? room : align === 'center' ? room / 2 : 0;
  drawCfIcon(ctx, icon.name, icon.index, x + 2 + left, y + (cellH - size) / 2, size);
  ctx.restore();
}

const ICON_COLORS_3 = ['#FF0000', '#FFFF00', '#00B050'];
const ICON_COLORS_4 = ['#FF0000', '#FF6600', '#FFFF00', '#00B050'];
const ICON_COLORS_5 = ['#FF0000', '#FF6600', '#FFFF00', '#92D050', '#00B050'];

function drawCfIcon(ctx: CanvasRenderingContext2D, name: string, index: number, x: number, y: number, sz: number): void {
  if (name === 'NoIcons') return;
  const safeName = name || '3TrafficLights1';
  const nIcons = parseInt(safeName[0]) || 3;
  const palette = nIcons === 5 ? ICON_COLORS_5 : nIcons === 4 ? ICON_COLORS_4 : ICON_COLORS_3;
  const color = palette[Math.max(0, Math.min(index, palette.length - 1))];
  ctx.save();
  ctx.fillStyle = color;
  if (safeName.includes('Arrow')) {
    const half = sz / 2;
    ctx.beginPath();
    if (index === nIcons - 1) {
      ctx.moveTo(x + half, y); ctx.lineTo(x + sz, y + sz); ctx.lineTo(x, y + sz);
    } else if (index === 0) {
      ctx.moveTo(x, y); ctx.lineTo(x + sz, y); ctx.lineTo(x + half, y + sz);
    } else {
      ctx.moveTo(x, y + sz * 0.3); ctx.lineTo(x + sz, y + half); ctx.lineTo(x, y + sz * 0.7);
    }
    ctx.closePath();
    ctx.fill();
  } else if (safeName === '3Signs' && index < 2) {
    // ECMA-376 §18.18.42 3Signs: Excel draws a red diamond, a yellow
    // triangle and a green circle (observed in Excel's PDF output).
    ctx.beginPath();
    if (index === 0) {
      ctx.moveTo(x + sz / 2, y); ctx.lineTo(x + sz, y + sz / 2);
      ctx.lineTo(x + sz / 2, y + sz); ctx.lineTo(x, y + sz / 2);
    } else {
      ctx.moveTo(x + sz / 2, y); ctx.lineTo(x + sz, y + sz); ctx.lineTo(x, y + sz);
    }
    ctx.closePath();
    ctx.fill();
  } else if (safeName.includes('Flag')) {
    ctx.beginPath();
    ctx.moveTo(x, y); ctx.lineTo(x + sz, y); ctx.lineTo(x, y + sz);
    ctx.closePath();
    ctx.fill();
  } else {
    ctx.beginPath();
    ctx.arc(x + sz / 2, y + sz / 2, sz / 2, 0, Math.PI * 2);
    ctx.fill();
  }
  ctx.restore();
}
