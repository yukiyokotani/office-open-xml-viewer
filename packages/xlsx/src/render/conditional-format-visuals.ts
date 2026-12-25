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

// The icons of ST_IconSetType (ECMA-376 §18.18.42) and of the sets of Excel
// 2010 (3Stars, 3Triangles, 5Boxes) in simple shapes on a 16 x 16 grid; the
// standard names only their meaning.
const RED = '#D65532';
const YELLOW = '#EAC282';
const GREEN = '#68A490';
const GRAY = '#737373';
const BLACK = '#404040';
const PINK = '#F4B6A4';
const PALE = '#D9D9D9';
const BLUE = '#4F76B5';
const UP_ARROW = [8, 1, 15, 8, 11, 8, 11, 15, 5, 15, 5, 8, 1, 8];
const ARROW_TURNS: Record<number, number[]> = { 3: [4, 2, 0], 4: [4, 3, 1, 0], 5: [4, 3, 2, 1, 0] };
const CROSS = [3, 5, 5, 3, 8, 6, 11, 3, 13, 5, 10, 8, 13, 11, 11, 13, 8, 10, 5, 13, 3, 11, 6, 8];
const CHECK = [2, 9, 4, 7, 7, 10, 12, 3, 14, 5, 7, 14];
const STAR = Array.from({ length: 10 }, (_, i) => {
  const [angle, radius] = [i * Math.PI / 5, i % 2 ? 3.2 : 7.8];
  return [8 + radius * Math.sin(angle), 8.5 - radius * Math.cos(angle)];
}).flat();

function drawCfIcon(ctx: CanvasRenderingContext2D, name: string, index: number, x: number, y: number, size: number): void {
  if (name === 'NoIcons') return;
  const count = Number(name[0]) || 3;
  const color = name === '4RedToBlack' ? [BLACK, GRAY, PINK, RED][index]
    : name === '4TrafficLights' ? [BLACK, RED, YELLOW, GREEN][index]
      : index === 0 ? RED : index === count - 1 ? GREEN : YELLOW;
  const polygon = (fill: string, points: readonly number[]) => {
    ctx.fillStyle = fill;
    ctx.beginPath();
    for (let i = 0; i < points.length; i += 2) {
      if (i) ctx.lineTo(points[i], points[i + 1]);
      else ctx.moveTo(points[0], points[1]);
    }
    ctx.closePath();
    ctx.fill();
  };
  /** A disc, or the first `part` of one clockwise from the top. */
  const disc = (fill: string, radius = 7, part = 1) => {
    ctx.fillStyle = fill;
    ctx.beginPath();
    if (part < 1) ctx.moveTo(8, 8);
    ctx.arc(8, 8, radius, -Math.PI / 2, (part * 2 - 0.5) * Math.PI);
    ctx.fill();
  };
  const box = (fill: string, left: number, top: number, w: number, h: number) => {
    ctx.fillStyle = fill;
    ctx.fillRect(left, top, w, h);
  };
  const exclamation = (fill: string, top: number) => { box(fill, 7, top, 2, 5); box(fill, 7, top + 6, 2, 2); };
  ctx.save();
  ctx.translate(x, y);
  ctx.scale(size / 16, size / 16);
  if (name.includes('Arrows')) {
    ctx.translate(8, 8);
    ctx.rotate((ARROW_TURNS[count]?.[index] ?? 0) * Math.PI / 4);
    ctx.translate(-8, -8);
    polygon(name.endsWith('Gray') ? GRAY : color, UP_ARROW);
  } else if (name === '3Triangles') {
    if (index === 1) box(color, 1, 6, 14, 4);
    else polygon(color, index ? [8, 3, 15, 13, 1, 13] : [1, 3, 15, 3, 8, 13]);
  } else if (name === '3Flags') {
    box(GRAY, 2, 1, 1.5, 14);
    polygon(color, [3.5, 1, 14, 5.5, 3.5, 10]);
  } else if (name === '3Signs' && index < 2) {
    polygon(color, index ? [8, 1, 15, 15, 1, 15] : [8, 0.5, 15.5, 8, 8, 15.5, 0.5, 8]);
  } else if (name.startsWith('3Symbols')) {
    const bare = name.endsWith('2');
    const ink = bare ? color : '#FFFFFF';
    if (!bare) disc(color, 8);
    if (index === 1) exclamation(ink, 4);
    else polygon(ink, index ? CHECK : CROSS);
  } else if (name.endsWith('Rating')) {
    const filled = count === 4 ? index + 1 : index;
    for (let i = 0; i < 4; i++) box(i < filled ? BLUE : PALE, 1 + i * 3.75, 11 - i * 3, 2.75, 4 + i * 3);
  } else if (name === '5Quarters') {
    disc(BLACK);
    disc('#FFFFFF', 6);
    disc(BLACK, 6, index / 4);
  } else if (name === '3Stars') {
    polygon(index === 2 ? YELLOW : PALE, STAR);
    if (index === 1) polygon(YELLOW, [...STAR.slice(10), STAR[0], STAR[1]]);
  } else if (name === '5Boxes') {
    // Filled from the lower left corner, clockwise.
    [[1, 8.5], [1, 1], [8.5, 1], [8.5, 8.5]].forEach(([left, top], i) => box(i < index ? BLUE : PALE, left, top, 6.5, 6.5));
  } else {
    if (name === '3TrafficLights2') box(BLACK, 0, 0, 16, 16);
    disc(color, name === '3TrafficLights2' ? 6 : 7);
  }
  ctx.restore();
}
