/** Data bars and icon sets of conditional formats. */
import { hexToRgba, PT_TO_PX } from '@silurus/ooxml-core';
import { interpolateHex, type CfResult } from '../conditional-format.js';
import type { CellXf } from '../types.js';

/**
 * Paint the data bar of a cell, and its axis. A bar is a horizontal gradient unless
 * `x14:dataBar@gradient="0"` makes it one flat colour. The gradient runs from
 * the bar colour itself to that colour at 15 % over white, and hides the fill
 * of the cell: a Windows Excel PDF of the demo workbook gives 100 % and 15 %
 * at the ends of bars of five lengths, over white and over tinted rows alike.
 * The axis has a pixel of its own, between the bars of its two sides.
 */
export function paintDataBar(
  ctx: CanvasRenderingContext2D,
  bar: CfResult['dataBar'],
  cellX: number, cellY: number, cellW: number, cellH: number,
): void {
  if (!bar) return;
  const inset = 2;
  const room = cellW - inset * 2;
  const axisSide = bar.axis !== undefined && bar.start + bar.ratio / 2 > bar.axis ? 1 : 0;
  if (bar.axis !== undefined && room > 0) {
    const x = cellX + inset + room * bar.axis + 0.5;
    ctx.save();
    ctx.beginPath();
    ctx.setLineDash([3, 1]);
    ctx.lineWidth = 1;
    ctx.strokeStyle = hexToRgba(bar.axisColor!);
    ctx.moveTo(x, cellY);
    ctx.lineTo(x, cellY + cellH);
    ctx.stroke();
    ctx.restore();
  }
  const { color } = bar;
  const x = cellX + inset + room * bar.start + axisSide;
  const y = cellY + inset;
  const w = room * bar.ratio - axisSide;
  const h = cellH - inset * 2;
  if (w <= 0 || h <= 0) return;
  if (bar.gradient) {
    const grad = bar.leftward ? ctx.createLinearGradient(x + w, y, x, y) : ctx.createLinearGradient(x, y, x + w, y);
    grad.addColorStop(0, hexToRgba(color));
    grad.addColorStop(1, interpolateHex('#FFFFFF', color, 0.15));
    ctx.fillStyle = grad;
  } else {
    ctx.fillStyle = hexToRgba(color);
  }
  ctx.fillRect(x, y, w, h);
  if (bar.border && w > 1 && h > 1) {
    ctx.save();
    ctx.setLineDash([]);
    ctx.lineWidth = 1;
    ctx.strokeStyle = hexToRgba(bar.border);
    ctx.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1);
    ctx.restore();
  }
}

/** The width a conditional-format icon takes at the left of its cell, or 0
 *  without an icon. Every measurement and both paint paths of a cell reserve
 *  it. It is the side of the icon square alone: beside an 11 pt icon of 16 px a
 *  number needs 16 px more in Windows Excel's PDF (15 px on its screen), and a
 *  left-aligned one starts at its usual padding from there. The square is one
 *  point larger than the font of the cell, whatever the size of the cell: the
 *  PDFs give 9, 12 and 17 pt for 8, 11 and 16 pt in rows of 15, 24 and 40 pt.
 *  `scale` is that of the cell. */
export function cellIconPad(icon: CfResult['iconSet'], fontSize: number, scale: number): number {
  return icon ? (fontSize + 1) * PT_TO_PX * scale : 0;
}

/** Paints the icon of a cell inside the cell's rectangle: at the left, or where
 *  `xf` puts it in a cell that shows the icon alone (`alone`), 2 px from the
 *  edge. General is left there. Up and down it goes with the text (the same
 *  PDFs). */
export function paintCellIcon(
  ctx: CanvasRenderingContext2D, icon: CfResult['iconSet'], x: number, y: number, cellW: number, cellH: number,
  size: number, xf: Pick<CellXf, 'alignH' | 'alignV'>, alone = false,
): void {
  if (!icon) return;
  ctx.save();
  ctx.beginPath();
  ctx.rect(x, y, cellW, cellH);
  ctx.clip();
  const align = alone ? xf.alignH : 'left';
  const left = align === 'right' ? cellW - size - 2 : align === 'center' ? (cellW - size) / 2 : 2;
  const alignV = xf.alignV ?? 'bottom';
  const top = alignV === 'bottom' ? cellH - size - 2 : alignV === 'center' ? (cellH - size) / 2 : 2;
  drawCfIcon(ctx, icon.name, icon.index, x + left, y + top, size);
  ctx.restore();
}

// The icons of ST_IconSetType (ECMA-376 §18.18.42) and of the sets of Excel
// 2010 (3Stars, 3Triangles, 5Boxes) in simple shapes on a 24 x 24 grid; the
// standard names only their meaning. The colours are those of a Windows Excel
// PDF of all sets, which gives every shape an edge in a darker shade.
const RED = '#D65532';
const YELLOW = '#EAC282';
const GREEN = '#68A490';
const ARROW_GRAY = '#808080';
const DISC_GRAY = '#B1B1B1';
const POLE = '#727272';
const BLACK = '#505050';
const PINK = '#EDB2A3';
const PALE = '#B3B3B3';
const BLUE = '#4A7DB1';
const WHITE = '#FFFFFF';
const EDGES: Record<string, string> = {
  [RED]: '#9E381C', [YELLOW]: '#A4802B', [GREEN]: '#326F5B', [ARROW_GRAY]: '#646262', [DISC_GRAY]: '#878787',
  [BLACK]: '#303030', [PINK]: '#C49284', [PALE]: POLE, [BLUE]: '#335F8C', [WHITE]: POLE,
};
const UP_ARROW = [12, 1, 21, 10, 21, 17, 15, 11, 15, 23, 9, 23, 9, 11, 3, 17, 3, 10];
const ARROW_TURNS: Record<number, number[]> = { 3: [4, 2, 0], 4: [4, 3, 1, 0], 5: [4, 3, 2, 1, 0] };
const CROSS = [1, 5, 5, 1, 12, 8, 19, 1, 23, 5, 16, 12, 23, 19, 19, 23, 12, 16, 5, 23, 1, 19, 8, 12];
const CHECK = [1, 12, 4.5, 9, 9.5, 14, 18.5, 2.5, 22.5, 5.5, 10, 21.5];
const STAR = Array.from({ length: 10 }, (_, i) => {
  const [angle, radius] = [i * Math.PI / 5, i % 2 ? 4.8 : 11.5];
  return [12 + radius * Math.sin(angle), 12.7 - radius * Math.cos(angle)];
}).flat();

function drawCfIcon(ctx: CanvasRenderingContext2D, name: string, index: number, x: number, y: number, size: number): void {
  if (name === 'NoIcons') return;
  const count = Number(name[0]) || 3;
  const color = name === '4RedToBlack' ? [BLACK, DISC_GRAY, PINK, RED][index]
    : name === '4TrafficLights' ? [BLACK, RED, YELLOW, GREEN][index]
      : index === 0 ? RED : index === count - 1 ? GREEN : YELLOW;
  const paint = (fill: string, edge: string | undefined = EDGES[fill]) => {
    ctx.fillStyle = fill;
    ctx.fill();
    if (!edge) return;
    ctx.strokeStyle = edge;
    ctx.stroke();
  };
  const polygon = (fill: string, points: readonly number[], edge?: string) => {
    ctx.beginPath();
    for (let i = 0; i < points.length; i += 2) {
      if (i) ctx.lineTo(points[i], points[i + 1]);
      else ctx.moveTo(points[0], points[1]);
    }
    ctx.closePath();
    paint(fill, edge);
  };
  /** A disc, or the first `part` of one clockwise from the top. */
  const disc = (fill: string, radius = 11, part = 1, cy = 12) => {
    ctx.beginPath();
    if (part < 1) ctx.moveTo(12, cy);
    ctx.arc(12, cy, radius, -Math.PI / 2, (part * 2 - 0.5) * Math.PI);
    ctx.closePath();
    paint(fill);
  };
  const box = (fill: string, left: number, top: number, w: number, h: number, edge?: string) =>
    polygon(fill, [left, top, left + w, top, left + w, top + h, left, top + h], edge);
  ctx.save();
  ctx.translate(x, y);
  ctx.scale(size / 24, size / 24);
  ctx.lineWidth = 1;
  if (name.includes('Arrows')) {
    ctx.translate(12, 12);
    ctx.rotate((ARROW_TURNS[count]?.[index] ?? 0) * Math.PI / 4);
    ctx.translate(-12, -12);
    polygon(name.endsWith('Gray') ? ARROW_GRAY : color, UP_ARROW);
  } else if (name === '3Triangles') {
    if (index === 1) box(color, 1, 8, 22, 8);
    else polygon(color, index ? [12, 5, 23, 18, 1, 18] : [1, 6, 23, 6, 12, 19]);
  } else if (name === '3Flags') {
    box(POLE, 5, 1, 2, 22, '');
    polygon(color, [8.5, 1.5, 20, 7.5, 8.5, 13.5]);
  } else if (name === '3Signs' && index < 2) {
    polygon(color, index ? [12, 2.5, 23, 21.5, 1, 21.5] : [12, 1, 23, 12, 12, 23, 1, 12]);
  } else if (name === '3Symbols2') {
    if (index === 1) {
      polygon(color, [8.5, 1, 14.5, 1, 13.5, 16.5, 9.5, 16.5]);
      disc(color, 2.5, 1, 20.5);
    } else polygon(color, index ? CHECK : CROSS);
  } else if (name === '3Symbols') {
    disc(color);
    if (index === 1) {
      box(WHITE, 11, 5, 2, 9.5, '');
      box(WHITE, 11, 17, 2, 2, '');
    } else {
      ctx.translate(6, 6);
      ctx.scale(0.5, 0.5);
      polygon(WHITE, index ? CHECK : CROSS, '');
    }
  } else if (name.endsWith('Rating')) {
    const filled = count === 4 ? index + 1 : index;
    for (let i = 0; i < 4; i++) box(i < filled ? BLUE : PALE, 1 + i * 5.5, 13.5 - i * 4, 5.5, 9.5 + i * 4);
  } else if (name === '5Quarters') {
    disc(WHITE);
    if (index) disc(BLACK, 11, index / 4);
  } else if (name === '3Stars') {
    polygon(index === 2 ? YELLOW : WHITE, STAR);
    if (index === 1) polygon(YELLOW, [...STAR.slice(10), STAR[0], STAR[1]]);
  } else if (name === '5Boxes') {
    // Filled from the lower left corner, row by row.
    for (let i = 0; i < 4; i++) box(i < index ? BLUE : PALE, 1 + i % 2 * 11, i < 2 ? 12 : 1, 11, 11);
  } else {
    if (name === '3TrafficLights2') box(BLACK, 1, 1, 22, 22);
    disc(color, name === '3TrafficLights2' ? 7 : 11);
  }
  ctx.restore();
}
