// Outer category levels beside a vertical category axis.
import { elideToWidth } from '../text-elide.js';
import { wrapMeasuredText } from './axis.js';

interface LevelGroup { start: number; end: number; lines: string[] }

/** The outer levels, the one beside the innermost labels first. */
export interface SideCategoryLevels {
  columns: { widthPx: number; groups: LevelGroup[] }[];
  widthPx: number;
}

/** The columns that outer category levels take beside the labels of horizontal
 *  bars, in the current font. ECMA-376 leaves them to the application
 *  (§21.2.2.102). In Excel each level has a column of its own, as wide as its
 *  tallest label and the distance of labels from an axis. The labels are turned
 *  and centred on their group, whose height they are broken to, inside a word
 *  if need be. `maxPx` for all columns is ours: controls show whole labels in
 *  two fifths of the width of a chart, and none with wider ones. */
export function planSideCategoryLevels(
  ctx: CanvasRenderingContext2D, levels: readonly (readonly string[])[], count: number,
  slotPx: number, lineHeightPx: number, gapPx: number, maxPx: number,
): SideCategoryLevels {
  const outer = levels.slice(1);
  const maxLines = Math.max(1, Math.floor((maxPx / outer.length - gapPx) / lineHeightPx));
  const columns = outer.map(level => {
    const starts = level.slice(0, count).flatMap((label, index) => index === 0 || label ? [index] : []);
    const groups = starts.map((start, index): LevelGroup => {
      const end = starts[index + 1] ?? count;
      const roomPx = Math.max(1, (end - start) * slotPx);
      const lines = level[start] ? wrapMeasuredText(ctx, level[start], roomPx) : [];
      if (lines.length > maxLines) {
        lines.push(elideToWidth(ctx, lines.splice(maxLines - 1).join(' '), roomPx));
      }
      return { start, end, lines };
    });
    return { widthPx: Math.max(1, ...groups.map(group => group.lines.length)) * lineHeightPx + gapPx, groups };
  });
  return { columns, widthPx: columns.reduce((sum, column) => sum + column.widthPx, 0) };
}

/** Paints the labels of the outer levels and, with `rule`, the lines between the
 *  categories. A line runs from the axis through the columns of the levels that
 *  change there. `innerX` is where the innermost labels end, `yAt` the place of
 *  a category boundary. */
export function drawSideCategoryLevels(
  ctx: CanvasRenderingContext2D, plan: SideCategoryLevels, count: number,
  innerX: number, right: boolean, yAt: (boundary: number) => number,
  lineHeightPx: number, gapPx: number, rule: { startX: (boundary: number) => number } | null,
): void {
  const ends = new Array<number>(count + 1).fill(innerX);
  let nearX = innerX;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  for (const { widthPx, groups } of plan.columns) {
    const farX = nearX + (right ? widthPx : -widthPx);
    for (const { start, end, lines } of groups) {
      ends[start] = ends[end] = farX;
      // On the right, too, the free distance is to the right of the labels.
      const firstX = right ? nearX : nearX - gapPx - lines.length * lineHeightPx;
      lines.forEach((line, index) => {
        ctx.save();
        ctx.translate(firstX + (index + 0.5) * lineHeightPx, (yAt(start) + yAt(end)) / 2);
        ctx.rotate(-Math.PI / 2);
        ctx.fillText(line, 0, 0);
        ctx.restore();
      });
    }
    nearX = farX;
  }
  if (!rule) return;
  ends.forEach((endX, boundary) => {
    ctx.beginPath();
    ctx.moveTo(rule.startX(boundary), yAt(boundary));
    ctx.lineTo(endX, yAt(boundary));
    ctx.stroke();
  });
}
