import { composeAffine, translationAffine } from './affine.js';
import { resourcePlacementOutline } from './resource-outline.js';
import type {
  BorderSegment, LayoutRect, LineLayout, Matrix2DData, PointPt, RetainedGlyphPaintOperation, TableLayout,
} from './types.js';

/** Project retained paint onto the page's vertical axis. Cell transforms
 * are translations and exact quarter turns (§17.4.72), so only one local
 * coordinate contributes. Line spacing (§17.3.1.33) is not glyph ink. */
function visitLineInk(
  line: LineLayout,
  frame: Matrix2DData,
  visit: (top: number, bottom: number, escapesCellClip?: boolean) => void,
): void {
  const inline = frame.b !== 0;
  const axis = inline ? 'xPt' : 'yPt';
  const sign = inline ? frame.b : frame.d;
  function span(start: number, end: number, escapes?: boolean) {
    if (end <= start) return;
    if (sign > 0) visit(frame.f + start, frame.f + end, escapes);
    else visit(frame.f - end, frame.f - start, escapes);
  }
  function box(rect: LayoutRect, escapes?: boolean) {
    span(rect[axis], rect[axis] + (inline ? rect.widthPt : rect.heightPt), escapes);
  }
  function points(path: readonly PointPt[], radius: number, escapes?: boolean) {
    let start = Infinity;
    let end = -Infinity;
    for (const point of path) {
      start = Math.min(start, point[axis]);
      end = Math.max(end, point[axis]);
    }
    span(start - radius, end + radius, escapes);
  }
  function stroke(segment: Pick<BorderSegment, 'from' | 'to' | 'widthPt'> & { path?: readonly PointPt[] }) {
    points(segment.path ?? [segment.from, segment.to], segment.widthPt / 2);
  }
  function glyph(op: RetainedGlyphPaintOperation) {
    const ink = op.inkBounds;
    const base = op.origin[axis];
    if (ink) {
      span(base + (inline ? ink.xMinPt : -ink.ascentPt), base + (inline ? ink.xMaxPt : ink.descentPt));
    } else if (inline || op.turnedColumn) {
      // A vertical guide cell is centred at its origin unless sideways.
      const width = op.advancePt ?? 0;
      const start = op.glyphOrientation === 'upright' || op.glyphOrientation === 'rotate'
        ? base - width / 2 : base;
      span(start, start + width);
    } else if (op.faceBoxPt) {
      span(base - op.faceBoxPt.ascentPt, base + op.faceBoxPt.descentPt);
    }
  }

  for (const rule of line.barTabRules ?? []) stroke(rule);
  for (const item of line.placements) {
    if (item.kind === 'anchor-host') continue;
    if (item.kind === 'resource' || item.kind === 'drawing') {
      if (item.lineClip || (item.kind === 'resource' && item.rotationDeg)) {
        points(resourcePlacementOutline(item), 0, item.escapesCellClip);
      } else box(item.bounds, item.escapesCellClip);
      continue;
    }
    for (const decoration of item.decorations ?? []) stroke(decoration);
    if (item.kind === 'tab') {
      for (const leader of item.leaderGlyphs ?? []) glyph(leader);
      continue;
    }
    for (const border of item.runBorderFragments ?? []) stroke(border);
    for (const mark of item.emphasis?.glyphs ?? []) glyph(mark);
    for (const path of item.emphasis?.paths ?? []) points(path.points, path.stroke === null ? 0 : path.strokeWidthPt / 2);
    for (const guide of item.ruby?.paintOps ?? []) glyph(guide);
    if (item.highlightFragments) {
      for (const fragment of item.highlightFragments) box(fragment.rect);
    } else if (item.background || item.highlight) box(item.bounds);

    for (const op of item.paintOps) {
      if (!/[^\s\u00ad]/u.test(op.text)) continue;
      const ink = op.inkBounds;
      const block = op.blockAxisInkBounds;
      const base = item.origin[axis] + op.offset[axis];
      let start: number;
      let end: number;
      if (!inline && block) {
        start = base + block.startPt;
        end = base + block.endPt;
      } else if (ink && !op.glyphOrientation) {
        const pen = base + (op.glyphOffsetPt?.[axis] ?? 0);
        start = pen + (inline ? ink.xMinPt * op.scaleX : -ink.ascentPt);
        end = pen + (inline ? ink.xMaxPt * op.scaleX : ink.descentPt);
      } else {
        // No tight metrics for this operation. Prefer the retained font
        // box to the full advance, especially for rotated glyph cells.
        box(item.highlightBounds ?? item.bounds);
        continue;
      }
      const effects = item.textEffects;
      const radius = (effects?.outlineWidthPt ?? 0) / 2;
      const relief = effects?.relief;
      const shift = relief ? (relief.kind === 'emboss' ? -2 : 2) * relief.stepPt
        : effects?.shadow?.offset[axis] ?? 0;
      span(start + Math.min(-radius, shift), end + Math.max(radius, shift));
    }
  }
}

/** Count only selected paint lost to page clips. Even later lines are
 * consumed by a Word cantSplit row (MS-OI29500 §2.1.120). Its headerless
 * retry may still overflow but restore several lines. An exact cell's
 * own clip (§17.4.80) applies either way, so exclude that overflow. */
export function sourceClipLoss(fragment: TableLayout, epsilonPt: number) {
  const loss = { hidden: 0, cut: 0 };
  function bottom(frame: Matrix2DData, rect?: LayoutRect): number {
    if (!rect) return Infinity;
    // Same quarter turns as visitLineInk. Avoid constructing corners
    // for every cell on a page with repeated headers.
    return frame.f + frame.b * rect.xPt + frame.d * rect.yPt
      + Math.max(0, frame.b * rect.widthPt) + Math.max(0, frame.d * rect.heightPt);
  }
  function walk(table: TableLayout, frame: Matrix2DData, pageEnd: number, authoredEnd: number) {
    const end = Math.min(pageEnd, bottom(frame, table.clipBounds));
    for (const row of table.rows) {
      // An unfragmented nested layout has only original occurrences.
      if ('ownership' in row && row.ownership === 'repeated-header') continue;
      for (const cell of row.cells) {
        if (cell.verticalMerge === 'continue' && cell.visualMergeOwnership !== 'continuation') continue;
        const cellEnd = Math.min(authoredEnd, bottom(frame, cell.clipBounds));
        const contentEnd = end >= cellEnd ? cellEnd : Math.min(cellEnd, bottom(frame, cell.contentClipBounds));
        const vertical = cell.verticalText;
        const local = vertical ? composeAffine(frame, vertical.transform) : frame;
        for (const { layout, offsetPt } of cell.blocks) {
          if (layout.kind === 'paragraph' && end >= cellEnd) continue;
          // Match canvas-table's paintPlacedChild. Only a horizontal
          // nested table keeps its own indentation in the cell frame.
          const normalize = !!vertical || layout.kind === 'paragraph';
          const child = composeAffine(local, translationAffine(
            cell.contentBounds.xPt - (normalize ? layout.flowBounds.xPt : 0),
            (vertical ? 0 : cell.flowBounds.yPt) + offsetPt - (normalize ? layout.flowBounds.yPt : 0),
          ));
          if (layout.kind === 'table') {
            walk(layout, child, end, cellEnd);
            continue;
          }
          const paragraphEnd = bottom(child, layout.clipBounds);
          for (const line of layout.lines) {
            // Count one unit per line, independent of run fragmentation.
            let first = Infinity;
            let last = -Infinity;
            visitLineInk(line, child, (top, bottomPt, escapes) => {
              const visibleEnd = Math.min(bottomPt, paragraphEnd, escapes ? cellEnd : contentEnd);
              if (top >= visibleEnd) return;
              first = Math.min(first, top);
              last = Math.max(last, visibleEnd);
            });
            if (last <= end + epsilonPt) continue;
            if (first >= end) loss.hidden++;
            else loss.cut++;
          }
        }
      }
    }
  }
  walk(fragment, translationAffine(0, 0), Infinity, Infinity);
  return loss;
}
