// Shared East Asian upright-glyph projection for vertical text frames.
//
// A vertical frame (a DrawingML text box with vert/eaVert/mongolianVert, or a
// table cell with ECMA-376 §17.4.72 textDirection) lays its content out
// horizontally in a local frame that paint rotates by a quarter turn. In the
// "upright" variants (eaVert, mongolianVert, and the §17.18.93 `V` cell
// directions) each East Asian cluster is painted upright again while other
// text keeps the rotation. This module owns that per-cluster paint-operation
// split so both frames use one projection.

import type { TextPlacement } from './types.js';
import { EAST_ASIAN_RE } from './text.js';

/** Split a text placement's paint operations per cluster, marking East Asian
 * clusters upright (centred on their advance) and others sideways. */
export function eastAsianUprightPaintOps(
  placement: TextPlacement,
  wordArtEmoji = false,
  /** WORD_VERTICAL_LINE_CENTRED_BOX: the cross-line offset of sideways
   * (turned) clusters from the line axis the upright glyphs are centred on. */
  sidewaysOffsetPt = 0,
): TextPlacement['paintOps'] {
  // A run already planned by the vertical glyph planner (verticalGlyphFlow in
  // line-breaker/segment-builder.ts: every upright frame outside stacked
  // WordArt) carries the tbRl section's per-glyph orientation, vertical forms
  // and placement; re-splitting it by cluster would discard them.
  if (placement.paintOps.some((operation) => operation.glyphOrientation !== undefined)) {
    return placement.paintOps;
  }
  return placement.clusters.map((cluster) => {
    const text = placement.optionalHyphenGlyph ? placement.text : placement.text.slice(
      cluster.range.start - placement.range.start,
      cluster.range.end - placement.range.start,
    );
    // The joined pieces place the whole operation, not one cluster of it.
    const { joinedPieces: _joinedPieces, ...template } = placement.paintOps.find((operation) =>
      operation.range.start <= cluster.range.start && operation.range.end >= cluster.range.end)
      ?? placement.paintOps[0]!;
    // Word's stacked WordArt also uprights emoji presentation clusters.
    // Issue #1668 controls: split ZWJ, modifier and regional-indicator runs;
    // text-presentation symbols (copyright, registered) remain sideways.
    const upright = EAST_ASIAN_RE.test(text)
      || (wordArtEmoji && /\p{Emoji_Presentation}/u.test(text));
    return {
      ...template,
      text,
      range: cluster.range,
      offset: upright
        ? { xPt: cluster.offset.xPt + cluster.advancePt / 2, yPt: cluster.offset.yPt }
        : { xPt: cluster.offset.xPt, yPt: cluster.offset.yPt + sidewaysOffsetPt },
      glyphOrientation: upright ? 'upright' as const : 'sideways' as const,
    };
  });
}

/** WORD_VERTICAL_LINE_CENTRED_BOX: in an upright frame (eaVert,
 * mongolianVert, a tbRlV cell) a turned run keeps its baseline half its font
 * box's (ascent - descent) tailward of its own axis, as in a vertical
 * section; the run's font box gives that offset. The box already carries the
 * run's baseline displacement (w:position, vertAlign), which its clusters
 * apply themselves, so the offset leaves it out. */
export function uprightFrameSidewaysOffsetPt(placement: TextPlacement): number {
  const box = placement.highlightBounds;
  const displacementPt = placement.clusters[0]?.offset.yPt ?? 0;
  return box ? placement.origin.yPt + displacementPt - (box.yPt + box.heightPt / 2) : 0;
}

/** WORD_VERTICAL_RUBY_UPRIGHT_GUIDE in an upright frame: the guide's East
 * Asian clusters stand upright centred on their advance at the guide axis;
 * other clusters stay turned with their baseline offset scaled from the
 * base run's. */
export function uprightFrameRuby(placement: TextPlacement): TextPlacement['ruby'] {
  const ruby = placement.ruby;
  if (!ruby || ruby.paintOps.length === 0) return ruby;
  const ops = ruby.paintOps;
  const baseOffset = uprightFrameSidewaysOffsetPt(placement);
  return {
    ...ruby,
    paintOps: ops.map((op) => {
      if (op.glyphOrientation) return op;
      // Each unit's own advance from the ruby cell (WORD_RUBY_ALIGN_PLACEMENT),
      // not the gap to the next origin, which holds the alignment spacing.
      const advance = op.advancePt ?? 0;
      if (EAST_ASIAN_RE.test(op.text)) {
        return { ...op, origin: { xPt: op.origin.xPt + advance / 2, yPt: op.origin.yPt }, glyphOrientation: 'upright' as const };
      }
      // A turned unit's baseline lies (ascent - descent) / 2 of its own face
      // tailward of the guide axis, as in a vertical section.
      const offset = op.faceBoxPt
        ? (op.faceBoxPt.ascentPt - op.faceBoxPt.descentPt) / 2
        : placement.fontSizePt > 0 ? baseOffset * op.fontSizePt / placement.fontSizePt : 0;
      return { ...op, glyphOrientation: 'sideways' as const, ...(offset !== 0 ? { glyphOffsetPt: { xPt: 0, yPt: offset } } : {}) };
    }),
  };
}

/** For each cluster range (in source order), the index of the planned
 * vertical cell that contains it, or -1. Clusters and planned cells are both
 * ordered by source offset, so one forward cursor walks them together:
 * O(clusters + cells), however long the run. */
export function plannedCellOwners(
  cells: readonly Readonly<{ range: Readonly<{ start: number; end: number }> }>[],
  clusters: readonly Readonly<{ start: number; end: number }>[],
): number[] {
  let cursor = 0;
  return clusters.map(({ start, end }) => {
    while (cursor < cells.length && cells[cursor]!.range.end <= start) cursor++;
    const cell = cells[cursor];
    return cell && cell.range.start <= start && cell.range.end >= end ? cursor : -1;
  });
}
