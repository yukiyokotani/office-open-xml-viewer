// The glyph paint operations of a placed text segment, in visual order.
import { hasCursiveJoining, resolvedBidiLevels, textSpacingAdvance } from '../character-spacing.js';
import { condensedClusterFloorPx } from '../line-breaker/advance.js';
import { trackedCursivePieces } from './cursive-tracking.js';
import { hasStrongRtl } from '@silurus/ooxml-core';
import { replaceTextShapeRequest, sequenceProbeShapeRequest } from './text.js';
import { distributedDelta, type DistributeResult, type SegStretch } from '../text-distribute.js';
import type { TextClusterLayout, TextPaintOp } from './types.js';
import type { MeasuredLinePlanSegment, MeasuredTextPlanSegment } from './line-plan-input.js';

/** The shape request of `text`, `segment`'s text with U+0640 added. Its
 * script is Common, so the scripts of the sequence are those of the source
 * and are read from there, as in sequenceProbeShapeRequest. */
function elongatedShapeRequest(
  request: Parameters<typeof replaceTextShapeRequest>[0], text: string,
): ReturnType<typeof replaceTextShapeRequest> {
  return {
    ...replaceTextShapeRequest(request, text),
    sequenceText: request.sequenceText ?? request.substituteContext?.text ?? request.text,
  };
}

/** Whether `text` shaped in `segment`'s context has a cluster whose advance
 * reaches the WORD_CONDENSED_SPACING_ADVANCE_FLOOR. */
export function contextualTextFloors(segment: MeasuredTextPlanSegment, text: string): boolean {
  const pitchPt = segment.basePaintOps[0]?.letterSpacingPt ?? 0;
  const gridPt = segment.characterGridDeltaPt ?? 0;
  if (pitchPt >= 0 && gridPt >= 0) return false;
  if (!segment.textLayoutService || !segment.textShapeRequest) {
    throw new Error('Kashida acquisition requires the retained TextLayoutService authority');
  }
  const scaleX = segment.basePaintOps[0]?.scaleX ?? 1;
  const shaped = segment.textLayoutService.shape({
    ...elongatedShapeRequest(segment.textShapeRequest, text),
    measure: true,
    clusterGeometry: true,
  });
  return (shaped.clusters ?? []).some((cluster) => condensedClusterFloorPx(
    text,
    cluster.range,
    cluster.advancePt * scaleX,
    gridPt,
    pitchPt - gridPt,
  ) > 0);
}

/** Whether elongated `text` may shape in `segment`'s retained state. A
 * route language was admitted for the piece's own text (named families draw
 * all of it; core createNamedFamilyOracle). The elongation adds U+0640, so
 * the generated text must pass the same proof: otherwise a fallback face
 * chosen per language (CSS Fonts 4 §5.1/§5.4) would draw it, and the piece
 * keeps its text instead. Text without a route language needs no proof. */
export function elongationKeepsRouteLanguage(segment: MeasuredTextPlanSegment, text: string): boolean {
  const service = segment.textLayoutService;
  const request = segment.textShapeRequest;
  if (!service || !request || !request.canvasLanguagePin?.lang) return true;
  return service.shape({ ...elongatedShapeRequest(request, text), measure: false })
    .spans.every((span) => span.fontRoute.lang === undefined
      || service.namedFamiliesDraw?.({
        text: span.text, fontRoute: span.fontRoute, weight: span.font.weight, style: span.font.style,
      }) === true);
}

export function contextualAdvance(segment: MeasuredTextPlanSegment, text: string): number {
  if (!segment.textLayoutService || !segment.textShapeRequest) {
    throw new Error('Kashida acquisition requires the retained TextLayoutService authority');
  }
  const scaleX = segment.basePaintOps[0]?.scaleX ?? 1;
  const pitchPt = segment.basePaintOps[0]?.letterSpacingPt ?? 0;
  const gridPt = segment.characterGridDeltaPt ?? 0;
  // WORD_CONDENSED_SPACING_ADVANCE_FLOOR, as in segAdvanceWidth.
  const floors = pitchPt < 0 || gridPt < 0;
  const shaped = segment.textLayoutService.shape({
    ...elongatedShapeRequest(segment.textShapeRequest, text),
    measure: true,
    ...(floors ? { clusterGeometry: true } : {}),
  });
  const floorPt = floors
    ? (shaped.clusters ?? []).reduce((sum, cluster) => sum + condensedClusterFloorPx(
        text,
        cluster.range,
        cluster.advancePt * scaleX,
        gridPt,
        pitchPt - gridPt,
      ), 0)
    : 0;
  return shaped.advancePt * scaleX + textSpacingAdvance(text, gridPt, pitchPt - gridPt, pitchPt)
    + floorPt;
}

export function keepGraphemeSafeCuts(
  distribution: DistributeResult | null,
  segments: readonly MeasuredLinePlanSegment[],
): DistributeResult | null {
  if (!distribution) return null;
  if ([...distribution.perSeg.values()].some(stretch => stretch.gapDeltas !== undefined)) {
    // The fit enumerator retained only atomic space opportunities, including
    // combining-mark seams. Suppressing one here would change its arithmetic.
    for (const [index, stretch] of distribution.perSeg) {
      const segment = segments[index];
      if (segment?.kind !== 'text') continue;
      const starts = new Set(segment.clusters.map(cluster => cluster.range.start - segment.range.start));
      const chars = [...segment.text];
      let utf16 = 0;
      const offsets = chars.map(character => { const start = utf16; utf16 += character.length; return start; });
      if (stretch.splitBefore.some(cut => !starts.has(offsets[cut]))) {
        throw new Error('Proportional space justification requires a retained cluster boundary');
      }
    }
    return distribution;
  }
  const totalDeltaPt = distributedDelta(distribution);
  const retained = new Map<number, SegStretch>();
  let gapCount = 0;
  for (const [segmentIndex, stretch] of distribution.perSeg) {
    const segment = segments[segmentIndex];
    let splitBefore = stretch.splitBefore;
    if (segment?.kind === 'text') {
      const allowed = new Set(segment.clusters.slice(1).map((cluster) =>
        cluster.range.start - segment.range.start));
      const codePoints = [...segment.text];
      const utf16Offsets = [0];
      for (const codePoint of codePoints) {
        utf16Offsets.push((utf16Offsets.at(-1) ?? 0) + codePoint.length);
      }
      splitBefore = splitBefore.filter((cut) => allowed.has(utf16Offsets[cut] ?? -1));
    }
    const next = segments[segmentIndex + 1];
    const trailingGap = stretch.trailingGap
      && !(next?.kind === 'text' && next.breakBefore === false);
    gapCount += splitBefore.length + (trailingGap ? 1 : 0);
    retained.set(segmentIndex, {
      splitBefore: [...splitBefore],
      trailingGap,
      internalStretch: 0,
    });
  }
  if (gapCount === 0) return null;
  const perGap = totalDeltaPt / gapCount;
  for (const stretch of retained.values()) {
    stretch.internalStretch = stretch.splitBefore.length * perGap;
  }
  return { perGap, perSeg: retained };
}

/** Merge sorted gap, cluster and paint-op boundaries. Every cursor only moves
 * forward: O(code points + clusters + gaps + operations), including long runs
 * of consecutive spaces. Deltas are owned by the accepted line's gap plan. */
export function retainedTextGeometry(
  segment: MeasuredTextPlanSegment,
  stretch: SegStretch | undefined,
  perGapPt: number,
): Readonly<{ clusters: readonly TextClusterLayout[]; paintOps: readonly TextPaintOp[] }> {
  if (!stretch || stretch.splitBefore.length === 0) {
    return { clusters: segment.clusters, paintOps: segment.basePaintOps };
  }
  const cuts = stretch.splitBefore;
  const deltas = stretch.gapDeltas;
  if (deltas && deltas.length !== cuts.length) {
    throw new Error('Internal paragraph justification has incomplete gap deltas');
  }
  const absoluteCuts: number[] = [];
  let cpIndex = 0;
  let utf16 = segment.range.start;
  let cutIndex = 0;
  for (const character of segment.text) {
    if (cuts[cutIndex] === cpIndex) {
      absoluteCuts.push(utf16);
      cutIndex += 1;
    }
    cpIndex += 1;
    utf16 += character.length;
  }
  if (cutIndex !== cuts.length || cuts.some((cut, index) =>
    cut <= 0 || (index > 0 && cut <= cuts[index - 1]!))) {
    throw new Error('Internal paragraph justification contains an invalid code-point cut');
  }

  let gapCursor = 0;
  let cumulativePt = 0;
  const clusters = segment.clusters.map(cluster => {
    const cut = absoluteCuts[gapCursor];
    if (cut !== undefined && cut < cluster.range.start) {
      throw new Error('Internal paragraph justification must split at shaped cluster boundaries');
    }
    if (cut === cluster.range.start) {
      cumulativePt += deltas?.[gapCursor] ?? perGapPt;
      gapCursor += 1;
    }
    return { ...cluster, offset: { ...cluster.offset, xPt: cluster.offset.xPt + cumulativePt } };
  });
  if (gapCursor !== absoluteCuts.length) {
    throw new Error('Internal paragraph justification must split at shaped cluster boundaries');
  }
  let cursor = segment.range.start;
  for (const operation of segment.basePaintOps) {
    if (operation.range.start !== cursor || operation.range.end <= cursor) {
      throw new Error('Internal paragraph justification has incomplete retained paint operations');
    }
    cursor = operation.range.end;
  }
  if (cursor !== segment.range.end || segment.basePaintOps.length === 0) {
    throw new Error('Internal paragraph justification has incomplete retained paint operations');
  }
  const baseOp = segment.basePaintOps[0]!;
  if (segment.basePaintOps.length === 1 && cuts.length === cpIndex - 1
    && cuts.every((cut, index) => cut === index + 1)
    && (!deltas || deltas.every(delta => delta === deltas[0]))) {
    // Preserve contextual shaping when uniform letter spacing can represent
    // every boundary (notably Japanese punctuation measured in context).
    return { clusters, paintOps: [{ ...baseOp,
      letterSpacingPt: baseOp.letterSpacingPt + (deltas?.[0] ?? perGapPt) }] };
  }
  const paintOps: TextPaintOp[] = [];
  let clusterCursor = 0;
  gapCursor = 0;
  cumulativePt = 0;
  for (const operation of segment.basePaintOps) {
    let start = operation.range.start;
    while (start < operation.range.end) {
      while (absoluteCuts[gapCursor] !== undefined && absoluteCuts[gapCursor]! <= start) {
        cumulativePt += deltas?.[gapCursor] ?? perGapPt;
        gapCursor += 1;
      }
      while (clusters[clusterCursor] && clusters[clusterCursor]!.range.start < start) clusterCursor += 1;
      const firstCluster = clusters[clusterCursor];
      if (!firstCluster || firstCluster.range.start !== start) {
        throw new Error('Internal paragraph justification is missing retained slice geometry');
      }
      const end = Math.min(operation.range.end, absoluteCuts[gapCursor] ?? operation.range.end);
      paintOps.push({
        ...operation,
        text: operation.text.slice(start - operation.range.start, end - operation.range.start),
        range: { start, end },
        offset: start === operation.range.start
          ? { ...operation.offset, xPt: operation.offset.xPt + cumulativePt }
          : firstCluster.offset,
      });
      start = end;
    }
  }
  return { clusters, paintOps };
}

/**
 * Keep RTL source coverage complete while preserving the trimmed word-shaped
 * operation used to anchor trailing whitespace on the physical leading edge.
 *
 * Internal justification may split a run immediately before its final space.
 * Trimming that preceding slice must therefore retain the removed whitespace
 * as an explicitly zero-ink source slice, or the immutable paint plan contains
 * an interior range hole.
 */
export function retainedRtlPaintOperations(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
): readonly TextPaintOp[] {
  return operations.flatMap((operation) => {
    const text = operation.text.trimEnd();
    if (text === '' || text.length === operation.text.length) return [operation];
    if (operation.sourceMapping === 'kashida') return [{ ...operation, text }];

    const trailingStart = operation.range.start + text.length;
    const trailingCluster = clusters.find((cluster) => cluster.range.start === trailingStart);
    const {
      inkBounds: _inkBounds,
      blockAxisInkBounds: _blockAxisInkBounds,
      ...zeroInkOperation
    } = operation;
    return [
      {
        ...operation,
        text,
        range: { ...operation.range, end: trailingStart },
      },
      {
        ...zeroInkOperation,
        text: operation.text.slice(text.length),
        range: { start: trailingStart, end: operation.range.end },
        offset: trailingCluster?.offset ?? operation.offset,
      },
    ];
  });
}

/** A placed operation is level-uniform; drawing it in its level's direction
 * lets Canvas resolve its neutrals and mirrored brackets as they resolve in
 * the whole text. */
function levelDirection(level: number): 'ltr' | 'rtl' {
  return level % 2 === 1 ? 'rtl' : 'ltr';
}

/** WORD_CONDENSED_SPACING_ADVANCE_FLOOR splits a segment's paint at floored
 * clusters, and Canvas resolves bidirectional order only inside one
 * `fillText`. Place the split operations as the single operation they replace
 * would have been drawn: UAX#9 levels of the painted text in the paint
 * direction (Canvas applies no higher-level overrides), then each L2 reversal
 * (highest level first, down to the lowest odd level) mirrors its contiguous
 * run of operations within the run's own span. Operations are level-uniform
 * (split at level changes). A floored cluster drawn alone at an odd level
 * keeps its glyph's trailing edge on the right-to-left pen, its drawn
 * advance behind it. Work is linear per level. */
function bidiPlacedOffsets(
  items: readonly Readonly<{ xPt: number; advancePt: number; drawnAdvancePt?: number; level: number }>[],
): number[] {
  const xs = items.map((item) => item.xPt);
  let order = items.map((_, index) => index);
  let highest = 0;
  let lowestOdd = Number.POSITIVE_INFINITY;
  for (const item of items) {
    highest = Math.max(highest, item.level);
    if (item.level % 2 === 1) lowestOdd = Math.min(lowestOdd, item.level);
  }
  for (let level = highest; level >= lowestOdd; level -= 1) {
    const next: number[] = [];
    let cursor = 0;
    while (cursor < order.length) {
      if (items[order[cursor]!]!.level < level) {
        next.push(order[cursor]!);
        cursor += 1;
        continue;
      }
      let end = cursor;
      let startPt = Number.POSITIVE_INFINITY;
      let endPt = Number.NEGATIVE_INFINITY;
      while (end < order.length && items[order[end]!]!.level >= level) {
        const index = order[end]!;
        startPt = Math.min(startPt, xs[index]!);
        endPt = Math.max(endPt, xs[index]! + items[index]!.advancePt);
        end += 1;
      }
      for (let member = end - 1; member >= cursor; member -= 1) {
        const index = order[member]!;
        xs[index] = startPt + endPt - xs[index]! - items[index]!.advancePt;
        next.push(index);
      }
      cursor = end;
    }
    order = next;
  }
  return items.map((item, index) => item.drawnAdvancePt !== undefined && item.level % 2 === 1
    ? xs[index]! + item.advancePt - item.drawnAdvancePt
    : xs[index]!);
}

/** Adds the joined pieces of tracked cursive operations (trackedCursivePieces)
 * to a segment's placed operations. The operations themselves, and all that
 * reads them, stay as they are. A run without its own tracking (text spread by
 * justification or the character grid alone) and w:fitText keep their
 * contextual paint. `authority` is the segment that holds the shaping request
 * (SourceSpaceCells). */
export function withJoinedPieces(
  segment: MeasuredTextPlanSegment,
  authority: MeasuredTextPlanSegment,
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  visibleEnd: number,
): readonly TextPaintOp[] {
  const { textLayoutService: service, textShapeRequest: request } = authority;
  const gridPt = segment.characterGridDeltaPt ?? 0;
  if (!service || !request || segment.fitText
    || !segment.basePaintOps.some((operation) => operation.letterSpacingPt !== gridPt)) return operations;
  const measure = (text: string, letterSpacingPt = 0) => {
    const probe = {
      ...sequenceProbeShapeRequest(request, text),
      fontSizePt: segment.fontSizePt, letterSpacingPt, measure: true, clusterGeometry: false,
    };
    const { spans, advancePt, inkBounds } = service.shapeDirected?.({ ...probe, baseDirection: 'rtl' })
      ?? service.shape(probe);
    // Only what the placement's own face draws can stand in for its text.
    return inkBounds && spans.every((span) => span.fontRoute.fingerprint === segment.fontRoute.fingerprint)
      ? { ...inkBounds, advancePt } : undefined;
  };
  const advances = operationVisibleAdvancesPt(operations, clusters, visibleEnd);
  return operations.map((operation, index) => {
    const { text, direction, scaleX, letterSpacingPt: pitchPt } = operation;
    const joinedPieces = pitchPt !== gridPt && hasCursiveJoining(text) ? trackedCursivePieces({
      text, direction, scaleX, measure,
      fontSizePt: segment.fontSizePt,
      // The clusters are those of the text before its kashidas.
      boxAdvancePt: operation.sourceMapping === 'kashida'
        ? segment.measuredWidthPt - clusters.reduce((sum, cluster) =>
            cluster.range.start >= visibleEnd ? sum + cluster.advancePt : sum, 0)
        : advances[index]!,
      spacingPt: (part) => textSpacingAdvance(part, gridPt, pitchPt - gridPt, pitchPt),
      elongated: operation.sourceMapping === 'kashida',
    }) : undefined;
    return joinedPieces ? { ...operation, joinedPieces } : operation;
  });
}

/** Per-operation visible advance from the retained clusters (both run in
 * source order; clusters from `visibleEnd` on are trailing whitespace). */
function operationVisibleAdvancesPt(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  visibleEnd: number,
): number[] {
  let cursor = 0;
  return operations.map((operation) => {
    let advancePt = 0;
    while (cursor < clusters.length && clusters[cursor]!.range.start < operation.range.end) {
      const cluster = clusters[cursor]!;
      if (cluster.range.start >= operation.range.start && cluster.range.start < visibleEnd) {
        advancePt += cluster.advancePt;
      }
      cursor += 1;
    }
    return advancePt;
  });
}

/** Splits each operation where the resolved level of a cluster's first
 * code unit differs from the previous cluster's. A part starts at its
 * cluster's pen: the operation's origin plus the advances before it. */
function splitAtLevelChanges(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  levels: Uint8Array,
  textStart: number,
  visibleEnd: number,
): readonly TextPaintOp[] {
  const result: TextPaintOp[] = [];
  let cursor = 0;
  for (const operation of operations) {
    while (cursor < clusters.length && clusters[cursor]!.range.start < operation.range.start) cursor += 1;
    let start = operation.range.start;
    let xPt = operation.offset.xPt;
    let penPt = xPt;
    for (; cursor < clusters.length && clusters[cursor]!.range.start < operation.range.end; cursor += 1) {
      const cluster = clusters[cursor]!;
      if (operation.naturalAdvancePt === undefined && cluster.range.start > start
        && cluster.range.start < visibleEnd
        && levels[cluster.range.start - textStart] !== levels[start - textStart]) {
        result.push({
          ...operation,
          text: operation.text.slice(start - operation.range.start, cluster.range.start - operation.range.start),
          range: { start, end: cluster.range.start },
          offset: { ...operation.offset, xPt },
        });
        start = cluster.range.start;
        xPt = penPt;
      }
      penPt += cluster.advancePt;
    }
    result.push(start === operation.range.start ? operation : {
      ...operation,
      text: operation.text.slice(start - operation.range.start),
      range: { start, end: operation.range.end },
      offset: { ...operation.offset, xPt },
    });
  }
  return result;
}

/** Whether placing split operations in `direction` can differ from logical
 * order: right-to-left paint, or right-to-left text inside left-to-right. */
function splitPaintNeedsBidi(text: string, direction: 'ltr' | 'rtl'): boolean {
  return direction === 'rtl' || hasStrongRtl(text);
}

/** {@link bidiPlacedOffsets} for a horizontal segment whose floored clusters
 * paint as their own operations. Visible operations are placed within the
 * visible extent; in right-to-left paint the origin has already moved past
 * trailing whitespace (`rtlLeadingGapPt`), whose zero-ink operations mirror
 * into that gap. */
export function flooredVisualPaintOperations(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  text: string,
  textStart: number,
  direction: 'ltr' | 'rtl',
  visibleEnd: number,
  levelUniformSplit = false,
): readonly TextPaintOp[] {
  if (!levelUniformSplit
    && !operations.some((operation) => operation.naturalAdvancePt !== undefined)) return operations;
  const visibleText = text.slice(0, visibleEnd - textStart);
  if (!splitPaintNeedsBidi(visibleText, direction)) return operations;
  const levels = resolvedBidiLevels(visibleText, direction);
  // A balanced segment's operations are split further only where the
  // segment's own levels change in the direction it paints, then placed
  // in bidi order. Canvas shapes each level run apart anyway, so the
  // split loses no context; elsewhere an operation keeps its context.
  if (levelUniformSplit) operations = splitAtLevelChanges(operations, clusters, levels, textStart, visibleEnd);
  if (levelUniformSplit && operations.length < 2) return operations;
  // Placement needs level-uniform operations; any other split (inside a
  // cluster) keeps its logical order.
  if (levelUniformSplit && operations.some((operation) => {
    const from = operation.range.start - textStart;
    const to = Math.min(operation.range.end, visibleEnd) - textStart;
    for (let index = from + 1; index < to; index += 1) if (levels[index] !== levels[from]) return true;
    return false;
  })) return operations;
  const advances = operationVisibleAdvancesPt(operations, clusters, visibleEnd);
  const visible = operations.flatMap((operation, index) => operation.range.start < visibleEnd ? [index] : []);
  const placed = bidiPlacedOffsets(visible.map((index) => {
    const operation = operations[index]!;
    return {
      xPt: operation.offset.xPt,
      advancePt: advances[index]!,
      ...(operation.naturalAdvancePt !== undefined ? { drawnAdvancePt: operation.naturalAdvancePt } : {}),
      level: levels[operation.range.start - textStart]!,
    };
  }));
  let visibleEndPt = 0;
  for (const index of visible) {
    visibleEndPt = Math.max(visibleEndPt, operations[index]!.offset.xPt + advances[index]!);
  }
  let member = 0;
  return operations.map((operation) => {
    if (operation.range.start < visibleEnd) {
      return {
        ...operation,
        offset: { ...operation.offset, xPt: placed[member++]! },
        direction: levelDirection(levels[operation.range.start - textStart]!),
      };
    }
    return direction === 'rtl'
      ? { ...operation, offset: { ...operation.offset, xPt: visibleEndPt - operation.offset.xPt } }
      : operation;
  });
}

/** {@link bidiPlacedOffsets} for a vertical run. An unsplit sideways piece
 * paints as one contextual operation whose bidi order Canvas resolves; a
 * floored piece paints several operations (a maximal run of sideways
 * operations; pieces alternate draw mode), placed within the piece's visible
 * extent. Trailing whitespace keeps its origin, since the paint origin has
 * already moved past it. Upright and rotated cells keep their origins. */
export function flooredVerticalPaintOperations(
  operations: readonly TextPaintOp[],
  clusters: readonly TextClusterLayout[],
  text: string,
  textStart: number,
  direction: 'ltr' | 'rtl',
  visibleEnd: number,
): readonly TextPaintOp[] {
  // Only the floored plan gives a sideways piece several operations.
  if (!operations.some((operation, index) => index > 0 && operation.glyphOrientation === 'sideways'
    && operations[index - 1]!.glyphOrientation === 'sideways')) return operations;
  const advances = operationVisibleAdvancesPt(operations, clusters, visibleEnd);
  const placed = [...operations];
  let index = 0;
  while (index < operations.length) {
    if (operations[index]!.glyphOrientation !== 'sideways') {
      index += 1;
      continue;
    }
    let end = index;
    while (end < operations.length && operations[end]!.glyphOrientation === 'sideways'
      && operations[end]!.range.start < visibleEnd) end += 1;
    const pieceStart = operations[index]!.range.start;
    const pieceText = end > index
      ? text.slice(pieceStart - textStart, operations[end - 1]!.range.end - textStart)
      : '';
    if (end - index > 1 && splitPaintNeedsBidi(pieceText, direction)) {
      const levels = resolvedBidiLevels(pieceText, direction);
      const members = operations.slice(index, end);
      const offsets = bidiPlacedOffsets(members.map((operation, member) => ({
        xPt: operation.offset.xPt,
        advancePt: advances[index + member]!,
        ...(operation.naturalAdvancePt !== undefined ? { drawnAdvancePt: operation.naturalAdvancePt } : {}),
        level: levels[operation.range.start - pieceStart]!,
      })));
      members.forEach((operation, member) => {
        placed[index + member] = {
          ...operation,
          offset: { ...operation.offset, xPt: offsets[member]! },
          direction: levelDirection(levels[operation.range.start - pieceStart]!),
        };
      });
    }
    index = Math.max(end, index + 1);
    while (index < operations.length && operations[index]!.glyphOrientation === 'sideways'
      && operations[index]!.range.start >= visibleEnd) index += 1;
  }
  return placed;
}
