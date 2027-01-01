// Seals a paragraph layout and cuts it into line ranges for pagination.
import { stableFingerprint } from './fingerprint.js';
import {
  deepFreezePlainData,
  deepFreezePlainDataWithFrozenAliases,
  isDeepFrozenPlainDataRoot,
  hasEngineProvenance,
  sealEngineBuiltPlainData,
  sealEngineDerivedPlainData,
} from './plain-data.js';
import {
  translateDrawing,
  translateLine,
  translateParagraphLayout,
  translatePoint,
  translateRect,
  translateTextBox,
} from './retained-geometry-translation.js';
import { unionLayoutRects } from './rect-union.js';
import type {
  DrawingLayout,
  AcquiredParagraphLayoutInput,
  LineLayout,
  LayoutRect,
  ParagraphLayout,
  PointPt,
  TextBoxLayout,
} from './types.js';
import { finiteNonNegative } from './line-plan-input.js';

/** Gap placement is complete before retention. All downstream consumers see
 * one physical line (§17.3.1.33 spacing, §17.6.8 numbering, §17.3.1.44 widows).
 * Retain disjoint allocations solely for horizontal shading; source ranges,
 * placements and vertical allocation belong to their common physical line.
 * The union visits each fragment/placement once, with no measurement. */
/** Seal a fresh copy of retained lines. The copy's own new nodes are frozen;
 * every frozen node it holds must be an alias into `sources`. When each source
 * is a deeply frozen root (planLine seals every line it plans), those aliases
 * are not walked again, and the sealed copy becomes a root that the paragraph
 * freeze walk skips. Otherwise this is the ordinary deep freeze. */
export function sealLineCopy(copy: LineLayout, sources: readonly LineLayout[]): LineLayout {
  const source = sources[0];
  return source && sources.every((line) => isDeepFrozenPlainDataRoot(line))
    ? deepFreezePlainDataWithFrozenAliases(copy, source) as LineLayout
    : deepFreezePlainData(copy) as LineLayout;
}

export function retainPhysicalLines(fragments: readonly LineLayout[], physicalIds: readonly number[]): LineLayout[] {
  const lines: LineLayout[] = [];
  for (let start = 0; start < fragments.length;) {
    const first = fragments[start]!;
    let end = start + 1;
    while (end < fragments.length && physicalIds[end] === physicalIds[start]) end += 1;
    if (end === start + 1) lines.push(first);
    else {
      const group = fragments.slice(start, end);
      const { wrapBounds: _wrapBounds, justificationExpansionPt: _expansionPt, ...physical } = first;
      const justificationExpansionPt = group.reduce((sum, fragment) =>
        sum + (fragment.justificationExpansionPt ?? 0), 0);
      lines.push(sealLineCopy({
        ...physical,
        ...(justificationExpansionPt > 0 ? { justificationExpansionPt } : {}),
        ...(first.gridAfterLeadingPt === undefined ? {} : {
          gridAfterLeadingPt: group.reduce((leading, fragment) =>
            Math.min(leading, fragment.gridAfterLeadingPt ?? 0), first.gridAfterLeadingPt),
        }),
        range: { start: first.range.start, end: group.at(-1)!.range.end },
        bounds: unionLayoutRects(group.map(fragment => fragment.bounds))!,
        placements: group.flatMap(fragment => fragment.placements),
        wrapFragments: group.flatMap(fragment => fragment.wrapFragments
          ?? [fragment.wrapBounds ?? fragment.bounds]),
      }, group));
    }
    start = end;
  }
  return lines;
}

export function paragraphSliceAdvance(input: Pick<AcquiredParagraphLayoutInput,
  'continuation' | 'lines' | 'spacing' | 'flowBounds' | 'paragraphMark'>): number {
  const continuation = input.continuation;
  const start = continuation?.lineStart ?? 0;
  const end = continuation?.lineEnd ?? input.lines.length;
  if (start < 0 || end < start || end > input.lines.length) {
    throw new RangeError('Paragraph continuation line range is outside the retained lines');
  }
  const beforePt = continuation?.continuesFromPrevious ? 0 : input.spacing.beforePt;
  let advancePt = beforePt;
  for (let index = start; index < end; index += 1) {
    advancePt += retainedLineAdvanceContributionPt(input, index, start, beforePt);
  }
  if (input.lines.length === 0 && input.paragraphMark) {
    advancePt += finiteNonNegative(input.paragraphMark.bounds.heightPt, 'paragraphMark.heightPt');
  }
  if (!continuation?.continuesOnNext) advancePt += input.spacing.afterPt;
  return advancePt;
}

/** One retained line's share of a slice advance: its own advance plus the
 * gap above it (from the flow top for line 0, else from the previous line
 * when that line is inside the slice). Sole formula for slice advances. */
function retainedLineAdvanceContributionPt(
  input: Pick<AcquiredParagraphLayoutInput, 'lines' | 'flowBounds'>,
  index: number,
  start: number,
  beforePt: number,
): number {
  const line = input.lines[index];
  if (!line) return 0;
  let advancePt = 0;
  if (index === 0) {
    // A remeasured body continuation starts at lineStart 0 without space
    // before; wrap may still place its first line below the flow cursor.
    advancePt += Math.max(0, line.bounds.yPt - (input.flowBounds.yPt + beforePt));
  } else if (index > start) {
    const previous = input.lines[index - 1];
    advancePt += Math.max(0,
      line.bounds.yPt - ((previous?.bounds.yPt ?? line.bounds.yPt) + (previous?.advancePt ?? 0)));
  }
  return advancePt + finiteNonNegative(line.advancePt, 'line.advancePt');
}

/**
 * Exact advance index for continuing prefixes of a retained paragraph:
 * `index[e]` equals `sliceParagraphLayout(layout, { lineStart: 0, lineEnd: e,
 * continuesFromPrevious, continuesOnNext: true }).advancePt` for 1 <= e <=
 * lines.length (`index[0]` is the leading space alone). One linear pass over
 * the same per-line formula lets pagination read prefix charges without
 * materialising a slice per candidate. A completed fragment still owns its
 * trailing spacing through its own advance.
 */
export function paragraphContinuingPrefixAdvancesPt(
  layout: Pick<ParagraphLayout, 'lines' | 'flowBounds' | 'spacing'>,
  continuesFromPrevious: boolean,
): readonly number[] {
  const beforePt = continuesFromPrevious ? 0 : layout.spacing.beforePt;
  const index = [beforePt];
  for (let line = 0; line < layout.lines.length; line += 1) {
    index.push(index[line]! + retainedLineAdvanceContributionPt(layout, line, 0, beforePt));
  }
  return index;
}

export function layoutParagraph(input: AcquiredParagraphLayoutInput, frozenSource?: ParagraphLayout): ParagraphLayout {
  return finalizeParagraphLayout(input, frozenSource);
}

/** Slice construction supplies only admitted/rebased lines, while the original
 * vector remains the authority for absolute source ranges and advance.
 * `sealProcessed` seals the result in place as processed plain data with
 * engine provenance. Only a graph the engine itself built may take it:
 * projectAcquiredParagraph in an engine-issued acquisition, and
 * sliceParagraphLayout of such a paragraph at an engine continuation. Every
 * other caller stays on the freeze-only path, whose brand never vouches for
 * plain data, so a snapshot of its root still copies it. */
export function finalizeParagraphLayout(input: AcquiredParagraphLayoutInput, frozenSource?: ParagraphLayout,
  selectedLines?: readonly LineLayout[], sealProcessed = false): ParagraphLayout {
  const lineStart = input.continuation?.lineStart ?? 0;
  const lineEnd = input.continuation?.lineEnd ?? input.lines.length;
  const lines = selectedLines ?? input.lines.slice(lineStart, lineEnd);
  const advancePt = input.continuation
    ? paragraphSliceAdvance(input)
    : finiteNonNegative(input.flowBounds.heightPt, 'flowBounds.heightPt');
  const node: ParagraphLayout = {
    kind: 'paragraph',
    id: input.id,
    source: input.source,
    ...(input.paragraphId !== undefined ? { paragraphId: input.paragraphId } : {}),
    ...(input.lineFrame ? { lineFrame: input.lineFrame } : {}),
    flowDomainId: input.flowDomainId,
    ordinaryFlow: input.ordinaryFlow,
    ...(input.styleId !== undefined ? { styleId: input.styleId } : {}),
    ...(input.bookmarkStarts?.length
      ? { bookmarkStarts: input.bookmarkStarts }
      : {}),
    flowBounds: { ...input.flowBounds, heightPt: advancePt },
    inkBounds: input.inkBounds,
    ...(input.clipBounds ? { clipBounds: input.clipBounds } : {}),
    advancePt,
    spacing: input.spacing,
    contextualSpacing: input.contextualSpacing ?? false,
    ...(input.additiveParagraphGap ? { additiveParagraphGap: true as const } : {}),
    lines,
    borders: input.borders,
    ...(input.shading ? { shading: input.shading } : {}),
    resources: input.resources,
    drawings: input.drawings,
    textBoxes: input.textBoxes,
    events: input.events,
    exclusions: input.exclusions,
    ...(input.cellContainmentBounds
      ? { cellContainmentBounds: input.cellContainmentBounds }
      : {}),
    ...(input.anchorCollisions?.length
      ? { anchorCollisions: input.anchorCollisions }
      : {}),
    ...(input.anchorFrames ? { anchorFrames: input.anchorFrames } : {}),
    ...(input.paragraphMark ? { paragraphMark: input.paragraphMark } : {}),
    ...(input.continuation ? { continuation: input.continuation } : {}),
  };
  if (sealProcessed) {
    return frozenSource
      ? sealEngineDerivedPlainData(node, 'ParagraphLayout', [frozenSource], true)
      : sealEngineBuiltPlainData(node, 'ParagraphLayout');
  }
  if (frozenSource) {
    // Continuation metadata is the only retained object supplied by this call
    // rather than inherited from the already sealed acquired paragraph.
    if (input.continuation) deepFreezePlainData(input.continuation);
    return deepFreezePlainDataWithFrozenAliases(node, frozenSource);
  }
  return deepFreezePlainData(node);
}

const translatePointY = (point: PointPt, yPt: number): PointPt =>
  translatePoint(point, { xPt: 0, yPt });
const translateRectY = (rect: LayoutRect, yPt: number): LayoutRect =>
  translateRect(rect, { xPt: 0, yPt });
const translateDrawingY = (drawing: DrawingLayout, yPt: number): DrawingLayout =>
  translateDrawing(drawing, { xPt: 0, yPt });
const translateLineY = (line: LineLayout, yPt: number): LineLayout =>
  translateLine(line, { xPt: 0, yPt });
export const translateParagraphY = (paragraph: ParagraphLayout, yPt: number): ParagraphLayout =>
  translateParagraphLayout(paragraph, { xPt: 0, yPt });
const translateTextBoxY = (textBox: TextBoxLayout, yPt: number): TextBoxLayout =>
  translateTextBox(textBox, { xPt: 0, yPt });

function sliceParagraphDecoration(
  acquired: ParagraphLayout,
  selected: readonly LineLayout[],
  deltaYPt: number,
  continuation: NonNullable<ParagraphLayout['continuation']>,
): Readonly<{ box: LayoutRect; borders: ParagraphLayout['borders'] }> | null {
  if (!acquired.shading && acquired.borders.length === 0) return null;
  const first = selected[0];
  const last = selected.at(-1);
  if (!first || !last) return {
    box: translateRectY(acquired.inkBounds, deltaYPt),
    borders: [],
  };
  const decorationTopPt = acquired.inkBounds.yPt;
  const decorationBottomPt = decorationTopPt + acquired.inkBounds.heightPt;
  const ownedTopPt = continuation.continuesFromPrevious
    ? Math.max(decorationTopPt, first.bounds.yPt)
    : decorationTopPt;
  const ownedBottomPt = continuation.continuesOnNext
    ? Math.min(decorationBottomPt, last.bounds.yPt + last.advancePt)
    : decorationBottomPt;
  const box: LayoutRect = {
    xPt: acquired.inkBounds.xPt,
    yPt: ownedTopPt + deltaYPt,
    widthPt: acquired.inkBounds.widthPt,
    heightPt: Math.max(0, ownedBottomPt - ownedTopPt),
  };
  const borders = acquired.borders.flatMap((border) => {
    if ((border.edge === 'top' || border.edge === 'between')
      && continuation.continuesFromPrevious) return [];
    if (border.edge === 'bottom' && continuation.continuesOnNext) return [];
    // Keep acquired rule positions and corner joins at owned ends. Only a
    // continuation cut truncates its side segments.
    const side = border.edge === 'left' || border.edge === 'right';
    return [{
      ...border,
      from: side && continuation.continuesFromPrevious
        ? { xPt: border.from.xPt, yPt: box.yPt }
        : translatePointY(border.from, deltaYPt),
      to: side && continuation.continuesOnNext
        ? { xPt: border.to.xPt, yPt: box.yPt + box.heightPt }
        : translatePointY(border.to, deltaYPt),
    }];
  });
  return { box, borders };
}

/** A cell paragraph in a fragment of a row split across pages: each overlay
 * aligned in the cell box (`word-layout-in-cell-reference-box`) returns to
 * the place it has without the box and travels with the paragraph again. The
 * same paragraph when it holds none. */
export function paragraphInSplitRow(paragraph: ParagraphLayout): ParagraphLayout {
  if (!paragraph.drawings.some((drawing) => drawing.anchorLayer?.splitRowTranslationPt)) return paragraph;
  const moved = new Map<string, PointPt>();
  const drawings = paragraph.drawings.map((drawing) => {
    const delta = drawing.anchorLayer?.splitRowTranslationPt;
    if (!delta) return drawing;
    for (const id of [drawing.id.replace(':drawing:', ':textbox:'), ...(drawing.textBoxIds ?? [])]) moved.set(id, delta);
    const { cellTopVertical: _cellTopVertical, splitRowTranslationPt: _translation, ...anchorLayer } = drawing.anchorLayer!;
    return Object.freeze({ ...translateDrawing(drawing, delta), anchorLayer: Object.freeze(anchorLayer) });
  });
  return Object.freeze({
    ...paragraph,
    drawings: Object.freeze(drawings),
    textBoxes: Object.freeze(paragraph.textBoxes.map((textBox) => {
      const delta = moved.get(textBox.id);
      return delta ? translateTextBox(textBox, delta) : textBox;
    })),
  });
}

/** Produces a continuation without reacquiring text or touching a measurer. */
const engineContinuations = new WeakSet<object>();

/** A continuation the engine builds for sliceParagraphLayout: a fresh literal
 * of primitives, frozen and recorded so a slice of an engine-built paragraph
 * at it may be sealed in place. */
export function engineContinuation(
  continuation: NonNullable<ParagraphLayout['continuation']>,
): NonNullable<ParagraphLayout['continuation']> {
  engineContinuations.add(Object.freeze(continuation));
  return continuation;
}

export function sliceParagraphLayout(
  acquired: ParagraphLayout,
  continuation: NonNullable<ParagraphLayout['continuation']>,
  id = `${acquired.id}:${continuation.lineStart}-${continuation.lineEnd}`,
): ParagraphLayout {
  const selected = acquired.lines.slice(continuation.lineStart, continuation.lineEnd);
  const first = selected[0];
  const last = selected.at(-1);
  // A continuation cut from lines measured earlier in the same flow (a table
  // cell slice starting at lineStart > 0) is placed in a new flow slice.
  // Preserve the acquired x/range geometry, but make its first retained line
  // own the same local y origin as the original paragraph so placement
  // translates one coherent coordinate space instead of carrying the
  // preceding page's consumed line offset. A body continuation is remeasured
  // at its new location (lineStart 0); its first line already sits where that
  // location's wrap places it (§20.4.2.20 topAndBottom skips the band), and
  // rebasing it would paint it inside a page-owned float's exclusion.
  const deltaYPt = continuation.continuesFromPrevious && continuation.lineStart > 0 && first
    ? acquired.flowBounds.yPt - first.bounds.yPt
    : 0;
  const rebasedSelected = deltaYPt === 0
    ? selected
    : selected.map((line) => translateLineY(line, deltaYPt));
  const rebasedFirst = rebasedSelected[0];
  const rebasedLast = rebasedSelected.at(-1);
  const lineInkBounds = rebasedFirst && rebasedLast ? {
    xPt: Math.min(...rebasedSelected.map((line) => line.bounds.xPt)),
    yPt: rebasedFirst.bounds.yPt,
    widthPt: Math.max(...rebasedSelected.map((line) => line.bounds.xPt + line.bounds.widthPt))
      - Math.min(...rebasedSelected.map((line) => line.bounds.xPt)),
    heightPt: rebasedLast.bounds.yPt + rebasedLast.bounds.heightPt - rebasedFirst.bounds.yPt,
  } : acquired.inkBounds;
  const decoration = sliceParagraphDecoration(
    acquired,
    selected,
    deltaYPt,
    continuation,
  );
  const drawingIds = new Set(selected.flatMap((line) => line.placements.flatMap((placement) =>
    placement.kind === 'drawing' ? [placement.drawingId] : [])));
  const drawings = acquired.drawings
    .filter((drawing) => drawingIds.has(drawing.id))
    .map((drawing) => drawing.anchorLayer?.verticalOwnership === 'page'
      ? drawing : translateDrawingY(drawing, deltaYPt));
  const cellContainmentBounds = unionLayoutRects(
    drawings
      .filter((drawing) => drawing.anchorLayer?.cellContainment === true)
      .map((drawing) => drawing.flowBounds),
  );
  const acquiredHostAnchorOccurrenceIds = new Set(acquired.drawings.flatMap((drawing) => {
    if (drawing.anchorLayer?.verticalOwnership !== 'host') return [];
    const occurrenceId = drawing.anchorLayer.acquisitionOccurrenceId
      ?? drawing.anchorLayer.occurrenceId;
    return occurrenceId === undefined ? [] : [occurrenceId];
  }));
  const retainedHostAnchorOccurrenceIds = new Set(drawings.flatMap((drawing) => {
    if (drawing.anchorLayer?.verticalOwnership !== 'host') return [];
    const occurrenceId = drawing.anchorLayer.acquisitionOccurrenceId
      ?? drawing.anchorLayer.occurrenceId;
    return occurrenceId === undefined ? [] : [occurrenceId];
  }));
  const resourceKeys = new Set(selected.flatMap((line) => line.placements.flatMap((placement) =>
    placement.kind === 'resource' ? [placement.resourceKey] : [])));
  for (const drawing of drawings) {
    for (const command of drawing.commands) {
      if (command.kind === 'resource') resourceKeys.add(command.resourceKey);
    }
  }
  const textBoxIds = new Set(drawings.flatMap((drawing) => [
    drawing.id.replace(':drawing:', ':textbox:'),
    ...(drawing.textBoxIds ?? []),
  ]));
  const stationaryTextBoxIds = new Set(drawings
    .filter((drawing) => drawing.anchorLayer?.verticalOwnership === 'page'
      || drawing.orientation === 'upright-physical')
    .flatMap((drawing) => drawing.textBoxIds ?? []));
  const drawingSourceKeys = new Set(drawings.map((drawing) =>
    stableFingerprint('source-occurrence', drawing.source)));
  const lineRangeStart = first?.range.start;
  const lineRangeEnd = last?.range.end;
  const {
    bookmarkStarts: acquiredBookmarkStarts,
    ...acquiredWithoutBookmarkStarts
  } = acquired;
  return finalizeParagraphLayout({
    ...acquiredWithoutBookmarkStarts,
    kind: 'paragraph', id,
    ...(!continuation.continuesFromPrevious && acquiredBookmarkStarts?.length
      ? { bookmarkStarts: acquiredBookmarkStarts }
      : {}),
    lines: acquired.lines,
    flowBounds: {
      ...acquired.flowBounds,
      yPt: acquired.flowBounds.yPt,
    },
    ...(acquired.clipBounds
      ? { clipBounds: translateRectY(acquired.clipBounds, deltaYPt) }
      : {}),
    spacing: {
      beforePt: continuation.continuesFromPrevious ? 0 : acquired.spacing.beforePt,
      afterPt: continuation.continuesOnNext ? 0 : acquired.spacing.afterPt,
      ...(acquired.spacing.borderBeforePt && !continuation.continuesFromPrevious
        ? { borderBeforePt: acquired.spacing.borderBeforePt } : {}),
      ...(acquired.spacing.borderAfterPt && !continuation.continuesOnNext
        ? { borderAfterPt: acquired.spacing.borderAfterPt } : {}),
    },
    inkBounds: decoration?.box ?? lineInkBounds,
    borders: decoration?.borders ?? acquired.borders
      .map((border) => ({
        ...border,
        from: translatePointY(border.from, deltaYPt),
        to: translatePointY(border.to, deltaYPt),
      })),
    resources: acquired.resources.filter((resource) => resourceKeys.has(resource.resourceKey)),
    drawings,
    cellContainmentBounds: cellContainmentBounds ?? undefined,
    textBoxes: acquired.textBoxes
      .filter((textBox) =>
        textBoxIds.has(textBox.id)
        || drawingSourceKeys.has(stableFingerprint('source-occurrence', textBox.source)))
      .map((textBox) => stationaryTextBoxIds.has(textBox.id)
        ? textBox : translateTextBoxY(textBox, deltaYPt)),
    events: lineRangeStart === undefined || lineRangeEnd === undefined
      ? []
      : acquired.events.filter((event) => event.offset >= lineRangeStart
        && (event.offset < lineRangeEnd
          || (!continuation.continuesOnNext && event.offset === lineRangeEnd))),
    exclusions: acquired.exclusions
      .filter((exclusion) => exclusion.verticalOwnership === 'page'
        || exclusion.anchorOccurrenceId === undefined
        || !acquiredHostAnchorOccurrenceIds.has(exclusion.anchorOccurrenceId)
        || retainedHostAnchorOccurrenceIds.has(exclusion.anchorOccurrenceId))
      .map((exclusion) => ({
        ...exclusion,
        bounds: exclusion.verticalOwnership === 'page'
          ? exclusion.bounds : translateRectY(exclusion.bounds, deltaYPt),
        polygon: exclusion.verticalOwnership === 'page'
          ? exclusion.polygon
          : exclusion.polygon.map((point) => translatePointY(point, deltaYPt)),
      })),
    anchorCollisions: (acquired.anchorCollisions ?? [])
      .filter((entry) => entry.verticalOwnership === 'page'
        || !acquiredHostAnchorOccurrenceIds.has(entry.occurrenceId)
        || retainedHostAnchorOccurrenceIds.has(entry.occurrenceId))
      .map((entry) => ({
        ...entry,
        bounds: entry.verticalOwnership === 'page'
          ? entry.bounds : translateRectY(entry.bounds, deltaYPt),
      })),
    ...(continuation.continuesOnNext
      ? { paragraphMark: undefined }
      : acquired.paragraphMark
        ? { paragraphMark: {
            ...acquired.paragraphMark,
            bounds: translateRectY(acquired.paragraphMark.bounds, deltaYPt),
            ...(acquired.paragraphMark.wrapBounds ? { wrapBounds: translateRectY(acquired.paragraphMark.wrapBounds, deltaYPt) } : {}),
          } }
        : {}),
    continuation,
  }, acquired, rebasedSelected,
  // Sealed only when every object it retains is engine-built: the acquired
  // paragraph has engine provenance and the engine built the continuation
  // (engineContinuation). A caller's continuation is retained as main
  // retains it, read through whenever the slice is read.
  hasEngineProvenance(acquired) && engineContinuations.has(continuation));
}
