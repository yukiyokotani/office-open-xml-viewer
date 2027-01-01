import type { ParagraphLayout, SourceRef } from './types.js';

export type ChargePartitionWork = (source: SourceRef, units: number) => void;

/** Where a line starts in its paragraph's source: a run and the offset in it. */
export type LineSourcePosition = Readonly<{ runIndex: number; offset: number }> | number | null;

/** Resolve a shaped cut back to its source run, independent of preceding
 * PAGE/NUMPAGES display lengths. A line cursor may be reused only when its
 * source cut is unchanged. A width change starts a fresh shaped suffix at
 * sourceContinuation instead; this guard protects reuse of a shaped epoch. */
export interface ParagraphContinuationIndex {
  readonly advances: Float64Array;
  readonly runStarts: ReadonlyMap<number, number>;
}

export function indexParagraph(block: ParagraphLayout, charge?: ChargePartitionWork): ParagraphContinuationIndex {
  charge?.(block.source, block.lines.length);
  const advances = new Float64Array(block.lines.length + 1);
  const runStarts = new Map<number, number>();
  const record = (runIndex: number, start: number) =>
    runStarts.set(runIndex, Math.min(runStarts.get(runIndex) ?? start, start));
  block.lines.forEach((line, index) => {
    const previous = block.lines[index - 1];
    const gap = previous ? Math.max(0, line.bounds.yPt - (previous.bounds.yPt + previous.advancePt)) : 0;
    advances[index + 1] = advances[index]! + gap + line.advancePt;
    if (!Number.isFinite(advances[index + 1])) throw new RangeError('Invalid footnote line advance');
    charge?.(block.source, line.placements.length);
    for (const placement of line.placements) {
      if (placement.kind === 'text' && placement.sourceRuns) {
        charge?.(block.source, placement.sourceRuns.length);
        for (const run of placement.sourceRuns) record(run.sourceRunIndex, run.range.start);
      } else if ((placement.kind === 'text' || placement.kind === 'resource')
        && placement.sourceRunIndex !== undefined) record(placement.sourceRunIndex, placement.range.start);
    }
  });
  return { advances, runStarts };
}

export function lineSourcePosition(block: ParagraphLayout, lineIndex: number,
  index: ParagraphContinuationIndex): LineSourcePosition {
  const line = block.lines[lineIndex];
  if (!line) return null;
  // Placements stand in visual order (UAX #9): the first one of a line with
  // right-to-left text may hold its end.
  let first: (typeof line.placements)[number] | undefined;
  for (const placement of line.placements) {
    if (placement.kind === 'text' && placement.role === 'numbering-marker') continue;
    if (!first || placement.range.start < first.range.start) first = placement;
  }
  // Coalesced glyph sequences retain each original run's ownership range.
  // sourceRunIndex alone names only the sequence's first run and would reject
  // an unchanged cut whenever an earlier resolved field changes display length.
  const owner = first?.kind === 'text'
    ? first.sourceRuns?.find(run => run.range.start <= first.range.start && first.range.start < run.range.end)
    : undefined;
  const runIndex = owner?.sourceRunIndex ?? (first && (first.kind === 'text' || first.kind === 'resource')
    ? first.sourceRunIndex : undefined);
  if (first && runIndex !== undefined) {
    const runStart = index.runStarts.get(runIndex) ?? first.range.start;
    return Object.freeze({ runIndex, offset: first.range.start - runStart });
  }
  // Atomic controls without source-run metadata use their occurrence offset.
  // A changed offset is rejected conservatively rather than guessing a cut.
  return line.range.start;
}

export function sameSourcePosition(a: LineSourcePosition, b: LineSourcePosition): boolean {
  return typeof a === 'object' && a !== null && typeof b === 'object' && b !== null
    ? a.runIndex === b.runIndex && a.offset === b.offset : a === b;
}

/** Whether two layouts of one paragraph start line `lineIndex` at the same
 * place of its text. */
export const startsLineAtSameSource = (a: ParagraphLayout, b: ParagraphLayout, lineIndex: number): boolean => a === b
  || sameSourcePosition(lineSourcePosition(a, lineIndex, indexParagraph(a)), lineSourcePosition(b, lineIndex, indexParagraph(b)));
