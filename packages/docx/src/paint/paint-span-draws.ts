import type { TextPlacement } from '../layout/types.js';

/** One fill of a piece in several paints (TextPlacement.paintSpans): the
 * operation `paintOps[op]` in the colour of `paintSpans[span]`, whole, or
 * under `clip`: stretches along the line from `bounds.xPt`, an absent bound
 * open. */
export type PaintSpanDraw = Readonly<{
  op: number;
  span: number;
  clip?: readonly Readonly<{ fromPt?: number; toPt?: number }>[];
}>;

const drawsByPlacement = new WeakMap<TextPlacement, readonly PaintSpanDraw[]>();

/** What paint fills for a piece that holds several paints, in this order:
 * that of `paintOps`, so glyphs that overlap lie over each other as in one
 * run (every pass of a run effect draws the list again). Read off the
 * placement as it is painted (its final operations, its clusters' ranges
 * and its spans with their retained stretches), never retained beside
 * them: whatever projected the piece's operations after layout (a split
 * into glyphs, another orientation), every operation is drawn once.
 *
 * An operation that names its span (TextPaintOp.paintSpan) is drawn in it.
 * Otherwise a cluster takes the span that names it (by index: source offsets may be
 * rebased, the piece's own clusters are not). An operation
 * whose clusters are all of one paint is drawn once, whole. One that holds
 * clusters of several is drawn once per paint, clipped to the stretches
 * (`intervals`) of the spans that own its clusters: each stretch begins
 * where layout retained it, the first is open to the left and the last to
 * the right, so the clips of one operation partition the line and every
 * bit of its ink is drawn exactly once (ink that overhangs a neighbouring
 * cluster takes that cluster's paint). Spans of equal colour and background
 * are one paint, drawn in the colour of the first.
 *
 * An operation is drawn at most once per distinct paint and per cluster it
 * holds, and every such draw shapes the whole operation (Canvas cannot draw
 * part of a shaped text): one operation in N distinct paints costs N times
 * its glyphs. Bounded by the operation's length, not linear in it. Computed
 * once per placement, linear in its clusters, operations and stretches
 * (and the order of a cut operation's stretches along the line). */
export function paintSpanDraws(placement: TextPlacement): readonly PaintSpanDraw[] {
  const cached = drawsByPlacement.get(placement);
  if (cached) return cached;
  const spans = placement.paintSpans ?? [];
  const { clusters } = placement;
  const owners: number[] = [];
  spans.forEach((span, index) => {
    for (let cluster = span.clusters.start; cluster < span.clusters.end; cluster += 1) owners[cluster] = index;
  });
  if (owners.length !== clusters.length || owners.includes(undefined as never)) {
    throw new Error('Retained paint spans do not cover the clusters of their piece');
  }
  // Spans of one colour over one background are one paint: the first of
  // them that owns a cluster draws for all.
  const firstOfPaint = new Map<string, number>();
  const paints: number[] = [];
  for (const owner of owners) {
    if (paints[owner] !== undefined) continue;
    const key = JSON.stringify([spans[owner]!.color, spans[owner]!.background ?? null]);
    if (!firstOfPaint.has(key)) firstOfPaint.set(key, owner);
    paints[owner] = firstOfPaint.get(key)!;
  }
  const draws: PaintSpanDraw[] = [];
  placement.paintOps.forEach((operation, op) => {
    // (The rest of a cluster, in the paint of the run it is in.)
    if (operation.paintSpan !== undefined && spans[operation.paintSpan]) {
      draws.push({ op, span: operation.paintSpan });
      return;
    }
    // The spans of the operation's clusters (operations need not be in
    // source order; a span's clusters are contiguous in it).
    let low = 0;
    let high = clusters.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (clusters[middle]!.range.end <= operation.range.start) low = middle + 1;
      else high = middle;
    }
    const members: number[] = [];
    for (let index = low; index < clusters.length && clusters[index]!.range.start < operation.range.end; index += 1) {
      if (members.at(-1) !== owners[index]) members.push(owners[index]!);
    }
    const first = paints[members[0] ?? owners[Math.min(low, clusters.length - 1)] ?? 0] ?? 0;
    if (members.every((member) => paints[member] === first)) {
      draws.push({ op, span: first });
      return;
    }
    // Their stretches along the line, in runs of one paint: each run is
    // drawn from where its first stretch begins to where the next run
    // does. A run without extent draws nothing.
    const stretches = members.flatMap((member) => spans[member]!.intervals.map((interval) =>
      ({ paint: paints[member]!, fromPt: interval.fromPt })))
      .sort((left, right) => left.fromPt - right.fromPt);
    const clips = new Map<number, { fromPt?: number; toPt?: number }[]>();
    let fromPt: number | undefined;
    for (let at = 0; at < stretches.length;) {
      const paint = stretches[at]!.paint;
      let end = at + 1;
      while (end < stretches.length && stretches[end]!.paint === paint) end += 1;
      const toPt = stretches[end]?.fromPt;
      if (fromPt === undefined || toPt === undefined || toPt > fromPt) {
        const clip = clips.get(paint) ?? [];
        const prior = clip.at(-1);
        // (Around a run without extent, two runs of one paint are one.)
        if (prior && fromPt !== undefined && prior.toPt === fromPt) {
          if (toPt === undefined) delete prior.toPt;
          else prior.toPt = toPt;
        } else {
          clip.push({ ...(fromPt !== undefined ? { fromPt } : {}), ...(toPt !== undefined ? { toPt } : {}) });
        }
        clips.set(paint, clip);
        fromPt = toPt;
      }
      at = end;
    }
    for (const [paint, clip] of clips) draws.push({ op, span: paint, clip });
  });
  drawsByPlacement.set(placement, draws);
  return draws;
}
