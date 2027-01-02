export interface FitTextRun {
  /** §17.3.2.14 w:val — target region width in TWIPS. undefined ⇒ not a fitText run. */
  fitTextValTwips?: number;
  /** §17.3.2.14 w:id — links CONSECUTIVE fitText runs into ONE region.
   *  undefined ⇒ id 0 (WORD_FIT_TEXT_OMITTED_ID_LINKING). */
  fitTextId?: number | string;
  /** Code-point count of the run. */
  charCount: number;
  /** Natural glyph-advance SUM of the run in px (at the layout scale), BEFORE the
   *  §17.3.2.43 w:w scale and WITHOUT any §17.3.2.35 w:spacing pitch. */
  naturalWidthPx: number;
  /** §17.3.2.43 w:w horizontal glyph scale as a FRACTION (0.66 = 66%). undefined ⇒ 1. */
  charScale?: number;
}

export interface FitTextRegion {
  start: number;
  end: number;
  targetPx: number;
  naturalPx: number;
  charCount: number;
  perGapPx: number;
  trailingPadPx: number;
  /** Horizontal glyph scale the region applies on top of each run's w:w:
   *  `targetPx / naturalPx` when the region compresses, otherwise 1. */
  glyphScale: number;
}

/** The region id of a fitText run (`WORD_FIT_TEXT_OMITTED_ID_LINKING`): an
 *  omitted w:id is id 0. Integer ids compare by value (the XSD integer is
 *  arbitrary precision, so BigInt, not Number). */
function fitTextRegionId(id: number | string | undefined): string {
  if (id === undefined) return '0';
  const text = String(id).trim();
  return /^[+-]?\d+$/.test(text) ? BigInt(text).toString() : text;
}

/** Whether the run is to be fitted into a region. A width of zero (or less,
 * which no producer should write) holds no glyph at any size. §17.3.2.14 does
 * not say what it means, so the run keeps its own width. */
const hasFitWidth = (run: FitTextRun): boolean => run.fitTextValTwips !== undefined && run.fitTextValTwips > 0;

/** ECMA-376 §17.3.2.14. `scale` is px-per-pt. */
export function groupFitTextRegions(runs: FitTextRun[], scale: number): FitTextRegion[] {
  const regions: FitTextRegion[] = [];

  for (let start = 0; start < runs.length; ) {
    const first = runs[start];
    if (!hasFitWidth(first)) {
      start += 1;
      continue;
    }

    let end = start + 1;
    const id = fitTextRegionId(first.fitTextId);
    while (
      end < runs.length &&
      hasFitWidth(runs[end]) &&
      fitTextRegionId(runs[end].fitTextId) === id
    ) {
      end += 1;
    }

    let naturalPx = 0;
    let charCount = 0;
    for (let index = start; index < end; index += 1) {
      const run = runs[index];
      naturalPx += run.naturalWidthPx * (run.charScale ?? 1);
      charCount += run.charCount;
    }

    const targetPx = (first.fitTextValTwips! / 20) * scale;
    // ECMA-376 §17.3.2.14 requires the region to occupy exactly w:val and
    // describes compression as “decreasing the size of each character”.
    // `word-fit-text-inter-character-expansion`: expand a multi-character region
    // through inter-character gaps; a one-character region has no gap, so its
    // residual is trailing cell padding rather than glyph scaling. The same
    // rule compresses by scaling every glyph
    // horizontally by target / natural (composed with w:w), with no gap and no
    // padding, so the scaled glyphs tile the region exactly.
    const compresses = naturalPx > targetPx && naturalPx > 0;
    const glyphScale = compresses ? targetPx / naturalPx : 1;
    const perGapPx = compresses ? 0 : charCount > 1 ? (targetPx - naturalPx) / (charCount - 1) : 0;
    const trailingPadPx = compresses
      ? 0
      : targetPx - naturalPx - Math.max(0, charCount - 1) * perGapPx;

    regions.push({ start, end, targetPx, naturalPx, charCount, perGapPx, trailingPadPx, glyphScale });
    start = end;
  }

  return regions;
}
