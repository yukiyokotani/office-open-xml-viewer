// WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: mode-15 justified and
// distributed paragraphs keep full-width punctuation at its natural cell. Each
// mark carries a compression capacity (LayoutTextSeg.punctuationCompressionCapacities);
// a line that overflows is admitted by the rule's arithmetic and then takes its
// overflow from the marks on it, in proportion to their capacity.

import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import { autoSpaceLeadingAdvancePx, segmentCharacterGridDeltaPx } from './advance.js';
import type { DocGridCtx, LayoutImageSeg, LayoutMathSeg, LayoutTabSeg, LayoutTextSeg } from './model.js';

type LineItem = LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg;
type Capacity = NonNullable<LayoutTextSeg['punctuationCompressionCapacities']>[number];

/** The capacity of one mark (px): what the selected face lets it lose, and
 * half of what the run spacing and a linesAndChars grid add to its cell
 * (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: half of the gridded cell, so
 * less than half an em on a narrowed grid and more on a widened one; the
 * grid controls with a trailing digit unit, whose admission only the marks
 * bound, pin it from charSpace -3426 to 6752). */
function capacityPx(seg: LayoutTextSeg, entry: Capacity, scale: number, grid: DocGridCtx | undefined): number {
  return Math.max(0, (-entry.adjustmentPt + (seg.charSpacing ?? 0) / 2) * scale
    + segmentCharacterGridDeltaPx(seg, grid, scale) / 2);
}

/** The WORD_EAST_ASIAN_AUTO_SPACE gap (px) before `seg` when text precedes it
 * on the line. WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND takes it as one
 * more cell of the line whose width an admitted overflow closes with the
 * marks: in the grid controls with autoSpaceDE/DN on, a digit unit mid-line
 * (a gap on each side) or last on the line moves each threshold by exactly
 * that, to within one 5-twip step. */
function autoSpaceGapPx(seg: LayoutTextSeg, scale: number, afterText: boolean): number {
  return afterText ? autoSpaceLeadingAdvancePx(seg, scale) : 0;
}

/** Graphemes of `text` that continue a Latin word (an ASCII letter or digit
 * after another). No justification gap opens inside such a word, so they are
 * no cells of the line (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND): with the
 * digit unit mid-line or last in the grid controls, every threshold follows N
 * counted this way, while counting every grapheme admits too little. See also
 * {@link trailingLatinWordStart}. */
export function latinWordContinuations(text: string): number {
  let count = 0;
  for (let index = 1; index < text.length; index += 1) {
    if (isLatinWordUnit(text.charCodeAt(index)) && isLatinWordUnit(text.charCodeAt(index - 1))) count += 1;
  }
  return count;
}

/** Offset of the Latin word that ends `text` (see
 * {@link latinWordContinuations}), or undefined when `text` does not end in
 * one. Such a word wraps whole, so it is the candidate cell p of the rule. */
export function trailingLatinWordStart(text: string): number | undefined {
  let start = text.length;
  while (start > 0 && isLatinWordUnit(text.charCodeAt(start - 1))) start -= 1;
  return start < text.length ? start : undefined;
}

function isLatinWordUnit(code: number): boolean {
  return (code >= 0x30 && code <= 0x39) || (code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a);
}

/** Capacity, mark count and cell count of a line, in px. */
export interface OnDemandFacts {
  readonly capacity: number;
  readonly marks: number;
  readonly cells: number;
}

/** An opening bracket compresses its leading blank, which needs a preceding
 * grapheme on the line to take the reduction. */
function leadingHasPredecessor(entry: Capacity, hasEarlierText: boolean): boolean {
  return entry.end - 1 > 0 || hasEarlierText;
}

/** Facts of the line placed so far. */
export function onDemandLineFacts(line: readonly LineItem[], scale: number, grid: DocGridCtx | undefined): OnDemandFacts {
  let capacity = 0, marks = 0, cells = 0;
  let earlierText = false;
  for (const item of line) {
    if (!('text' in item)) {
      cells += 1;
      earlierText = false;
      continue;
    }
    if (item.text.length === 0) continue;
    for (const entry of item.punctuationCompressionCapacities ?? []) {
      if (entry.leading && !leadingHasPredecessor(entry, earlierText)) continue;
      capacity += capacityPx(item, entry, scale, grid);
      marks += 1;
    }
    const gap = autoSpaceGapPx(item, scale, earlierText);
    if (gap > 0) {
      capacity += gap;
      cells += 1;
    }
    cells += graphemeClusterOffsets(item.text).length + 1 - latinWordContinuations(item.text);
    earlierText = true;
  }
  return { capacity, marks, cells };
}

/** Facts of each prefix of `seg` placed after a line whose last item is text
 * (`afterText`); linear setup, constant-time lookups by UTF-16 prefix length. */
export function onDemandPrefixFacts(seg: LayoutTextSeg, scale: number, afterText: boolean, grid: DocGridCtx | undefined):
  (prefixLength: number) => OnDemandFacts {
  const entries = (seg.punctuationCompressionCapacities ?? [])
    .filter((entry) => !entry.leading || leadingHasPredecessor(entry, afterText));
  const boundaries = [...graphemeClusterOffsets(seg.text), seg.text.length];
  const gap = autoSpaceGapPx(seg, scale, afterText);
  // Latin-word continuations before each UTF-16 offset.
  const continuations = new Uint32Array(seg.text.length + 1);
  for (let index = 1; index <= seg.text.length; index += 1) {
    continuations[index] = continuations[index - 1]! + (index >= 2
      && isLatinWordUnit(seg.text.charCodeAt(index - 1)) && isLatinWordUnit(seg.text.charCodeAt(index - 2)) ? 1 : 0);
  }
  return (prefixLength) => {
    let capacity = gap, marks = 0;
    for (const entry of entries) {
      if (entry.end > prefixLength) break;
      capacity += capacityPx(seg, entry, scale, grid);
      marks += 1;
    }
    let cells = gap > 0 ? 1 : 0;
    for (const boundary of boundaries) {
      if (boundary > prefixLength) break;
      cells += 1;
    }
    return { capacity, marks, cells: cells - continuations[Math.min(prefixLength, seg.text.length)]! };
  };
}

/** Move `overflowPx` of an admitted line into the punctuation compressions of
 * its segments, in proportion to each mark's capacity: a closing mark loses its
 * trailing blank, an opening bracket its leading one (taken from the advance
 * of the grapheme before it), and an automatic East Asian/Latin gap its own
 * width. Returns the width removed (px). */
export function materializeOnDemandCompression(
  line: readonly LineItem[],
  overflowPx: number,
  scale: number,
  grid: DocGridCtx | undefined,
): number {
  const total = onDemandLineFacts(line, scale, grid).capacity;
  if (!(overflowPx > 0) || !(total > 0)) return 0;
  const factor = Math.min(1, overflowPx / total);
  const added = new Map<LayoutTextSeg, Array<{ end: number; adjustmentPt: number }>>();
  const add = (seg: LayoutTextSeg, end: number, px: number) => {
    let list = added.get(seg);
    if (!list) added.set(seg, list = []);
    list.push({ end, adjustmentPt: -px / scale });
  };
  let removed = 0;
  let previousText: LayoutTextSeg | undefined;
  for (const item of line) {
    if (!('text' in item)) {
      previousText = undefined;
      continue;
    }
    if (item.text.length === 0) continue;
    const gapShare = autoSpaceGapPx(item, scale, previousText !== undefined) * factor;
    if (gapShare > 0) {
      item.autoSpaceLeadingPx = autoSpaceLeadingAdvancePx(item, scale) - gapShare;
      item.measuredWidth = (item.measuredWidth ?? 0) - gapShare;
      removed += gapShare;
    }
    for (const entry of item.punctuationCompressionCapacities ?? []) {
      const share = capacityPx(item, entry, scale, grid) * factor;
      if (!(share > 0)) continue;
      if (!entry.leading) add(item, entry.end, share);
      else if (entry.end - 1 > 0) add(item, entry.end - 1, share);
      else if (previousText) add(previousText, previousText.text.length, share);
    }
    previousText = item;
  }
  for (const [seg, list] of added) {
    const byEnd = new Map<number, number>();
    for (const entry of [...(seg.punctuationCompressions ?? []), ...list]) {
      byEnd.set(entry.end, (byEnd.get(entry.end) ?? 0) + entry.adjustmentPt);
    }
    seg.punctuationCompressions = Object.freeze([...byEnd.entries()]
      .sort((left, right) => left[0] - right[0])
      .map(([end, adjustmentPt]) => Object.freeze({ end, adjustmentPt })));
    const px = list.reduce((sum, entry) => sum - entry.adjustmentPt * scale, 0);
    seg.measuredWidth = (seg.measuredWidth ?? 0) - px;
    removed += px;
  }
  return removed;
}
