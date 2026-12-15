// WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: mode-15 justified and
// distributed paragraphs keep full-width punctuation at its natural cell. Each
// mark carries a compression capacity (LayoutTextSeg.punctuationCompressionCapacities);
// a line that overflows is admitted by the rule's arithmetic and then takes its
// overflow from the marks on it, in proportion to their capacity.

import { graphemeClusterOffsets } from '@silurus/ooxml-core';
import type { LayoutImageSeg, LayoutMathSeg, LayoutTabSeg, LayoutTextSeg } from './model.js';

type LineItem = LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg;
type Capacity = NonNullable<LayoutTextSeg['punctuationCompressionCapacities']>[number];

/** The capacity of one mark (px): what the selected face lets it lose, and
 * half of its run spacing, which Word compresses with the mark. */
function capacityPx(seg: LayoutTextSeg, entry: Capacity, scale: number): number {
  return Math.max(0, (-entry.adjustmentPt + (seg.charSpacing ?? 0) / 2) * scale);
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
export function onDemandLineFacts(line: readonly LineItem[], scale: number): OnDemandFacts {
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
      capacity += capacityPx(item, entry, scale);
      marks += 1;
    }
    cells += graphemeClusterOffsets(item.text).length + 1;
    earlierText = true;
  }
  return { capacity, marks, cells };
}

/** Facts of each prefix of `seg` placed after a line whose last item is text
 * (`afterText`); linear setup, constant-time lookups by UTF-16 prefix length. */
export function onDemandPrefixFacts(seg: LayoutTextSeg, scale: number, afterText: boolean):
  (prefixLength: number) => OnDemandFacts {
  const entries = (seg.punctuationCompressionCapacities ?? [])
    .filter((entry) => !entry.leading || leadingHasPredecessor(entry, afterText));
  const boundaries = [...graphemeClusterOffsets(seg.text), seg.text.length];
  return (prefixLength) => {
    let capacity = 0, marks = 0;
    for (const entry of entries) {
      if (entry.end > prefixLength) break;
      capacity += capacityPx(seg, entry, scale);
      marks += 1;
    }
    let cells = 0;
    for (const boundary of boundaries) {
      if (boundary > prefixLength) break;
      cells += 1;
    }
    return { capacity, marks, cells };
  };
}

/** Move `overflowPx` of an admitted line into the punctuation compressions of
 * its segments, in proportion to each mark's capacity: a closing mark loses its
 * trailing blank, an opening bracket its leading one (taken from the advance
 * of the grapheme before it). Returns the width removed (px). */
export function materializeOnDemandCompression(line: readonly LineItem[], overflowPx: number, scale: number): number {
  const total = onDemandLineFacts(line, scale).capacity;
  if (!(overflowPx > 0) || !(total > 0)) return 0;
  const factor = Math.min(1, overflowPx / total);
  const added = new Map<LayoutTextSeg, Array<{ end: number; adjustmentPt: number }>>();
  const add = (seg: LayoutTextSeg, end: number, px: number) => {
    let list = added.get(seg);
    if (!list) added.set(seg, list = []);
    list.push({ end, adjustmentPt: -px / scale });
  };
  let previousText: LayoutTextSeg | undefined;
  for (const item of line) {
    if (!('text' in item)) {
      previousText = undefined;
      continue;
    }
    if (item.text.length === 0) continue;
    for (const entry of item.punctuationCompressionCapacities ?? []) {
      const share = capacityPx(item, entry, scale) * factor;
      if (!(share > 0)) continue;
      if (!entry.leading) add(item, entry.end, share);
      else if (entry.end - 1 > 0) add(item, entry.end - 1, share);
      else if (previousText) add(previousText, previousText.text.length, share);
    }
    previousText = item;
  }
  let removed = 0;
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
