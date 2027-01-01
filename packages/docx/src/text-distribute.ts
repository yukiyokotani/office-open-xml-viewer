// Justified-text slack distribution for the docx renderer.
//
// ECMA-376 / ISO-29500 §17.18.44 ST_Jc defines the "fill the line" alignments:
//
//   both (Justified)  "This type of justification shall only affect the inter-
//                      word spacing on each line, and not the inter-character
//                      spacing within each word when justifying its contents."
//   distribute        "This type of justification shall equally affect the
//                      inter-word spacing on each line as well as the inter-
//                      character spacing between each word ... an equal amount of
//                      additional character pitch shall be added to all
//                      characters on the line."
//
// The `both` clause "inter-word, not inter-character within each word" is written
// for LATIN script, where a word is a run of letters delimited by spaces. CJK has
// no inter-word spaces and each ideograph behaves as its own word, so an
// inter-CJK boundary is an inter-word boundary, not an intra-word one.
// `word-cjk-both-inter-character-expansion` records the resulting compatibility
// behavior: `both` widens ASCII word gaps and inter-CJK boundaries, but not the
// boundary between two Latin letters in one word.
//
// `distribute` also fills the paragraph's last line and adds pitch between the
// letters of a word. The RENDERER owns both: it decides which lines to justify,
// counts the openings between letters itself (line-slack.ts
// distributeCharacterSlack) and asks this module whether the line has a word gap
// at all. How much of the slack each opening takes is
// `word-justified-stretch-order`.
//
// The gap geometry itself lives in the shared kernel
// `@silurus/ooxml-core` → `distributeLineSlack` (packages/core/src/text/
// line-distribute.ts), which the pptx justifier shares too. This module is a thin
// docx adapter: it keeps the renderer's positional call shape and injects docx's
// whitespace predicate (U+0020 / U+3000, the core default) and the
// expansion-vs-compression gap rule (compression touches spaces only, never
// overlaps ideographs).
//
// Why a per-segment / per-character model: docx layout splits a paragraph into
// segments at spaces and style boundaries (splitTextForLayout), so a CJK phrase
// like "観察することで" is ONE segment with no internal spaces. Its inter-CJK
// gaps fall INSIDE the segment, between code points. The kernel walks the line's
// whole code-point stream and reports, per segment, where each gap falls:
// internal split points (to slice the glyph drawing) and a trailing-edge flag
// (the inter-segment boundary). The renderer applies `perGap` at each.

import {
  distributeLineSlack as distributeLineSlackCore,
  isCjkBreakChar,
  isSeaScriptCodePoint,
  type DistributeResult,
} from '@silurus/ooxml-core';

// Re-export the shared shapes so the renderer keeps importing them from here.
export type {
  DistributeSeg,
  DistributeResult,
  SegStretch,
} from '@silurus/ooxml-core';

/** The characters beside which a widened line opens gaps
 * (`word-justified-stretch-order`): every East Asian one, all but Hangul, or
 * none, U+3000 included. */
export type JustifiedGapCharacters = 'east-asian' | 'no-hangul' | 'word-spaces';

/** The {@link JustifiedGapCharacters} of a paragraph. `wordSpacesOnly` is
 * DocxCompatProfile.justifiesWordSpacesOnly. */
export function justifiedGapCharacters(alignment: string | null | undefined, wordSpacesOnly: boolean): JustifiedGapCharacters {
  return alignment === 'distribute' ? 'east-asian' : wordSpacesOnly ? 'word-spaces' : 'no-hangul';
}

/** Whether a gap opens beside `cp`. Paint widens these gaps, and
 * `word-mode15-justified-shares` counts them where it admits a line. */
export function opensJustifiedGap(cp: number, characters: JustifiedGapCharacters): boolean {
  return characters !== 'word-spaces' && isCjkBreakChar(cp)
    && !(characters === 'no-hangul' && cp >= 0xac00 && cp <= 0xd7a3);
}

/**
 * Distribute `slack` px across a justified line's gap opportunities (inter-word
 * spaces AND, for expansion, inter-CJK boundaries), per ECMA-376 §17.18.44.
 *
 * Thin positional adapter over the shared `distributeLineSlack` kernel; see
 * {@link DistributeResult} and the core docs for the gap model. docx's
 * whitespace set is U+0020 / U+3000 — exactly the kernel default — so no
 * whitespace predicate is injected.
 *
 * @param segments       The line's segments in LOGICAL (reading) order.
 * @param slack          availWidth - naturalWidth, px. >0 stretches; <0 compresses.
 * @param firstContentSi Index of the first segment holding non-whitespace content;
 *                       earlier (leading-indent / 字下げ) whitespace segments are
 *                       fixed. Pass 0 to disable the skip (e.g. under bidi).
 * @param lastDrawnSi    Index of the visually-final segment; it and the boundary
 *                       into it get no gap (EXACT match, not `>=`, for bidi).
 * @param minPerGap      Lower bound on a (negative) `perGap` when compressing.
 *                       Ignored when slack >= 0.
 * @param includeCJK     When true (default), inter-CJK boundaries open gaps too
 *                       (EXPANSION). When false, only inter-word spaces open gaps
 *                       — used for COMPRESSION (negative slack), where shrinking a
 *                       space is legitimate but overlapping two ideographs is not,
 *                       so the renderer passes includeCJK = slack > 0.
 * @param seaClusterGaps When true (jc=thaiDistribute, §17.18.44 "Thai Language
 *                       Justification"), a gap ALSO opens at every UAX#29
 *                       grapheme-cluster boundary interior to a Southeast-Asian
 *                       span (Thai/Lao/Khmer) whose both sides are SEA, so a
 *                       space-free Thai line is justified by widening inter-cluster
 *                       gaps (a combining mark stays glued to its base). Off for
 *                       `both`/`distribute` per
 *                       `word-thai-distribute-cluster-policy`.
 * @param clusterAdvanceWeights When given, each gap takes a share of the slack
 *                       proportional to this advance (pt) of the grapheme
 *                       cluster ending at the code point before it, and a SEA
 *                       cluster before a space run opens a gap too
 *                       (`word-thai-distribute-proportional-spread`).
 * @param gapCharacters  The characters whose boundaries an expansion opens
 *                       ({@link opensJustifiedGap}).
 * @param opensBeforeSpace Whether the boundary between such a character and a
 *                       space after it is a gap besides the space.
 * @returns The distribution, or `null` when nothing stretches.
 */
export function distributeLineSlack(
  segments: readonly { text?: string }[],
  slack: number,
  firstContentSi: number,
  lastDrawnSi: number,
  minPerGap = -Infinity,
  includeCJK = true,
  seaClusterGaps = false,
  clusterAdvanceWeights?: (segmentIndex: number, cpOffset: number) => number,
  gapCharacters: JustifiedGapCharacters = 'east-asian',
  opensBeforeSpace = true,
): DistributeResult | null {
  const isGapChar = (cp: number): boolean => includeCJK && opensJustifiedGap(cp, gapCharacters);
  return distributeLineSlackCore(segments, slack, {
    firstContentSi,
    lastDrawnSi,
    minPerGap,
    seaClusterGaps,
    // Proportional allocation by the advance of the cluster before each gap,
    // with the SEA cluster before a space opening its own gap.
    ...(clusterAdvanceWeights
      ? { isGapBeforeSpace: isSeaScriptCodePoint, gapWidth: (si: number, off: number) => clusterAdvanceWeights(si, off) }
      : seaClusterGaps ? {} : { atomicSpaceGaps: true,
        ...(opensBeforeSpace ? { isGapBeforeSpace: (cp: number, space: number) => isGapChar(cp) || isGapChar(space) } : {}) }),
    // Compression (includeCJK=false) opens spaces only; never narrow an inter-CJK
    // boundary, which would overlap ideographs.
    isGapChar,
    ...(includeCJK && gapCharacters === 'word-spaces' ? { isWhitespace: (cp: number) => cp === 0x20 } : {}),
  });
}

/** The px total actually applied by a {@link DistributeResult} = perGap summed
 *  over every gap it opened (interior splits + inter-segment trailing gaps).
 *  Negative for compression. The drawn line width is `Σ measuredWidth + this`. */
export function distributedDelta(dist: DistributeResult | null): number {
  if (!dist) return 0;
  let delta = 0;
  for (const stretch of dist.perSeg.values()) {
    delta += stretch.internalStretch;
    if (stretch.trailingGap) delta += stretch.trailingDelta ?? dist.perGap;
  }
  return delta;
}
