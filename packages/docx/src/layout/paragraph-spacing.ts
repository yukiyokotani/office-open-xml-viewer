import {
  WORD_FIXED_PARAGRAPH_AUTO_SPACING_STORED_MARGINS,
  WORD_FIXED_PARAGRAPH_SPACING_ADDITIVE_GAP,
  WORD_HTML_PARAGRAPH_AUTO_SPACING,
} from './line-compatibility.js';
import type { ParagraphSpacingLayout } from './types.js';
export interface ParagraphSpacingParticipant {
  readonly contextualSpacing?: boolean;
  readonly styleId?: string | null;
}

/**
 * How the space after one paragraph and the space before the next combine:
 * the ECMA-376 §17.3.1.33 maximum, or their sum under
 * doNotUseHTMLParagraphAutoSpacing (WORD_FIXED_PARAGRAPH_SPACING_ADDITIVE_GAP).
 */
export type ParagraphGapFold = 'maximum' | 'additive';

/** The fold named by a document compatibility profile, or carried by a
 * retained paragraph layout acquired under that profile. */
export function paragraphGapFoldOf(
  carrier: Readonly<{ additiveParagraphGap?: boolean }>,
): ParagraphGapFold {
  void WORD_FIXED_PARAGRAPH_SPACING_ADDITIVE_GAP;
  return carrier.additiveParagraphGap === true ? 'additive' : 'maximum';
}

/**
 * ECMA-376 §17.3.1.33 paragraph gap, with the per-side
 * `w:contextualSpacing` suppression from §17.3.1.9.
 *
 * The returned value is the complete distance between the preceding line block
 * and the current line block. Callers use this one rule for ordinary flow,
 * table-cell block folds, frames and DrawingML/WPS text boxes.
 *
 * Both folds share one model: the previous paragraph contributes its space
 * after, and the current one its space before; under the maximum fold the
 * current contribution is only what exceeds the previous after. A
 * contextualSpacing side (same style on both paragraphs) removes its own
 * contribution (WORD_CONTEXTUAL_SPACING_PER_SIDE). The additive fold
 * (WORD_FIXED_PARAGRAPH_SPACING_ADDITIVE_GAP) keeps the whole space before;
 * its contextualSpacing cases were measured to follow the same model.
 */
export function paragraphGapPt(
  previous: ParagraphSpacingParticipant | null,
  current: ParagraphSpacingParticipant,
  previousAfterPt: number,
  currentBeforePt: number,
  fold: ParagraphGapFold,
): number {
  if (!previous) return currentBeforePt;
  const sameStyle = !!(previous.styleId && previous.styleId === current.styleId);
  const dropPrevious = contextualSpacingDropsAfter(previous, current);
  const dropCurrent = !!(sameStyle && current.contextualSpacing);
  const previousContributionPt = dropPrevious ? 0 : previousAfterPt;
  if (dropCurrent) return previousContributionPt;
  return previousContributionPt + (fold === 'additive'
    ? currentBeforePt
    : Math.max(currentBeforePt - previousAfterPt, 0));
}

/** The space before and after a retained cell paragraph that meet its
 * neighbours: its w:spacing alone. WORD_PARAGRAPH_BORDER_FLOW_RESERVATION
 * adds the border reservation to them, never overlaps the two. */
export function authoredParagraphSpacing(
  spacing: ParagraphSpacingLayout | undefined,
): Readonly<{ beforePt: number; afterPt: number }> {
  return {
    beforePt: (spacing?.beforePt ?? 0) - (spacing?.borderBeforePt ?? 0),
    afterPt: (spacing?.afterPt ?? 0) - (spacing?.borderAfterPt ?? 0),
  };
}

/** Whether contextual spacing (§17.3.1.9) removes the space after `previous`
 * before `next`. */
export function contextualSpacingDropsAfter(
  previous: ParagraphSpacingParticipant, next: ParagraphSpacingParticipant,
): boolean {
  return !!(previous.contextualSpacing && previous.styleId && previous.styleId === next.styleId);
}

/** Cursor adjustment expressed from the shared total-gap authority. */
export function paragraphGapAdjustment(
  previous: ParagraphSpacingParticipant | null,
  current: ParagraphSpacingParticipant,
  previousAfterPt: number,
  currentBeforePt: number,
  fold: ParagraphGapFold,
): { readonly suppressBefore: boolean; readonly overlap: number } {
  const gapPt = paragraphGapPt(previous, current, previousAfterPt, currentBeforePt, fold);
  const suppressBefore = gapPt <= previousAfterPt;
  return {
    suppressBefore,
    overlap: previousAfterPt + (suppressBefore ? 0 : currentBeforePt) - gapPt,
  };
}

/** Automatic (HTML) paragraph margin of {@link WORD_HTML_PARAGRAPH_AUTO_SPACING}. */
const WORD_HTML_AUTO_SPACING_PT = 14;

interface AutomaticSpacingParagraph {
  readonly type?: string;
  readonly spaceBefore?: number;
  readonly spaceAfter?: number;
  readonly beforeAutospacing?: boolean;
  readonly afterAutospacing?: boolean;
  readonly numbering?: Readonly<{ numId: number; abstractNumId?: number }> | null;
}

/**
 * Where a paragraph sits for {@link WORD_HTML_PARAGRAPH_AUTO_SPACING}: whether
 * it opens or closes a box whose edges drop automatic margins, and whether its
 * adjacent sibling paragraphs belong to the same list (abstract definition).
 * The default (no neighbourhood) is a standalone paragraph.
 */
export interface AutomaticSpacingNeighbourhood {
  readonly dropBefore: boolean;
  readonly dropAfter: boolean;
}

const STANDALONE: AutomaticSpacingNeighbourhood = Object.freeze({ dropBefore: false, dropAfter: false });

function sameList(
  a: AutomaticSpacingParagraph | undefined,
  b: AutomaticSpacingParagraph | undefined,
): boolean {
  const first = a?.type === undefined || a.type === 'paragraph' ? a?.numbering : null;
  const second = b?.type === undefined || b.type === 'paragraph' ? b?.numbering : null;
  if (!first || !second) return false;
  // One list is one abstract definition: numIds that share it continue one
  // counter (§17.9.15). A numId without an abstract reference is its own list.
  return first.abstractNumId !== undefined || second.abstractNumId !== undefined
    ? first.abstractNumId === second.abstractNumId
    : first.numId === second.numId;
}

/**
 * Neighbourhood of `blocks[index]` inside one sibling sequence (a story body,
 * a cell, a text box). `edges` says whether the sequence's start and end are
 * box edges that drop automatic margins: both edges of a table cell, and the
 * start of the document body, a header or a text box
 * (WORD_HTML_PARAGRAPH_AUTO_SPACING (2)). Only an
 * immediately adjacent paragraph counts as a list neighbour, so a table or a
 * hoisted page break in between separates the items.
 */
export function automaticSpacingNeighbourhood(
  blocks: readonly AutomaticSpacingParagraph[],
  index: number,
  edges: Readonly<{ start: boolean; end: boolean }>,
): AutomaticSpacingNeighbourhood {
  const current = blocks[index];
  const dropBefore = (edges.start && index === 0) || sameList(blocks[index - 1], current);
  const dropAfter = (edges.end && index === blocks.length - 1) || sameList(current, blocks[index + 1]);
  return dropBefore || dropAfter ? { dropBefore, dropAfter } : STANDALONE;
}

/**
 * ECMA-376 §17.3.1.33 gives an active automatic flag priority over the stored
 * before/after values (including line-unit values) and delegates the amount
 * to the consumer's HTML paragraph policy; Part 4 §14.8.3.15 repeats that
 * while doNotUseHTMLParagraphAutoSpacing is off. The amount and where it
 * applies are not specified (the Microsoft implementation notes on §17.3.1.33
 * cover only line-unit inheritance); {@link WORD_HTML_PARAGRAPH_AUTO_SPACING}
 * records the compatibility evidence: 14pt per automatic side whatever the
 * font size, dropped at the box edges and between same-list items that
 * `neighbourhood` reports. Explicit false, and every non-automatic side,
 * retains the stored value.
 *
 * Part 4 §14.8.3.15 specifies 5pt/10pt under the fixed compatibility setting.
 * WORD_FIXED_PARAGRAPH_AUTO_SPACING_STORED_MARGINS records the approved Word
 * deviation: that setting preserves the stored resolved pair (and no edge or
 * list suppression is observed or applied). Missing values remain zero;
 * line-unit interpretation stays at its existing parser owner. The same
 * setting makes adjacent spacing add (paragraphGapPt 'additive' fold), a
 * document-level fact read from the compatibility profile, not from flags.
 * Resolve at the immutable model boundary, before both pagination and line
 * acquisition consume the same pair; paint and paragraph-gap folding do not
 * need to know about automatic flags.
 */
export function resolveAutomaticParagraphMarginsPt(
  paragraph: Readonly<{
    spaceBefore?: number;
    spaceAfter?: number;
    beforeAutospacing?: boolean;
    afterAutospacing?: boolean;
  }>,
  fixed: boolean,
  neighbourhood: AutomaticSpacingNeighbourhood = STANDALONE,
): Readonly<{ spaceBefore: number; spaceAfter: number }> {
  void WORD_FIXED_PARAGRAPH_AUTO_SPACING_STORED_MARGINS;
  void WORD_HTML_PARAGRAPH_AUTO_SPACING;
  if (fixed) return { spaceBefore: paragraph.spaceBefore ?? 0, spaceAfter: paragraph.spaceAfter ?? 0 };
  return {
    spaceBefore: paragraph.beforeAutospacing === true
      ? (neighbourhood.dropBefore ? 0 : WORD_HTML_AUTO_SPACING_PT) : paragraph.spaceBefore ?? 0,
    spaceAfter: paragraph.afterAutospacing === true
      ? (neighbourhood.dropAfter ? 0 : WORD_HTML_AUTO_SPACING_PT) : paragraph.spaceAfter ?? 0,
  };
}
