// WORD_MODE15_JUSTIFIED_SHARES: a justified line of compatibility mode 15 that
// holds East Asian text is narrowed by its U+0020, by the marks of
// punctuation-on-demand.ts and by its automatic gaps together. One admission
// serves a whole unit, a joined group and a split prefix; the closed line is
// narrowed by the same parts (pass-operations.ts settleJustifiedShares).

import { graphemeClusterOffsets, isCjkBreakChar } from '@silurus/ooxml-core';
import { wordJustifiedLineShrink, wordJustifiedSharesAdmit } from '../layout/line-compatibility.js';
import { opensJustifiedGap } from '../text-distribute.js';
import { charScaleFactor, leadingAutoSpacePx } from './advance.js';
import { textBreakForbidden } from './kinsoku.js';
import { lineGapModel, type LineGapModel } from './line-gaps.js';
import type { LayoutSeg, LayoutTextSeg } from './model.js';
import { gapSegment, justifiedCompressionApplies, markMayHang, type PassOperationState } from './pass-operations.js';
import { continuesFixedUnit, isTabBoundary, onDemandUnitFacts } from './punctuation-on-demand.js';

type State = Pick<PassOperationState, 'breakerState' | 'strAdvance' | 'availW' | 'scale' | 'characterGrid'
  | 'kinsoku' | 'overflowPunct' | 'cjkClosingMarkHang' | 'justifiedCompression' | 'justifiedShares' | 'baseRtl' | 'widthPolicy'
  | 'lineEndIdeographicSpaceHangs'>;

/** One grapheme cluster of the line, or an item that is not text. */
interface Cell { readonly item: number; readonly start: number; readonly end: number; readonly text?: string }

const eastAsian = (text: string | undefined): boolean => text !== undefined && isCjkBreakChar(text.codePointAt(0)!);

/** Whether the line may end between two clusters because one of them is East
 * Asian (§17.3.1.16). */
function eastAsianBreak(state: Pick<State, 'kinsoku'>, before: string, after: string): boolean {
  return (eastAsian(before) || eastAsian(after))
    && !(state.kinsoku.enabled && textBreakForbidden(before, after.codePointAt(0), state.kinsoku, undefined));
}

/** {@link eastAsianBreak} at the seam between two segments. U+3000 that
 * hangs at the line end stays with the text before it. */
export function mayBreakBetween(state: Pick<State, 'kinsoku' | 'lineEndIdeographicSpaceHangs'>, before: LayoutSeg, after: LayoutSeg): boolean {
  if (!('text' in before) || !('text' in after) || after.joinPrev || after.hardJoinPrev) return false;
  if (state.lineEndIdeographicSpaceHangs === true && /^\u3000+$/u.test(after.text)) return false;
  const last = [...before.text.slice(-2)].at(-1);
  return last !== undefined && after.text !== '' && eastAsianBreak(state, last, after.text);
}

/** The paragraphs of WORD_MODE15_JUSTIFIED_SHARES. */
export function justifiedSharesApply(state: Pick<State, 'justifiedShares' | 'justifiedCompression' | 'baseRtl'
  | 'widthPolicy' | 'characterGrid'>): boolean {
  return state.justifiedShares !== undefined && justifiedCompressionApplies(state);
}

export function holdsEastAsianText(items: readonly LayoutSeg[]): boolean {
  for (const item of items) {
    if (!('text' in item)) continue;
    for (const character of item.text) if (eastAsian(character)) return true;
  }
  return false;
}

/** The index of the item that holds the last of the {@link visibleCells},
 * undefined where that is not text. */
function lastVisibleItem(items: readonly LayoutSeg[], ideographicSpaceHangs: boolean): number | undefined {
  for (let index = items.length - 1; index >= 0; index -= 1) {
    const item = items[index]!;
    if (!('text' in item)) return undefined;
    if ((ideographicSpaceHangs ? /[^ \u3000]/u : /[^ ]/u).test(item.text)) return index;
  }
  return undefined;
}

/** What follows the last tab of the line, without the spaces that end it
 * (U+3000 only where it hangs, as in gapSegment). */
function visibleCells(items: readonly LayoutSeg[], ideographicSpaceHangs: boolean): Cell[] {
  const cells: Cell[] = [];
  items.forEach((item, index) => {
    if (isTabBoundary(item)) cells.length = 0;
    if (!('text' in item)) {
      cells.push({ item: index, start: 0, end: 0 });
      return;
    }
    if (item.text.length === 0) return;
    const starts = [0, ...graphemeClusterOffsets(item.text), item.text.length];
    for (let at = 0; at + 1 < starts.length; at += 1) {
      const [start, end] = [starts[at]!, starts[at + 1]!];
      cells.push({ item: index, start, end, text: item.text.slice(start, end) });
    }
  });
  while (cells.at(-1)?.text === ' ' || (ideographicSpaceHangs && cells.at(-1)?.text === '\u3000')) cells.pop();
  return cells;
}

/** Judge the line with `unit` after it (text segments, each at its measured
 * width): undefined where another rule decides. `shrinkPx` is what the line can
 * give for its overflow. `gapAfterPx` is the automatic gap between the unit
 * and the East Asian text after it. */
export function justifiedShares(state: State, unit: readonly LayoutSeg[], gapAfterPx = 0): {
  readonly overflowPx: number; readonly shrinkPx: number; readonly admitted: boolean; readonly model: LineGapModel;
} | undefined {
  const { breakerState: breaker, scale } = state;
  if (!justifiedSharesApply(state) || breaker.currentLine.length === 0 || unit.some((item) => !('text' in item))) return undefined;
  const items: LayoutSeg[] = [...breaker.currentLine, ...unit];
  if (!holdsEastAsianText(items)) return undefined;
  if (breaker.justifiedGapModel?.segmentCount !== breaker.currentLine.length) {
    breaker.justifiedGapModel = lineGapModel(breaker.currentLine.map((item) => gapSegment(state, item)), undefined, false);
  }
  const model = lineGapModel(unit.map((item) => gapSegment(state, item)), breaker.justifiedGapModel, false);
  const overflowPx = model.visibleWidthPx - state.availW();
  const lastItemIndex = lastVisibleItem(items, state.lineEndIdeographicSpaceHangs === true);
  if (lastItemIndex === undefined) return undefined;
  // A unit that fits asks nothing of the line.
  if (!(overflowPx > 0)) return { overflowPx: 0, shrinkPx: 0, admitted: true, model };
  const cells = visibleCells(items, state.lineEndIdeographicSpaceHangs === true);
  // {@link lastVisibleItem} found it: it is text.
  const last = cells.at(-1)! as Cell & { readonly text: string };
  const lastInUnit = last.item - breaker.currentLine.length;
  // Hanging spaces alone add nothing to what the line holds.
  if (lastInUnit < 0) return { overflowPx, shrinkPx: overflowPx, admitted: true, model };
  const widthPx = (from: number, to: number): number => {
    let sum = 0;
    for (let at = from; at < to;) {
      const { item, start } = cells[at]!;
      while (at + 1 < to && cells[at + 1]!.item === item) at += 1;
      const segment = items[item] as LayoutTextSeg;
      sum += state.strAdvance(segment, segment.text.slice(0, cells[at]!.end))
        - (start > 0 ? state.strAdvance(segment, segment.text.slice(0, start)) : 0);
      at += 1;
    }
    return sum;
  };
  const lastItem = items[last.item] as LayoutTextSeg;
  // A last mark that may hang gives its whole cell, any other half of it.
  const hangs = markMayHang(state, lastItem, last.text, () => last.start, cells.at(-2)?.text, () => undefined);
  const facts = onDemandUnitFacts(breaker.currentLine, unit.slice(0, lastInUnit + 1).map((segment, index) => ({
    segment, text: index < lastInUnit ? (segment as LayoutTextSeg).text : lastItem.text.slice(0, hangs ? last.start : last.end),
  })), scale, state.characterGrid);
  const spacesPx = model.S - facts.gaps - (facts.gapsBeforeTab ?? 0);
  const shrinkPx = wordJustifiedLineShrink({ spaces: spacesPx, marks: facts.capacity - facts.gaps, gaps: facts.gaps + gapAfterPx })
    + (hangs ? widthPx(cells.length - 1, cells.length) : 0);
  if (overflowPx > shrinkPx + 1e-6) return { overflowPx, shrinkPx, admitted: false, model };
  // What would move to the next line, back to the last place the line may end.
  let first = cells.length - 1;
  for (; first > 0; first -= 1) {
    const [before, cell] = [cells[first - 1]!, cells[first]!];
    const segment = items[cell.item] as LayoutTextSeg;
    // WORD_KOREAN_WORD_BREAKS: a word moves whole.
    if (cell.start > 0 ? segment.wholeWord
      : segment.joinPrev && (segment.wholeWord || (items[before.item] as LayoutTextSeg).wholeWord)) continue;
    if (before.text === undefined || before.text === ' ' || eastAsianBreak(state, before.text, cell.text!)) break;
    if (cell.start === 0 && cell.item === breaker.currentLine.length && !segment.joinPrev && !segment.hardJoinPrev) break;
  }
  let end = first;
  while (end > 0 && cells[end - 1]!.text === ' ') end -= 1;
  const separatorPx = widthPx(end, first);
  const gapPx = first > 0 && cells[first]!.start === 0 ? leadingAutoSpacePx(state, items[cells[first]!.item] as LayoutTextSeg) : 0;
  // The boundaries that WORD_JUSTIFIED_STRETCH_ORDER opens, also where a
  // space follows the character but not after one. An automatic gap widens as
  // such.
  const opens = (text: string): boolean => opensJustifiedGap(text.codePointAt(0)!, state.justifiedShares!);
  let boundaryEmPx = 0;
  for (let at = 1; at < end; at += 1) {
    const [before, cell] = [cells[at - 1]!, cells[at]!];
    if (before.text === undefined || cell.text === undefined) continue;
    const beside = opens(cell.text) && before.text !== ' ' ? cell : opens(before.text) ? before : undefined;
    if (!beside || continuesFixedUnit(items[cell.item] as LayoutTextSeg, cell.start)
      || (cell.start === 0 && leadingAutoSpacePx(state, items[cell.item] as LayoutTextSeg) > 0)) continue;
    const segment = items[beside.item] as LayoutTextSeg;
    boundaryEmPx += (segment.fontSize * charScaleFactor(segment) + (segment.charSpacing ?? 0)) * scale;
  }
  return {
    overflowPx, shrinkPx, model,
    admitted: wordJustifiedSharesAdmit({
      overflow: overflowPx,
      shrink: shrinkPx,
      room: widthPx(end, cells.length) - overflowPx,
      spaces: Math.max(0, spacesPx - separatorPx),
      gaps: Math.max(0, facts.gaps - gapPx),
      boundaryEms: boundaryEmPx,
    }),
  };
}
