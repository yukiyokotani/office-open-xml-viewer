import { UnitFindController } from '@silurus/ooxml-core/internal/find-controller';
import type { TextMatch } from '@silurus/ooxml-core';
import type { PptxTextRunInfo } from './renderer';
import type { InternalTextRunInfo } from './render/context';

export interface PptxMatchLocation { slide: number; }

/** Whether two runs are text of the same shape or the same table cell. Runtime
 * MCE previews have paint identities but no source-model locators, so the
 * paint index comes first. */
function sameSearchContainer(left: PptxTextRunInfo, right: PptxTextRunInfo): boolean {
  return (left.renderElementIndex ?? left.elementIndex) === (right.renderElementIndex ?? right.elementIndex) &&
    left.origin === right.origin &&
    left.shapeId === right.shapeId &&
    left.tableCell?.row === right.tableCell?.row &&
    left.tableCell?.column === right.tableCell?.column;
}

/** The index joins all runs of a slide, but each shape and each table cell is
 * a text of its own (DOCX has the same rule). Keep this format boundary in the
 * adapter. */
function matchStaysWithinSearchContainer(runs: PptxTextRunInfo[], slices: TextMatch['slices']): boolean {
  return slices.every((slice, index) => index === 0
    || sameSearchContainer(runs[slices[index - 1].runIndex], runs[slice.runIndex]));
}

/** Whether a word may run from one run into the next: the renderer marks the
 * runs that a tab, an equation, a manual line break, a paragraph end or a
 * space that wrapping dropped separates from the text before. An automatic wrap
 * inside a word does not end it. */
function runsAdjoin(runs: InternalTextRunInfo[], left: number, right: number): boolean {
  return !runs[right].__afterGap && sameSearchContainer(runs[left], runs[right]);
}

/** The default session of a viewer, or one forked from it. */
export type PptxFindSession = UnitFindController<PptxTextRunInfo, PptxMatchLocation>;

export class PptxFindController extends UnitFindController<PptxTextRunInfo, PptxMatchLocation> {
  constructor(
    count: () => number,
    collectRuns: (slide: number) => Promise<PptxTextRunInfo[]>,
    includeSlide?: (slide: number) => boolean,
  ) {
    super(count, collectRuns, (slide) => ({ slide }), matchStaysWithinSearchContainer, includeSlide, runsAdjoin);
  }

  slideRuns(slide: number): PptxTextRunInfo[] | undefined { return this.unitRuns(slide); }
  setSlideRuns(slide: number, runs: PptxTextRunInfo[]): void { this.setUnitRuns(slide, runs); }
  slideHighlights(slide: number): ReturnType<PptxFindController['unitHighlights']> {
    return this.unitHighlights(slide);
  }
  activeSlide(): number | null { return this.activeUnit(); }
}
