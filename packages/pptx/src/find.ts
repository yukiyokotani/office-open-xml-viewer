import { UnitFindController } from '@silurus/ooxml-core/internal/find-controller';
import type { TextMatch } from '@silurus/ooxml-core';
import type { PptxTextRunInfo } from './renderer';
import type { InternalTextRunInfo } from './render/context';
import { pptxPlaceOf, textContainersOf } from './places.js';
import type { PptxPlace } from './types';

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
export type PptxFindSession = UnitFindController<PptxTextRunInfo, PptxMatchLocation, PptxPlace>;

export class PptxFindController extends UnitFindController<PptxTextRunInfo, PptxMatchLocation, PptxPlace> {
  private readonly _widths = new WeakMap<readonly PptxTextRunInfo[], number>();

  constructor(
    count: () => number,
    collectRuns: (slide: number) => Promise<PptxTextRunInfo[]>,
    includeSlide?: (slide: number) => boolean,
    slideId: (slide: number) => number | undefined = () => undefined,
  ) {
    super(count, collectRuns, (slide) => ({ slide }), matchStaysWithinSearchContainer, includeSlide, runsAdjoin,
      (slide, runs, slices) => {
        const container = textContainersOf(runs).byRun[slices[0].runIndex];
        const place = container && pptxPlaceOf(slide, slideId(slide), container, slices);
        // Runs are searched from left to right. Where a line also has text in
        // the other direction, a match can have parts that no quote names alone.
        const text = slices.map(({ runIndex, start, end }) => runs[runIndex].text.slice(start, end)).join('');
        return place?.quote?.text.length === text.replace(/[\t\n\v\r]/g, '').length ? place : undefined;
      });
  }

  slideRuns(slide: number): PptxTextRunInfo[] | undefined { return this.unitRuns(slide); }
  setSlideRuns(slide: number, runs: PptxTextRunInfo[]): void { this.setUnitRuns(slide, runs); }
  /** The CSS width of the slide that `runs` were collected at, which are those
   *  of an earlier zoom until the slide is rendered again. */
  runsWidth(runs: readonly PptxTextRunInfo[]): number | undefined { return this._widths.get(runs); }
  noteWidth(runs: readonly PptxTextRunInfo[], width: number): void { this._widths.set(runs, width); }
  slideHighlights(slide: number): ReturnType<PptxFindController['unitHighlights']> {
    return this.unitHighlights(slide);
  }
  activeSlide(): number | null { return this.activeUnit(); }
}
