import { UnitFindController } from '@silurus/ooxml-core/internal/find-controller';
import { runGlyphRects, runRectVisible } from './overlay-geometry.js';
import type { DocxTextRunInfo } from './renderer';

export interface DocxMatchLocation { page: number; }

function sameParagraph(left: DocxTextRunInfo['source'], right: DocxTextRunInfo['source']): boolean {
  return left === right || (left !== undefined && right !== undefined
    && left.story === right.story
    && left.storyInstance === right.storyInstance
    && left.path.length === right.path.length
    && left.path.every((step, index) => step === right.path[index]));
}

/** Whether a word may run from one run into the next. The index joins a page's
 * runs without a separator, so a paragraph end, a tab, an inline object and a
 * manual line break between them each end a word here. A word that layout
 * wrapped or hyphenated goes on: both of its parts come from one source run. */
function runsAdjoin(runs: DocxTextRunInfo[], left: number, right: number): boolean {
  const before = runs[left];
  const after = runs[right];
  if (!sameParagraph(before.source, after.source)) return false;
  for (let between = left + 1; between < right; between++) {
    if (runs[between].inlineContent !== undefined) return false;
  }
  // The lines of a turned (vertical) page advance along x.
  return before.sourceRunIndex === after.sourceRunIndex
    || (before.transform === undefined ? before.y === after.y : before.x === after.x);
}

/** DOCX names each unit as a page; search state and cancellation live in core. */
export class DocxFindController extends UnitFindController<DocxTextRunInfo, DocxMatchLocation> {
  constructor(count: () => number, collectRuns: (page: number) => Promise<DocxTextRunInfo[]>) {
    // A match is text a reader can see (overlay-geometry.ts): every glyph
    // it paints lies, at least in part, inside its clips, and it paints one.
    // An occurrence that takes in a hidden character is none, so the hidden
    // character cannot take a visible one away from the occurrence a reader
    // sees beside it.
    super(count, collectRuns, (page) => ({ page }), (runs, slices) => {
      let seen = false;
      for (const slice of slices) {
        const run = runs[slice.runIndex];
        if (run === undefined) return false;
        if (run.clips === undefined) {
          seen = true;
          continue;
        }
        const glyphs = runGlyphRects(run, slice.start, slice.end);
        if (!glyphs.every((rect) => runRectVisible(run, rect))) return false;
        seen ||= glyphs.length > 0;
      }
      return seen;
    }, undefined, runsAdjoin);
  }

  pageRuns(page: number): DocxTextRunInfo[] | undefined { return this.unitRuns(page); }
  setPageRuns(page: number, runs: DocxTextRunInfo[]): void { this.setUnitRuns(page, runs); }
  pageHighlights(page: number): ReturnType<DocxFindController['unitHighlights']> {
    return this.unitHighlights(page);
  }
  activePage(): number | null { return this.activeUnit(); }
}
