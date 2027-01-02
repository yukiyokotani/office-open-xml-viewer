import { UnitFindController } from '@silurus/ooxml-core/internal/find-controller';
import { runGlyphRects, runRectVisible } from './overlay-geometry.js';
import type { DocxTextRunInfo } from './renderer';
import { paragraphTextsOf } from './text-places.js';
import type { InternalTextRunInfo } from './text-run-projection';
import type { DocxPlace } from './types';

export interface DocxMatchLocation { page: number; }

type InternalDocxTextRunInfo = DocxTextRunInfo & InternalTextRunInfo;

/** Whether two paragraphs stand in the same text: the body, one cell, one text
 * box, note, header or footer. The last step of a path is the paragraph's own
 * place there. A run without a source (authored-locations.ts) can be anywhere. */
function sameContainer(left: DocxTextRunInfo['source'], right: DocxTextRunInfo['source']): boolean {
  return !left || !right || (left.story === right.story
    && left.storyInstance === right.storyInstance
    && left.path.length === right.path.length
    && left.path.every((step, index) => index === left.path.length - 1 || step === right.path[index]));
}

function sameParagraph(left: DocxTextRunInfo['source'], right: DocxTextRunInfo['source']): boolean {
  return left === right || (left !== undefined && right !== undefined
    && sameContainer(left, right) && left.path.at(-1) === right.path.at(-1));
}

/** From the start of `before` to the start of `after`: along the line, which
 * advances on the run's own axis, and across it. */
function lineOffset(before: DocxTextRunInfo, after: DocxTextRunInfo): { along: number; across: number } {
  const matrix = /^matrix\(([^,]+), ([^,]+)/.exec(before.transform ?? '');
  const [alongX, alongY] = matrix ? [Number(matrix[1]), Number(matrix[2])]
    : before.transform === undefined ? [1, 0] : [0, before.transform === 'rotate(-90deg)' ? -1 : 1];
  const x = after.x - before.x;
  const y = after.y - before.y;
  return { along: alongX * x + alongY * y, across: alongX * y - alongY * x };
}

/** Whether a word may run from one run into the next. The index joins a page's
 * runs without a separator, so a paragraph end, a tab, an inline object, a
 * list label (text of no source run), a note's number and a manual line break
 * between them each end a word here. A word that layout wrapped goes on: both of
 * its parts come from one source run or from two that follow each other, where
 * a manual break is a source run between them. (An authored soft hyphen or a
 * hidden deletion is one too, so a word wrapped right there ends.) So does one
 * that a paragraph without an end of its own (a deleted paragraph mark, a
 * dropped capital) shares with the paragraph it abuts on the line. */
function runsAdjoin(runs: InternalDocxTextRunInfo[], left: number, right: number): boolean {
  const before = runs[left];
  const after = runs[right];
  const paragraph = sameParagraph(before.source, after.source);
  if (before.__noteReference || after.__noteReference || (!paragraph && !sameContainer(before.source, after.source))
    || (before.sourceRunIndex === undefined) !== (after.sourceRunIndex === undefined)) return false;
  for (let between = left + 1; between < right; between++) {
    if (runs[between].inlineContent !== undefined) return false;
  }
  const { along, across } = lineOffset(before, after);
  const sameLine = Math.abs(across) < 0.01;
  const rtl = before.direction === 'rtl';
  // Words are listed from left to right, so where the direction changes the
  // two runs do not meet in reading order, and the space between them can be
  // listed elsewhere. Of two right-to-left runs the end of the later meets the
  // start of the earlier, if no space stands between their boxes.
  if (rtl !== (after.direction === 'rtl')) return false;
  if (rtl) return sameLine && along - before.w < 0.01 && !/\s$/u.test(after.text) && !/^\s/u.test(before.text);
  if (!paragraph) return sameLine && Math.abs(along - before.w) < 0.01;
  return sameLine || before.sourceRunIndex === after.sourceRunIndex
    || (before.sourceRunIndex ?? NaN) + 1 === after.sourceRunIndex;
}

/** The default session of a viewer, or one forked from it. */
export type DocxFindSession = UnitFindController<DocxTextRunInfo, DocxMatchLocation, DocxPlace>;

/** DOCX names each unit as a page; search state and cancellation live in core. */
export class DocxFindController extends UnitFindController<DocxTextRunInfo, DocxMatchLocation, DocxPlace> {
  private readonly _texts = new WeakMap<readonly DocxTextRunInfo[], ReturnType<typeof paragraphTextsOf>>();

  constructor(count: () => number, collectRuns: (page: number) => Promise<DocxTextRunInfo[]>) {
    // The index joins all runs of a page, but a match stays within one text
    // (PPTX has the same rule). It is text a reader can see (overlay-geometry.ts): every glyph
    // it paints lies, at least in part, inside its clips, and it paints one.
    // An occurrence that takes in a hidden character is none, so the hidden
    // character cannot take a visible one away from the occurrence a reader
    // sees beside it.
    super(count, collectRuns, (page) => ({ page }), (runs, slices) => {
      let seen = false;
      for (const [index, slice] of slices.entries()) {
        const run = runs[slice.runIndex];
        if (run === undefined) return false;
        if (index > 0 && !sameContainer(runs[slices[index - 1].runIndex].source, run.source)) return false;
        if (run.clips === undefined) {
          seen = true;
          continue;
        }
        const glyphs = runGlyphRects(run, slice.start, slice.end);
        if (!glyphs.every((rect) => runRectVisible(run, rect))) return false;
        seen ||= glyphs.length > 0;
      }
      return seen;
    }, undefined, runsAdjoin, (page, runs, slices) => {
      let texts = this._texts.get(runs);
      if (!texts) this._texts.set(runs, texts = paragraphTextsOf([[page, runs]]));
      const parts = slices.map(({ runIndex, start, end }) => ({ run: runs[runIndex], start, end }));
      const text = texts.get(parts[0].run);
      // A place is in one paragraph. The page can have been rendered again.
      if (!text || parts.some(({ run }) => texts.get(run) !== text)) return undefined;
      // Runs are searched from left to right. Where a line also has text in the
      // other direction, a match can have parts that no quote names alone.
      const places = text.places(parts);
      return places.length === 1 ? places[0] : undefined;
    });
  }

  pageRuns(page: number): DocxTextRunInfo[] | undefined { return this.unitRuns(page); }
  setPageRuns(page: number, runs: DocxTextRunInfo[]): void { this.setUnitRuns(page, runs); }
  pageHighlights(page: number): ReturnType<DocxFindController['unitHighlights']> {
    return this.unitHighlights(page);
  }
  activePage(): number | null { return this.activeUnit(); }
}
