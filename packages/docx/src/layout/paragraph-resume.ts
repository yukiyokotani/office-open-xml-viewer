// The line breaking of a paragraph that runs over several pages, carried from
// one page to the next.
import type { LineBoundary } from '../line-layout.js';
import type { MeasuredParagraph } from '../paragraph-measure.js';
import { paragraphAcquisitionKey } from './paragraph-acquisition-key.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import type { ParagraphAcquisitionRuntimeCache } from './runtime-state.js';
import type { ParagraphAcquisitionInput } from './text.js';

/** The newest complete line breaking of a paragraph: the whole paragraph, or
 * all that was left of it where its width changed. One per paragraph, and only
 * of a paragraph that passes the end of its region, so that the retained lines
 * grow with the text and not with the pages. */
type BrokenParagraphs = WeakMap<ParagraphAcquisitionInput, Readonly<{ key: string; measured: MeasuredParagraph }>>;
const brokenParagraphs = new WeakMap<ParagraphAcquisitionRuntimeCache, BrokenParagraphs>();

/** The lines placed for paragraphs, for the tests that bound them. */
export const paragraphLineWork = { lines: 0 };

/** Whether the lines after a page break are those the paragraph had there
 * before: text, fields and breaks between no exclusions. A paragraph with a
 * field is keyed by its page (paragraphAcquisitionKey), so only the columns of
 * one page share its lines. A float places lines
 * by their position, and an object or a formula is sized with the lines it is
 * measured with. A line grid rounds heights, never positions, so it does not
 * matter here. */
function resumable(paragraph: ParagraphAcquisitionInput, options: ParagraphAcquisitionOptions): boolean {
  return options.exclusions.length === 0
    && options.placement.wrap === undefined
    && options.placement.noWrap !== true
    && (paragraph as Readonly<{ joinsNextParagraph?: boolean }>).joinsNextParagraph !== true
    && paragraph.runs.every((run) => run.type === 'text' || run.type === 'field' || run.type === 'break'
      || run.type === 'ptab');
}

/** The line-breaking inputs that a paragraph has in common on all its pages.
 * The space before belongs to its first page alone. */
function resumeKey(
  cache: ParagraphAcquisitionRuntimeCache, paragraph: ParagraphAcquisitionInput, options: ParagraphAcquisitionOptions,
): string {
  const { continuesFromPrevious: _continues, ...common } = options;
  return paragraphAcquisitionKey(
    cache, paragraph, { ...common, context: { ...options.context, spaceBeforePt: 0 } }, undefined, true);
}

/** Keeps the lines of a paragraph that passes the end of its region. */
export function retainBrokenParagraph(
  cache: ParagraphAcquisitionRuntimeCache,
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  measured: MeasuredParagraph,
): void {
  // A continuation asks again whether its own lines can keep to the
  // per-language tables (WORD_KINSOKU_TABLES), so it may break otherwise.
  if (measured.usesEstablishedRules || measured.lines.length < 2
    || measured.contentEndYPt <= (options.placement.clearStopYPt ?? Number.POSITIVE_INFINITY)
    || !resumable(paragraph, options)) return;
  let paragraphs = brokenParagraphs.get(cache);
  if (!paragraphs) brokenParagraphs.set(cache, paragraphs = new WeakMap());
  paragraphs.set(paragraph, { key: resumeKey(cache, paragraph, options), measured });
}

/** The lines from `boundary` on, without breaking the text again; undefined
 * where they are not known.
 *
 * With `continuedExtentPt` they end at the first line past that extent: no
 * region can hold more, so pagination decides the same as with all of them,
 * and a page does not plan the lines of the pages after it. A note reference
 * is charged to its page from all the lines, so a paragraph with one keeps
 * them. */
export function resumeBrokenParagraph(
  cache: ParagraphAcquisitionRuntimeCache,
  paragraph: ParagraphAcquisitionInput,
  options: ParagraphAcquisitionOptions,
  boundary: LineBoundary,
): MeasuredParagraph | undefined {
  const retained = brokenParagraphs.get(cache)?.get(paragraph);
  if (!retained || !resumable(paragraph, options)) return undefined;
  const { lines } = retained.measured;
  const start = 1 + lines.findIndex(({ layout: { consumedEnd } }) => consumedEnd !== undefined
    && consumedEnd.segIndex === boundary.segIndex && consumedEnd.charOffset === boundary.charOffset
    && consumedEnd.sourceTextStart === boundary.sourceTextStart
    && consumedEnd.trailingEmptyLine === boundary.trailingEmptyLine);
  // A line alone can be the paragraph mark's own (the empty line after a final
  // break), which is measured by another rule when it is not alone.
  if (start === 0 || start > lines.length - 2) return undefined;
  if (retained.key !== resumeKey(cache, paragraph, options)) return undefined;
  let end = lines.length;
  if (options.continuedExtentPt !== undefined
    && !paragraph.runs.some((run) => run.type === 'text' && run.noteRef !== undefined)) {
    let extentPt = 0;
    for (end = start; end < lines.length && extentPt <= options.continuedExtentPt; end += 1) {
      extentPt += lines[end]!.advancePt;
    }
  }
  const firstPhysicalLine = lines[start]!.layout.physicalLineIndex;
  return {
    ...retained.measured,
    requestedSpaceBeforePt: options.context.spaceBeforePt,
    requestedSpaceAfterPt: options.context.spaceAfterPt,
    lines: lines.slice(start, end).map((line) => Object.freeze({
      ...line,
      layout: firstPhysicalLine === undefined || line.layout.physicalLineIndex === undefined ? line.layout
        : Object.freeze({ ...line.layout, physicalLineIndex: line.layout.physicalLineIndex - firstPhysicalLine }),
    })),
  };
}
