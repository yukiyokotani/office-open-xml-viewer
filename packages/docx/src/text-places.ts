import { textQuoteWriter } from '@silurus/ooxml-core';
import type { DocxPlace, DocxTextRunInfo } from './types.js';

/** What a run of the package's own readers has besides the public fields. */
export interface InternalTextRunInfo {
  /** The number of a footnote or endnote (find.ts). */
  readonly __noteReference?: true;
  /** Of the text of a paragraph: where the run starts in its block
   * (text-places.ts). Runs of a line are listed from left to right. */
  readonly __textStart?: number;
  /** How many blocks back the paragraph goes on from: none where it has text
   * before this page or column, more where the parser split it. */
  readonly __textFollows?: number;
}

/** What a rendered run tells about the paragraph that it belongs to. */
export type PlacedRun = Pick<DocxTextRunInfo & InternalTextRunInfo,
  'text' | 'source' | 'paragraphId' | '__textStart' | '__textFollows'>;

export interface PlacedSlice { readonly run: PlacedRun; readonly start: number; readonly end: number }

/** The text of one paragraph on the pages that were asked for. */
export interface ParagraphText {
  /** `slices` of its runs as places: one, unless the order of reading has other
   * text between them. */
  places(slices: readonly PlacedSlice[]): DocxPlace[];
}

interface OpenText extends ParagraphText {
  readonly runs: { run: PlacedRun; block: number; start: number }[];
  /** Where the runs of the last block start. */
  readonly starts: Set<number>;
  page: number;
  block: number;
}

/** The paragraphs of the `runs` of some pages, in ascending order, for each of
 * their runs. Runs without text that a place can name are in none. */
export function paragraphTextsOf(
  pages: Iterable<readonly [page: number, runs: Iterable<PlacedRun>]>,
): ReadonlyMap<PlacedRun, ParagraphText> {
  const result = new Map<PlacedRun, ParagraphText>();
  const open = new Map<string, OpenText>();
  for (const [page, runs] of pages) for (const run of runs) {
    const { source, text, __textStart: start, __textFollows: follows } = run;
    if (!source || start === undefined || text === '') continue;
    const key = (back: number) => [source.story, source.storyInstance, ...source.path.slice(0, -1), source.path.at(-1)! - back].join('/');
    let paragraph = open.get(key(0));
    // A header on the next page, or a repeated table row in the next column.
    if (paragraph && (paragraph.page < page - 1 || (paragraph.page < page && follows !== 0)
      || paragraph.starts.has(start))) paragraph = undefined;
    if (!paragraph && follows) {
      paragraph = open.get(key(follows));
      if (paragraph && paragraph.page < page - 1) paragraph = undefined;
      if (paragraph) {
        paragraph.block++;
        paragraph.starts.clear();
      }
    }
    paragraph ??= textFrom(run, page);
    paragraph.page = page;
    paragraph.starts.add(start);
    paragraph.runs.push({ run, block: paragraph.block, start });
    open.set(key(0), paragraph);
    result.set(run, paragraph);
  }
  return result;
}

function textFrom({ source, paragraphId, __textFollows: follows }: PlacedRun, page: number): OpenText {
  const { story, storyInstance, path } = source!;
  const runs: OpenText['runs'] = [];
  const indices = new Map<PlacedRun, number>();
  let write: ReturnType<typeof textQuoteWriter> | undefined;
  return {
    runs, starts: new Set(), page, block: 0,
    places: (slices) => {
      if (!write) {
        runs.sort((left, right) => left.block - right.block || left.start - right.start);
        for (const [runIndex, { run }] of runs.entries()) indices.set(run, runIndex);
        write = textQuoteWriter(runs.map(({ run }) => run), follows === undefined);
      }
      return write(slices.map(({ run, start, end }) => ({ runIndex: indices.get(run)!, start, end }))).map((quote) => ({
        ...(paragraphId === undefined ? { source: { story, storyInstance, path: [...path] } }
          : { paragraphId, story: { story, storyInstance } }),
        quote,
      }));
    },
  };
}
