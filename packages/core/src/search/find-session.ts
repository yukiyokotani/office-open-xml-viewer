import type { FindMatch } from './find-match';
import type { FindMatchesOptions, FindQuery } from './text-index';

/**
 * One search in a viewer: a query, its matches in document order, their
 * highlights and one position among them. `findText`, `findNext`, `findPrev`
 * and `clearFind` work on the viewer's default session; `createFindSession`
 * adds a further one, which searches and moves independently of the others.
 * Pass an array for terms that are navigated and cleared together; create a
 * session for a search that lives independently.
 *
 * All sessions paint at once: created sessions in the order they were created,
 * the default session above them. Each session keeps its own position, and the
 * viewer paints one active match, on top: the last one that any session moved
 * to with `next` or `prev`.
 *
 * `find` waits until the document is completely laid out and returns the whole
 * list. Every session loses its matches and its position, and the query is not
 * run again, when a document is loaded, when a layout is published, when the
 * display of tracked changes changes (DOCX), when `setHiddenSlideMode` (PPTX)
 * or `setHiddenSheetMode` (XLSX) enters or leaves `'skip'`, and when the viewer
 * is destroyed. The session itself stays usable with the new document;
 * destroying the viewer disposes it.
 */
export interface FindSession<Loc = unknown, Place = unknown> {
  /** Replace the session's query, highlight the matches and reset its position.
   *  Resolves with `[]` when a later `find`, a `clear` or a change of the
   *  document replaced this search. An empty query clears the session. */
  find(query: FindQuery, options?: FindMatchesOptions): Promise<FindMatch<Loc, Place>[]>;
  /** Move to the next match, wrapping around, and reveal its page, slide or
   *  cell. Resolves with `null` when the session has no matches. */
  next(): Promise<FindMatch<Loc, Place> | null>;
  /** Move to the previous match, as {@link next} does to the next one. */
  prev(): Promise<FindMatch<Loc, Place> | null>;
  /** Drop the session's matches, highlights and position. */
  clear(): void;
  /** Clear the session and take it out of the viewer. Afterwards `find`
   *  resolves with `[]` and `next` and `prev` with `null`. */
  dispose(): void;
}
