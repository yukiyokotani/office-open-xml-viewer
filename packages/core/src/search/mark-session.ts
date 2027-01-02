/**
 * Places shown in a document: the application names them, the viewer finds and
 * highlights them and brings them into view. The types are generic over `Place`, how a
 * format names a spot in its file, and `Loc`, the location that its find
 * matches have as well.
 */

/** A place with its own highlight colour. */
export interface Mark<Place> {
  place: Place;
  /** CSS background of the mark. Omit to use `findHighlightColors.match`. With
   *  `null` the mark is never painted, also when it is the active one; it can
   *  still be brought into view and measured. */
  color?: string | null;
}

/**
 * What became of a mark:
 * - `shown`: the place was found and is drawn.
 * - `not-drawn`: the place exists, but nothing of it is visible, for example on
 *   a hidden sheet or in a paragraph without text.
 * - `not-found`: there is no such container, or its text does not have the quote
 *   at the named occurrence or with the named surroundings.
 * - `ambiguous`: several containers or occurrences fit the place.
 */
export type MarkStatus = 'shown' | 'not-drawn' | 'not-found' | 'ambiguous';

/** An axis-aligned box on a page or slide, in fractions (0 to 1) of its width
 *  and height from the top left corner. */
export interface MarkBox {
  /** Zero-based page or slide index. */
  index: number;
  x: number;
  y: number;
  width: number;
  height: number;
}

/** What `show` found out about one mark. */
export interface MarkMatch<Place, Loc> {
  /** The mark's position in the list given to `show`. */
  markIndex: number;
  place: Place;
  status: MarkStatus;
  /** Where the mark begins, when it is shown. */
  location?: Loc;
  /** What a shown mark covers, on every page it is drawn on, also those out of
   *  view; what reaches beyond the page is cut off. Not given for cells. */
  boxes?: readonly MarkBox[];
}

/**
 * One list of marks in a viewer. The application owns the list, its order and
 * its meaning; the viewer resolves the marks, draws them and brings them into
 * view.
 *
 * Sessions are independent of each other and of find, and all paint at once. The
 * viewer has one active match: the last one that any of them moved to.
 *
 * Marks stay when the layout changes: they are looked up and painted again, and
 * results handed out before describe the earlier layout. Loading a document
 * drops them; the session stays usable with the new one.
 */
export interface MarkSession<Place, Loc> {
  /** Replace the session's marks. Resolves with one entry per mark, in the order
   *  given, once all are looked up; each is painted as soon as its page is laid
   *  out and nothing later can make it ambiguous. Resolves with `[]` when a later
   *  `show`, `clear`, `dispose` or document load replaced this call. */
  show(marks: readonly (Place | Mark<Place>)[]): Promise<MarkMatch<Place, Loc>[]>;
  /** Bring the mark into view and make it the viewer's one active match.
   *  Resolves once this mark is looked up, without waiting for the others, with
   *  its state now rather than that of `show`. Nothing moves when its status is
   *  not `shown`. Resolves with `null` when there is no such index, or when a
   *  newer `reveal`, `show`, `clear`, `dispose` or document load replaced this
   *  call, or a later call moved to another match of the viewer, such as
   *  `findNext`. */
  reveal(markIndex: number): Promise<MarkMatch<Place, Loc> | null>;
  /** Where a shown mark is now, in CSS pixels of the browser's client area.
   *  Only what is drawn at the moment of the call is measured, so the list is
   *  empty for a mark on a page that is out of view or not rendered yet. While
   *  marks are looked up again, in a new layout or where a zoom wraps the text
   *  otherwise, they stay drawn and measured where the page is as before. */
  getClientRects(markIndex: number): DOMRect[];
  /** Drop the marks and their highlights, the active one included. */
  clear(): void;
  /** Clear the session and take it out of the viewer. Afterwards `show`
   *  resolves with `[]` and `reveal` with `null`. */
  dispose(): void;
}
