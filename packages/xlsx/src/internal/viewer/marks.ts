import type { Mark, MarkMatch, MarkSession, MarkStatus } from '@silurus/ooxml-core';
import { FindCursor, withFindColor } from '@silurus/ooxml-core/internal/find-controller';
import { formatA1 } from '../../a1.js';
import type { XlsxFindController, XlsxMatchLocation, XlsxResolvedMatch } from '../../find.js';
import { selectionStateFromReference, type XlsxPlace, type XlsxSelectionArea } from '../../selection.js';
import type { Worksheet } from '../../types.js';
import { MAX_WORKSHEET_COL, MAX_WORKSHEET_ROW } from '../grid-geometry.js';
import type { CellBounds } from './area-fragments.js';

/** A place as the viewer finds it. */
interface FoundCells {
  status: MarkStatus;
  sheet: number;
  /** What to mark, also of a place that is not drawn now. */
  area?: CellBounds;
}

/** What the marks of a viewer need from it. */
export interface XlsxMarkHost {
  sheetNames(): readonly string[];
  skipsSheet(sheet: number): boolean;
  /** Run `read` with a sheet as this viewer shows it, hidden rows included. */
  withSheet<T>(sheet: number, read: (worksheet: Worksheet) => T): Promise<T>;
  /** Whether scrolling can bring any of the cells into view. */
  reachable(worksheet: Worksheet, area: CellBounds): boolean;
  redraw(): void;
  /** Bring the cells into view, unless another navigation replaces this one. */
  reveal(sheet: number, area: CellBounds): Promise<void>;
  clientRects(sheet: number, area: CellBounds): DOMRect[];
}

const isMark = (mark: XlsxPlace | Mark<XlsxPlace>): mark is Mark<XlsxPlace> =>
  typeof mark === 'object' && mark !== null && 'place' in mark;

/** The cells that a selection area or a reference names. */
function areaBounds(area: XlsxSelectionArea): CellBounds {
  const sheet = { top: 1, left: 1, bottom: MAX_WORKSHEET_ROW, right: MAX_WORKSHEET_COL };
  switch (area.kind) {
    case 'cells': return { top: area.top, left: area.left, bottom: area.bottom, right: area.right };
    case 'rows': return { ...sheet, top: area.firstRow, bottom: area.lastRow };
    case 'columns': return { ...sheet, left: area.firstColumn, right: area.lastColumn };
    case 'sheet': return sheet;
  }
}

/** The cells of `area` with every merged cell that they touch, which the grid
 *  shows as one. Whole rows and columns stay as they are, as Excel selects them. */
function withMergedCells(area: CellBounds, merges: Worksheet['mergeCells']): CellBounds {
  const out = { ...area };
  const wholeRows = area.left === 1 && area.right === MAX_WORKSHEET_COL;
  const wholeColumns = area.top === 1 && area.bottom === MAX_WORKSHEET_ROW;
  if (wholeRows || wholeColumns) return out;
  for (let grown = true; grown;) {
    grown = false;
    for (const merge of merges) {
      if (merge.top > out.bottom || merge.bottom < out.top || merge.left > out.right || merge.right < out.left
        || (merge.top >= out.top && merge.bottom <= out.bottom && merge.left >= out.left && merge.right <= out.right)) continue;
      out.top = Math.min(out.top, merge.top);
      out.left = Math.min(out.left, merge.left);
      out.bottom = Math.max(out.bottom, merge.bottom);
      out.right = Math.max(out.right, merge.right);
      grown = true;
    }
  }
  return out;
}

/** One mark session among the sessions of the viewer's find root, which paints
 *  its marks with the matches. The cells are drawn from the live geometry, so
 *  marks need no new lookup when sizes, zoom or hidden rows change. */
class XlsxMarkCursor extends FindCursor<XlsxResolvedMatch, XlsxMatchLocation, XlsxPlace> {
  private _marks: readonly Mark<XlsxPlace>[] = [];
  private _found: (FoundCells | undefined)[] = [];
  private _reveals = 0;

  constructor(root: XlsxFindController, private readonly _host: XlsxMarkHost) { super(root); }

  async show(marks: readonly (XlsxPlace | Mark<XlsxPlace>)[]): Promise<MarkMatch<XlsxPlace, XlsxMatchLocation>[]> {
    if (this.disposed) return [];
    super.clear();
    const request = this.begin();
    this._marks = marks.map((mark) => structuredClone(isMark(mark) ? mark : { place: mark }));
    this._host.redraw();
    if (this._marks.length === 0 || this._host.sheetNames().length === 0) return [];
    this.engage();
    const current = () => this.isCurrent(request);
    try {
      await this._find(this._marks.keys(), current);
    } catch (error) {
      if (current()) throw error;
    }
    return current() ? this._marks.map((_, index) => this._matchAt(index)) : [];
  }

  async reveal(markIndex: number): Promise<MarkMatch<XlsxPlace, XlsxMatchLocation> | null> {
    const reveal = ++this._reveals;
    const move = this._callMove();
    const current = () => !this.disposed && reveal === this._reveals && this._isLastMove(move);
    if (!this._marks[markIndex]) return null;
    try {
      // Rows can be hidden since the mark was looked up.
      await this._find([markIndex], current);
      if (!current()) return null;
      const match = this._matchAt(markIndex);
      const { sheet, area } = this._found[markIndex] as FoundCells;
      if (match.status !== 'shown' || !area) return match;
      this._makeActive(markIndex, move);
      await this._host.reveal(sheet, area);
      return current() ? match : null;
    } catch (error) {
      if (current()) throw error;
      return null;
    }
  }

  getClientRects(markIndex: number): DOMRect[] {
    const found = this._found[markIndex];
    return found?.area && !this._host.skipsSheet(found.sheet) ? this._host.clientRects(found.sheet, found.area) : [];
  }

  override clear(): void {
    super.clear();
    // Disposal clears too, and paints once itself.
    if (!this.disposed) this._host.redraw();
  }

  override dispose(): void {
    if (this.disposed) return;
    super.dispose();
    this._host.redraw();
  }

  protected override _publicAt(): null { return null; }

  /** A change of the hidden sheets leaves the marks. */
  protected override _drop(cancel: boolean, gone = cancel): void {
    if (!gone && this._marks.length > 0) return;
    super._drop(cancel);
    this._marks = [];
    this._found = [];
    this._reveals++;
  }

  /** Look up the marks `indices`, one sheet after the other, and draw those of
   *  a sheet at once. */
  private async _find(indices: Iterable<number>, current: () => boolean): Promise<void> {
    const names = this._host.sheetNames();
    const bySheet = new Map<number, { index: number; area: CellBounds }[]>();
    for (const index of indices) {
      const place: Partial<XlsxPlace> | null = this._marks[index].place;
      const sheet = names.indexOf(place?.sheet as string);
      const selection = typeof place?.ref === 'string' ? selectionStateFromReference(place.ref) : null;
      if (sheet < 0 || !selection) this._found[index] = { status: 'not-found', sheet };
      // Sheet names are unique in a valid workbook; here either could be meant.
      else if (names.lastIndexOf(names[sheet]) !== sheet) this._found[index] = { status: 'ambiguous', sheet };
      else {
        const wanted = { index, area: areaBounds(selection.areas[0]) };
        const same = bySheet.get(sheet);
        if (same) same.push(wanted);
        else bySheet.set(sheet, [wanted]);
      }
    }
    for (const [sheet, wanted] of bySheet) {
      await this._host.withSheet(sheet, (worksheet) => {
        if (!current()) return;
        for (const { index, area: named } of wanted) {
          // A chart sheet has no cells.
          if (worksheet.isChartSheet) {
            this._found[index] = { status: 'not-found', sheet };
            continue;
          }
          const area = withMergedCells(named, worksheet.mergeCells);
          this._found[index] = {
            status: !worksheet.parseError && this._host.reachable(worksheet, area) ? 'shown' : 'not-drawn', sheet, area,
          };
        }
      });
      if (!current()) return;
      this._paint();
    }
  }

  private _paint(): void {
    const names = this._host.sheetNames();
    this._matches = this._marks.flatMap(({ color }, index): XlsxResolvedMatch[] => {
      const found = this._found[index];
      if (!found?.area || color === null) return [];
      const { sheet, area } = found;
      return [withFindColor(
        { sheet, sheetName: names[sheet], row: area.top, col: area.left, text: '', term: index, mark: { index, area } }, color)];
    });
    this._host.redraw();
  }

  private _matchAt(markIndex: number): MarkMatch<XlsxPlace, XlsxMatchLocation> {
    const { status, sheet, area } = this._found[markIndex] as FoundCells;
    const shown = status === 'shown' && area && !this._host.skipsSheet(sheet);
    return {
      markIndex,
      place: structuredClone(this._marks[markIndex].place),
      status: status === 'shown' && !shown ? 'not-drawn' : status,
      ...(shown ? {
        location: {
          sheet, sheetName: this._host.sheetNames()[sheet], ref: formatA1(area.top, area.left), row: area.top, col: area.left,
        },
      } : {}),
    };
  }
}

/** A mark session of the viewer whose default find session is `root`. */
export function createXlsxMarkSession(
  root: XlsxFindController, host: XlsxMarkHost,
): MarkSession<XlsxPlace, XlsxMatchLocation> {
  const cursor = new XlsxMarkCursor(root, host);
  return {
    show: (marks) => cursor.show(marks),
    reveal: (markIndex) => cursor.reveal(markIndex),
    getClientRects: (markIndex) => cursor.getClientRects(markIndex),
    clear: () => cursor.clear(),
    dispose: () => cursor.dispose(),
  };
}
