import type { Mark, MarkMatch, MarkSession, MarkStatus } from '@silurus/ooxml-core';
import { FindCursor, withFindColor } from '@silurus/ooxml-core/internal/find-controller';
import { cellLocation, type XlsxFindController, type XlsxMatchLocation, type XlsxResolvedMatch } from '../../find.js';
import { selectionStateFromReference, type XlsxPlace, type XlsxSelectionArea } from '../../selection.js';
import type { Worksheet } from '../../types.js';
import { MAX_WORKSHEET_COL, MAX_WORKSHEET_ROW } from '../grid-geometry.js';
import type { CellBounds } from './area-fragments.js';
import type { FindAdapter } from './find-adapter.js';

/** A place as the viewer finds it. */
interface FoundCells {
  status: MarkStatus;
  sheet: number;
  /** What to mark, also of a place that is not drawn now. */
  area?: CellBounds;
}

const isMark = (mark: XlsxPlace | Mark<XlsxPlace>): mark is Mark<XlsxPlace> =>
  typeof mark === 'object' && mark !== null && 'place' in mark;

/** The cells that a selection area or a reference names. */
function areaBounds(area: XlsxSelectionArea): CellBounds {
  const sheet = { top: 1, left: 1, bottom: MAX_WORKSHEET_ROW, right: MAX_WORKSHEET_COL };
  switch (area.kind) {
    case 'cells': return area;
    case 'rows': return { ...sheet, top: area.firstRow, bottom: area.lastRow };
    case 'columns': return { ...sheet, left: area.firstColumn, right: area.lastColumn };
    case 'sheet': return sheet;
  }
}

/** The cells of `area` with every merged cell that they touch, which the grid
 *  shows as one, also through another merged cell. Whole rows and columns stay as they are, as Excel selects them. */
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

  constructor(root: XlsxFindController, private readonly _viewer: FindAdapter) { super(root); }

  private get _names(): readonly string[] { return this._viewer.host.workbook()?.sheetNames ?? []; }

  async show(marks: readonly (XlsxPlace | Mark<XlsxPlace>)[]): Promise<MarkMatch<XlsxPlace, XlsxMatchLocation>[]> {
    if (this.disposed) return [];
    super.clear();
    const request = this.begin();
    this._marks = marks.map((mark) => structuredClone(isMark(mark) ? mark : { place: mark }));
    this._viewer.updateOverlay();
    if (this._marks.length === 0 || this._names.length === 0) return [];
    this.engage();
    const current = () => this.isCurrent(request);
    const found = await this._find(this._marks.keys(), current);
    // Once more: a call between the two steps can have replaced this one.
    return found && current() ? this._marks.map((_, index) => this._matchAt(index)) : [];
  }

  async reveal(markIndex: number): Promise<MarkMatch<XlsxPlace, XlsxMatchLocation> | null> {
    const reveal = ++this._reveals;
    const move = this._callMove();
    this._viewer.retireActivationOf(this);
    if (!this._marks[markIndex]) return null;
    // Begun before the lookup, so that the user can go elsewhere meanwhile.
    const signal = this._viewer.beginActivation(this);
    const current = () => !signal.aborted && reveal === this._reveals && this._isLastMove(move);
    // Rows can be hidden since the mark was looked up.
    if (!await this._find([markIndex], current) || !current()) return null;
    const match = this._matchAt(markIndex);
    const { sheet, area } = this._found[markIndex] as FoundCells;
    if (match.status !== 'shown' || !area) return match;
    this._makeActive(markIndex, move);
    await this._viewer.reveal(sheet, area, signal).catch((error) => { if (current()) throw error; });
    return current() ? match : null;
  }

  getClientRects(markIndex: number): DOMRect[] {
    const found = this._found[markIndex];
    return found?.area && !this._viewer.host.skipsSheet(found.sheet) ? this._viewer.clientRects(found.sheet, found.area) : [];
  }

  override clear(): void {
    super.clear();
    // Disposal clears too, and paints once itself.
    if (!this.disposed) this._viewer.updateOverlay();
  }

  override dispose(): void {
    if (this.disposed) return;
    super.dispose();
    this._viewer.updateOverlay();
  }

  protected override _publicAt(): null { return null; }

  /** A change of the hidden sheets leaves the marks. */
  protected override _drop(cancel: boolean, gone = cancel): void {
    if (!gone && this._marks.length > 0) return;
    super._drop(cancel);
    this._marks = [];
    this._found = [];
    this._reveals++;
    this._viewer.retireActivationOf(this);
  }

  /** Look up the marks `indices`, one sheet after the other, and draw those of
   *  a sheet at once. Whether the call is still `current` after that. */
  private async _find(indices: Iterable<number>, current: () => boolean): Promise<boolean> {
    const names = this._names;
    const bySheet = new Map<number, [index: number, area: CellBounds][]>();
    const settle = (index: number, status: MarkStatus, sheet: number, area?: CellBounds) => {
      this._found[index] = { status, sheet, area };
    };
    for (const index of indices) {
      const place: Partial<XlsxPlace> | null = this._marks[index].place;
      const sheet = names.indexOf(place?.sheet as string);
      const selection = typeof place?.ref === 'string' ? selectionStateFromReference(place.ref) : null;
      if (sheet < 0 || !selection) settle(index, 'not-found', sheet);
      // Sheet names are unique in a valid workbook; here either could be meant.
      else if (names.lastIndexOf(names[sheet]) !== sheet) settle(index, 'ambiguous', sheet);
      else {
        const wanted = bySheet.get(sheet) ?? [];
        wanted.push([index, areaBounds(selection.areas[0])]);
        bySheet.set(sheet, wanted);
      }
    }
    for (const [sheet, wanted] of bySheet) {
      await this._viewer.withSheet(sheet, (worksheet) => {
        if (!current()) return;
        const reachable = worksheet.parseError ? () => false : this._viewer.host.reachable(worksheet);
        for (const [index, named] of wanted) {
          const area = withMergedCells(named, worksheet.mergeCells);
          // A chart sheet has no cells.
          if (worksheet.isChartSheet) settle(index, 'not-found', sheet);
          else settle(index, reachable(area) ? 'shown' : 'not-drawn', sheet, area);
        }
      }).catch((error) => { if (current()) throw error; });
      if (!current()) return false;
      this._paint();
    }
    return current();
  }

  private _paint(): void {
    const names = this._names;
    this._matches = this._marks.flatMap(({ color }, index): XlsxResolvedMatch[] => {
      const found = this._found[index];
      if (!found?.area || color === null) return [];
      const { sheet, area } = found;
      return [withFindColor(
        { sheet, sheetName: names[sheet], row: area.top, col: area.left, text: '', term: index, area }, color)];
    });
    this._viewer.updateOverlay();
  }

  private _matchAt(markIndex: number): MarkMatch<XlsxPlace, XlsxMatchLocation> {
    const { status, sheet, area } = this._found[markIndex] as FoundCells;
    const match = { markIndex, place: structuredClone(this._marks[markIndex].place), status };
    if (status !== 'shown' || !area) return match;
    return this._viewer.host.skipsSheet(sheet) ? { ...match, status: 'not-drawn' }
      : { ...match, location: cellLocation(sheet, this._names[sheet], area.top, area.left) };
  }
}

/** A mark session of the viewer whose default find session is `root`. */
export function createXlsxMarkSession(
  root: XlsxFindController, viewer: FindAdapter,
): MarkSession<XlsxPlace, XlsxMatchLocation> {
  const cursor = new XlsxMarkCursor(root, viewer);
  return {
    show: (marks) => cursor.show(marks),
    reveal: (markIndex) => cursor.reveal(markIndex),
    getClientRects: (markIndex) => cursor.getClientRects(markIndex),
    clear: () => cursor.clear(),
    dispose: () => cursor.dispose(),
  };
}
