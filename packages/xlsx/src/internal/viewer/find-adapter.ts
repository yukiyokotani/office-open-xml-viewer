import type { FindHighlightColors, FindMatch, FindMatchesOptions, FindQuery, FindSession, MarkSession } from '@silurus/ooxml-core';
import { findSessionHandle } from '@silurus/ooxml-core/internal/find-controller';
import type { Worksheet } from '../../types.js';
import type { XlsxWorkbook } from '../../workbook.js';
import { acquireXlsxWorksheet, xlsxCellDisplayTexts } from '../../workbook.js';
import { HEADER_W, HEADER_H, getGridGeometryForWorksheet } from '../../renderer.js';
import {
  XlsxFindController,
  type FindCell,
  type FindSheetCells,
  type XlsxMatchLocation,
} from '../../find.js';
import type { XlsxPlace } from '../../selection.js';
import type { SheetOverlayHost } from '../sheet-surface.js';
import type { CellBounds } from '../merged-cells.js';
import { areaFragments, visiblePanes, type CellRect } from './area-fragments.js';
import { createXlsxMarkSession } from './marks.js';

const DEFAULT_FIND_HIGHLIGHT = 'color-mix(in srgb, #ffb300 8%, transparent)';
const DEFAULT_FIND_ACTIVE_HIGHLIGHT = 'color-mix(in srgb, #fb8c00 8%, transparent)';

/** Resolve an XLSX find box without altering a caller-provided CSS background.
 *  `termColor` is the colour a match's term asked for; it replaces the match
 *  colour, but never the active one. */
export function findHighlightOverlayStyle(
  active: boolean,
  colors: FindHighlightColors = {},
  termColor?: string,
): { border: string; background: string } {
  const accent = active ? '#fb8c00' : '#ffb300';
  const custom = active ? colors.active : termColor ?? colors.match;
  const background = custom ?? (active ? DEFAULT_FIND_ACTIVE_HIGHLIGHT : DEFAULT_FIND_HIGHLIGHT);
  return { border: `2px solid ${custom ?? accent}`, background };
}

/** Workbook access, geometry and navigation the find adapter uses. */
export interface FindAdapterHost {
  readonly ownerDocument: Document;
  readonly overlayHost: SheetOverlayHost;
  readonly canvasArea: HTMLDivElement;
  workbook(): XlsxWorkbook | null;
  sheetCount(): number;
  worksheet(): Worksheet | null;
  currentSheet(): number;
  /** Whether the viewer leaves this sheet out, so find does too. */
  skipsSheet(index: number): boolean;
  scale(): number;
  highlightColors(): FindHighlightColors | undefined;
  cellRect(row: number, col: number): CellRect | null;
  screenX(logicalX: number, width: number): number;
  goToSheet(index: number, signal?: AbortSignal): Promise<void>;
  /** Deliver a failure no caller awaits. */
  reportError(error: unknown): void;
  /** The offset the grid is drawn at. */
  scrollOffset(): { x: number; y: number };
  /** Run `read` with a sheet as the viewer shows it, hidden rows included. */
  withSheet(index: number, read: (worksheet: Worksheet) => void): Promise<void>;
  /** A test whether scrolling can bring any of some cells of a sheet into view. */
  reachable(worksheet: Worksheet): (area: CellBounds) => boolean;
  /** Bring cells into view, on another sheet too, unless `signal` aborts. */
  revealCells(sheet: number, area: CellBounds, signal: AbortSignal): Promise<void>;
  /** Scroll so a cell is in view (Excel's find behaviour: in-view cells stay). */
  scrollCellIntoView(row: number, col: number): void;
}

/**
 * IX2 find for the workbook viewer: adapts the format-neutral
 * {@link XlsxFindController} to worksheet leases (the whole-sheet search
 * source) and draws the find-highlight overlay for the displayed sheet.
 */
export class FindAdapter {
  private activationController?: AbortController;
  /** The session whose match the pending activation reveals. */
  private activatingCursor?: object;
  /** Workbook that the latest find() searched, or the latest marks name cells
   *  of (null before any). */
  private searchedWorkbook: XlsxWorkbook | null = null;

  /** The default session, and through it all others; survives sheet switches. */
  readonly controller: XlsxFindController;

  constructor(readonly host: FindAdapterHost) {
    this.controller = new XlsxFindController(
      () => host.sheetCount(),
      (sheet) => host.workbook()?.sheetNames[sheet] ?? '',
      (sheet) => this.collectSheetCells(sheet),
    );
  }

  /** Every non-empty cell of a sheet with its rendered display text (the find
   *  source). Reads the parsed worksheet model directly — no render — so search
   *  covers the whole sheet, not just the on-screen viewport. A cell's text is
   *  formatted when the search reads it, never ahead of it, so the search can
   *  give the host a turn in the middle of a large sheet; the worksheet stays
   *  leased until the search releases the source. */
  private async collectSheetCells(sheet: number): Promise<FindSheetCells> {
    const wb = this.host.workbook();
    if (!wb || this.host.skipsSheet(sheet)) return [];
    const lease = await acquireXlsxWorksheet(wb, sheet);
    const ws = lease.worksheet;
    return {
      *[Symbol.iterator](): Iterator<FindCell> {
        const displayTexts = wb[xlsxCellDisplayTexts](ws);
        for (const row of ws.rows) {
          for (const cell of row.cells) {
            // The unconstrained display text under the effective number format
            // (conditional formatting included); the shorter General forms
            // paint may show at the cell's width (issue #2179) are computed
            // only if the search asks for them.
            // A cell that shows nothing is passed on as well: the search
            // takes its turns of the host between the cells it reads.
            const { text, alternates } = displayTexts(cell);
            yield alternates
              ? { row: cell.row, col: cell.col, text, alternates }
              : { row: cell.row, col: cell.col, text };
          }
        }
      },
      release: lease.release,
    };
  }

  /** Drop the matches and position of every session. Marks go only with the
   *  workbook, which is `gone`. */
  invalidate(gone = true): void {
    if (gone) this.searchedWorkbook = null;
    this.retireActivation();
    this.controller.invalidate(true, gone);
  }

  /** Drop find state unless it was produced by a search of `workbook`. */
  invalidateUnlessFor(workbook: XlsxWorkbook): void {
    if (this.searchedWorkbook !== workbook) this.invalidate();
  }

  /** Cancel pending activation without dropping matches on manual navigation. */
  retireActivation(signal?: AbortSignal): void {
    if (this.activationController?.signal === signal) return;
    this.activationController?.abort();
    this.activationController = undefined;
    this.activatingCursor = undefined;
  }

  /** Cancel the pending activation if it reveals a match or mark of `cursor`. */
  retireActivationOf(cursor: object): void {
    if (this.activatingCursor === cursor) this.retireActivation();
  }

  /**
   * Redraw the find-highlight overlay: one translucent box per session and
   * matched cell on the current sheet, the active match in a stronger colour. Uses the SAME
   * cell rect + screenX + header/frozen clamp the selection overlay uses, so a
   * box lands exactly on the drawn cell at any scroll offset / zoom / RTL.
   * Rebuilt on every render and scroll (cheap DOM geometry, no canvas paint).
   */
  updateOverlay(): void {
    const overlayHost = this.host.overlayHost;
    overlayHost.clearFind();
    const ws = this.host.worksheet();
    if (!ws) return;
    const cs = this.host.scale();
    const sp = (px: number) => Math.round(px * cs);
    const headerW = sp(HEADER_W);
    const headerH = sp(HEADER_H);
    const freezeRows = ws.freezeRows ?? 0;
    const freezeCols = ws.freezeCols ?? 0;
    const frozen = getGridGeometryForWorksheet(ws).roundedFrozenExtent(cs);
    const frozenBoundX = headerW + frozen.width;
    const frozenBoundY = headerH + frozen.height;

    // A match accent: same single-color → border + translucent fill derivation
    // the selection overlay uses. The active match uses a warm accent so it is
    // distinguishable from other hits and from the (blue) selection box.
    const colors = this.host.highlightColors();

    // The geometry reads the live scroll extents, so a box attached between
    // two matches would make the browser lay out every box attached so far,
    // once per match. Read every rect first, then attach the boxes.
    const boxes: HTMLElement[] = [];
    const sheet = this.host.currentSheet();
    let visibleParts: ReturnType<FindAdapter['partsIn']> | undefined;
    for (const hl of this.controller.sheetHighlights(sheet)) {
      if (hl.area) {
        // Marks stay while hidden sheets are left out, but are not drawn there.
        if (this.host.skipsSheet(sheet)) continue;
        const parts = (visibleParts ??= this.partsIn(ws))(hl.area);
        if (parts.length === 0) continue;
        const { border, background } = findHighlightOverlayStyle(hl.active, colors, hl.color);
        for (const { top, right, bottom, left, x, y, width, height } of parts) {
          const box = this.box(x, y, width, height, background);
          // Open where the cells go on beyond the pane.
          if (top) box.style.borderTop = border;
          if (right) box.style.borderRight = border;
          if (bottom) box.style.borderBottom = border;
          if (left) box.style.borderLeft = border;
          boxes.push(box);
        }
        continue;
      }
      const rect = this.host.cellRect(hl.row, hl.col);
      if (!rect) continue;
      let { x, y, w, h } = rect;
      // Clamp against headers + the frozen-pane boundary (scrollable cells that
      // scrolled behind the frozen area are clipped there), mirroring the
      // selection overlay so a highlight never spills over fixed regions.
      if (x < headerW) { w -= headerW - x; x = headerW; }
      if (y < headerH) { h -= headerH - y; y = headerH; }
      if (hl.col > freezeCols && x < frozenBoundX) { w -= frozenBoundX - x; x = frozenBoundX; }
      if (hl.row > freezeRows && y < frozenBoundY) { h -= frozenBoundY - y; y = frozenBoundY; }
      if (w <= 0 || h <= 0) continue;
      const screenLeft = this.host.screenX(x, w);
      const { border, background } = findHighlightOverlayStyle(hl.active, colors, hl.color);
      const box = this.box(screenLeft, y, w, h, background);
      box.style.border = border;
      boxes.push(box);
    }
    for (const box of boxes) overlayHost.appendFind(box);
  }

  private box(x: number, y: number, width: number, height: number, background: string): HTMLElement {
    const box = this.host.ownerDocument.createElement('div');
    box.style.cssText =
      `position:absolute;` +
      `left:${x}px;top:${y}px;width:${width}px;height:${height}px;` +
      `box-sizing:border-box;pointer-events:none;`;
    // Set as a property: a colour cannot add further declarations.
    box.style.background = background;
    return box;
  }

  /** Reads the parts of some cells of the displayed sheet that the panes show
   *  now, as they are on the screen, with the sides that are an edge of the
   *  cells. The viewport is measured once, as a sheet can have many marks. */
  private partsIn(ws: Worksheet) {
    const { clientWidth: width, clientHeight: height } = this.host.canvasArea;
    const scale = this.host.scale();
    const offset = this.host.scrollOffset();
    const panes = visiblePanes(ws, scale, width, height, offset);
    const { row, rows } = getGridGeometryForWorksheet(ws).visibleRange({
      scale, width, height, scrollX: offset.x, scrollY: offset.y, headerWidth: HEADER_W, headerHeight: HEADER_H,
    }).range;
    const frozen = ws.freezeRows ?? 0;
    return (area: CellBounds) =>
      area.top > frozen && (area.top > row + rows || area.bottom < row) ? []
        : areaFragments(area, panes, (r, c) => this.host.cellRect(r, c)).map(
          ({ x, y, x2, y2, top, bottom, left, right }) => ({
            x: this.host.screenX(x, x2 - x), y, width: x2 - x, height: y2 - y, top, bottom,
            ...(ws.rightToLeft ? { left: right, right: left } : { left, right }),
          }));
  }

  /** Search every sheet and highlight the matches (see XlsxViewer.findText). */
  async find(
    query: FindQuery,
    opts: FindMatchesOptions = {},
    cursor: XlsxFindController = this.controller,
  ): Promise<FindMatch<XlsxMatchLocation, XlsxPlace>[]> {
    const workbook = this.host.workbook();
    if (!workbook) return [];
    // The previous results and cursor stay usable until this search commits
    // (and stay if it fails); only an activation started before it is retired.
    const request = cursor.begin();
    this.searchedWorkbook = workbook;
    this.retireActivationOf(cursor);
    const matches = await cursor.find(query, opts);
    // The committed results replace those an activation started meanwhile used.
    if (cursor.isCurrent(request)) this.retireActivationOf(cursor);
    this.updateOverlay();
    return matches;
  }

  /** Move to the next match (wrap-around). */
  async next(): Promise<FindMatch<XlsxMatchLocation, XlsxPlace> | null> {
    return this.activateMatch(this.controller, this.controller.next());
  }

  /** Move to the previous match (wrap-around). */
  async prev(): Promise<FindMatch<XlsxMatchLocation, XlsxPlace> | null> {
    return this.activateMatch(this.controller, this.controller.prev());
  }

  /** Clear the default session. */
  clear(): void {
    this.retireActivationOf(this.controller);
    this.controller.clear();
    this.updateOverlay();
  }

  /** A further session (see XlsxViewer.createFindSession). */
  createSession(): FindSession<XlsxMatchLocation, XlsxPlace> {
    return findSessionHandle(this.controller.fork(), {
      find: (cursor, query, options) => this.find(query, options, cursor),
      activate: (match, cursor) => this.activateMatch(cursor, match),
      repaint: (cursor) => {
        this.retireActivationOf(cursor);
        this.updateOverlay();
      },
      report: (error) => this.host.reportError(error),
    });
  }

  /** Until the signal aborts, `cursor` may navigate to its match or mark. */
  beginActivation(cursor: object): AbortSignal {
    this.retireActivation();
    this.activatingCursor = cursor;
    return (this.activationController = new AbortController()).signal;
  }

  /** A list of marks (see XlsxViewer.createMarkSession). */
  createMarkSession(): MarkSession<XlsxPlace, XlsxMatchLocation> {
    return createXlsxMarkSession(this.controller, this);
  }

  /** Run `read` with a sheet that marks are on, as the viewer shows it. */
  withSheet(sheet: number, read: (worksheet: Worksheet) => void): Promise<void> {
    this.searchedWorkbook = this.host.workbook();
    return this.host.withSheet(sheet, read);
  }

  /** Bring cells into view, unless `signal` aborts. */
  async reveal(sheet: number, area: CellBounds, signal: AbortSignal): Promise<void> {
    await this.host.revealCells(sheet, area, signal);
    this.updateOverlay();
  }

  /** Where the panes show some cells now. */
  clientRects(sheet: number, area: CellBounds): DOMRect[] {
    const ws = this.host.worksheet();
    if (!ws || sheet !== this.host.currentSheet()) return [];
    const { canvasArea } = this.host;
    const origin = canvasArea.getBoundingClientRect();
    // A transform of the page can draw the viewer larger or smaller.
    const scaleX = origin.width / canvasArea.clientWidth;
    const scaleY = origin.height / canvasArea.clientHeight;
    return this.partsIn(ws)(area).map(({ x, y, width, height }) =>
      new DOMRect(origin.x + x * scaleX, origin.y + y * scaleY, width * scaleX, height * scaleY));
  }

  private async activateMatch(
    cursor: XlsxFindController,
    match: FindMatch<XlsxMatchLocation, XlsxPlace> | null,
  ): Promise<FindMatch<XlsxMatchLocation, XlsxPlace> | null> {
    if (!match) {
      this.retireActivationOf(cursor);
      this.updateOverlay();
      return null;
    }
    const signal = this.beginActivation(cursor);
    const { sheet, row, col } = match.location;
    if (sheet !== this.host.currentSheet()) {
      // showSheet resets scroll/selection and re-renders; the find state (and so
      // the highlights) survive because they live on the controller, not the
      // sheet. updateOverlay runs after the sheet switch below.
      await this.host.goToSheet(sheet, signal);
    }
    if (signal.aborted) return null;
    this.host.scrollCellIntoView(row, col);
    // Scrolling schedules a coalesced render; draw the highlights now so the
    // active box is visible immediately without waiting a frame.
    this.updateOverlay();
    return match;
  }

  /** Teardown: dispose every session so a stale findNext()/findPrev() after
   *  teardown returns null instead of a match pointing into a dead viewer. */
  destroy(): void {
    this.searchedWorkbook = null;
    this.retireActivation();
    this.controller.dispose();
  }
}
