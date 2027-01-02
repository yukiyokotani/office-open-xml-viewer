import type { FindHighlightColors, FindMatch, FindMatchesOptions, FindQuery, FindSession } from '@silurus/ooxml-core';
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
import type { SheetOverlayHost } from '../sheet-surface.js';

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

type CellRect = { x: number; y: number; w: number; h: number };

/** Workbook access, geometry and navigation the find adapter uses. */
export interface FindAdapterHost {
  readonly ownerDocument: Document;
  readonly overlayHost: SheetOverlayHost;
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
  private activatingCursor?: XlsxFindController;
  /** Workbook the latest find() searched (null before any search). */
  private searchedWorkbook: XlsxWorkbook | null = null;

  /** The default session, and through it all others; survives sheet switches. */
  readonly controller: XlsxFindController;

  constructor(private readonly host: FindAdapterHost) {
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

  /** Drop the matches and position of every session (new workbook). */
  invalidate(): void {
    this.searchedWorkbook = null;
    this.retireActivation();
    this.controller.invalidate(true);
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

  /** Cancel the pending activation if it reveals a match of `cursor`. */
  private retireActivationOf(cursor: XlsxFindController): void {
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
    for (const hl of this.controller.sheetHighlights(this.host.currentSheet())) {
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
      const box = this.host.ownerDocument.createElement('div');
      box.style.cssText =
        `position:absolute;` +
        `left:${screenLeft}px;top:${y}px;width:${w}px;height:${h}px;` +
        `box-sizing:border-box;pointer-events:none;`;
      // Set as properties: a colour cannot add further declarations.
      box.style.border = border;
      box.style.background = background;
      boxes.push(box);
    }
    for (const box of boxes) overlayHost.appendFind(box);
  }

  /** Search every sheet and highlight the matches (see XlsxViewer.findText). */
  async find(
    query: FindQuery,
    opts: FindMatchesOptions = {},
    cursor: XlsxFindController = this.controller,
  ): Promise<FindMatch<XlsxMatchLocation>[]> {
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
  async next(): Promise<FindMatch<XlsxMatchLocation> | null> {
    return this.activateMatch(this.controller, this.controller.next());
  }

  /** Move to the previous match (wrap-around). */
  async prev(): Promise<FindMatch<XlsxMatchLocation> | null> {
    return this.activateMatch(this.controller, this.controller.prev());
  }

  /** Clear the default session. */
  clear(): void {
    this.retireActivationOf(this.controller);
    this.controller.clear();
    this.updateOverlay();
  }

  /** A further session (see XlsxViewer.createFindSession). */
  createSession(): FindSession<XlsxMatchLocation> {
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

  private async activateMatch(
    cursor: XlsxFindController,
    match: FindMatch<XlsxMatchLocation> | null,
  ): Promise<FindMatch<XlsxMatchLocation> | null> {
    if (!match) {
      this.retireActivationOf(cursor);
      this.updateOverlay();
      return null;
    }
    this.retireActivation();
    const controller = new AbortController();
    this.activationController = controller;
    this.activatingCursor = cursor;
    const { sheet, row, col } = match.location;
    if (sheet !== this.host.currentSheet()) {
      // showSheet resets scroll/selection and re-renders; the find state (and so
      // the highlights) survive because they live on the controller, not the
      // sheet. updateOverlay runs after the sheet switch below.
      await this.host.goToSheet(sheet, controller.signal);
    }
    if (controller.signal.aborted) return null;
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
