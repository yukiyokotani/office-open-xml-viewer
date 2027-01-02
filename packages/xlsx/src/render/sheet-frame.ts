/** What one draw shows of a sheet, and where: a viewport of the viewer or a printed
 *  page. Every row and column size that paint uses comes from here. */
import type { Styles, Worksheet } from '../types.js';
import type { SheetAxis } from '../internal/grid-axis-geometry.js';
import type { OverflowColumnOverscan } from './text-overflow.js';

type Bands = ReturnType<SheetAxis['bandsToCover']>;

/** One direction of the frame. Lengths are scaled CSS px. */
export interface FrameAxis {
  readonly axis: SheetAxis;
  /** Rows or columns that stand before the others: frozen ones, or repeated titles. */
  readonly lead: {
    readonly first: number;
    readonly bands: Bands;
    /** Last one that belongs to them, also if it lies beyond the canvas. */
    readonly last: number;
  };
  readonly first: number;
  /** Last one asked for, also if it is hidden. */
  readonly last: number;
  readonly bands: Bands;
  /** How far the first one is scrolled out. */
  readonly scrollOffset: number;
  /** Where the cells begin: the size of the headings. */
  readonly origin: number;
  /** The whole length of the canvas or of the printed block. */
  readonly length: number;
}

export interface SheetFrame {
  readonly cols: FrameAxis;
  readonly rows: FrameAxis;
  /** The rows at 100 %. */
  readonly unzoomedRowAxis: Pick<SheetAxis, 'offsetOf'>;
  /** Cell scale: 1 at 100 %. */
  readonly cs: number;
  readonly dpr: number;
  /** Digit width of the workbook's default font at 100 %, in CSS px. */
  readonly mdw: number;
  /** The pixel that glyph advances are rounded to at 100 %, in CSS px: 1 on the
   *  screen, a dot of the printer in print. */
  readonly pixel: number;
  /** Set on a printed page only. */
  readonly page?: PageLines;
}

export interface Rect { readonly x: number; readonly y: number; readonly w: number; readonly h: number }

/** How a printed page differs from a viewport. */
export interface PageLines {
  readonly gridLines: boolean;
  /** Paints the lines of a cell. The clip of a pane runs along its cell edges, which
   *  would halve a line on the edge of the page. */
  lines(ctx: CanvasRenderingContext2D, pane: Rect, cell: Rect, paint: () => void): void;
  /** The `centerContinuous` selections (ECMA-376 §18.18.40) of the sheet, whole also
   *  where the page cuts them. */
  selections(worksheet: Worksheet, styles: Styles): PageSelections | undefined;
}

export interface PageSelections {
  /** Width of the selection that a cell with a value begins. */
  width(row: number, col: number): number;
  /** Adds what the page needs of the selections across its edges: the cell with the
   *  value before the page, and the next column, to which no line is drawn. */
  widen(overscan: OverflowColumnOverscan, rows: readonly number[], firstCol: number, lastCol: number): OverflowColumnOverscan;
}
