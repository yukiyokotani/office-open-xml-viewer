/** The state one viewport paint threads through its cell painters. */
import type { StructuredCellFormat } from '../pivot-style.js';
import type { Worksheet, Styles, Cell, XlsxTextRunInfo } from '../types.js';
import type {
  ChartThreeDRenderer, ChartRegionMapRenderer, SparklineModel,
} from '@silurus/ooxml-core';
import type { NumberCellFont } from './cell-text.js';
import type { CfResult } from '../conditional-format.js';
import type { SheetAxis } from '../internal/grid-axis-geometry.js';
import type { PageLines, PageSelections } from './sheet-frame.js';

interface TextRunBuffer {
  /** Runs reported by the pane that owns the cell, in paint order. */
  owned: Map<string, XlsxTextRunInfo>;
  /** Runs painted only as cross-pane overflow so far. */
  foreign: Map<string, XlsxTextRunInfo>;
}

export interface RenderContext {
  regionalFormat: string;
  worksheet: Worksheet;
  styles: Styles;
  cellMap: Map<string, Cell>;
  mergeAnchorMap: Map<string, { totalW: number; totalH: number; right: number; bottom: number }>;
  mergeSkipSet: Set<string>;
  /** The conditional format of a cell, evaluated once per paint. */
  cfOf: (row: number, col: number) => CfResult;
  colWidths: number[];
  rowHeights: number[];
  colAxis: SheetAxis;
  rowAxis: SheetAxis;
  /** The rows at 100 %. */
  unzoomedRowAxis: Pick<SheetAxis, 'offsetOf'>;
  frozenColWidths: number[];
  frozenRowHeights: number[];
  frozenW: number;
  frozenH: number;
  startRow: number;
  startCol: number;
  cs: number;
  dpr: number;
  autoFilterCells: Set<string>;
  hyperlinkMap: Map<string, string>;
  /** row:col keys for cells that carry a comment; renderer draws a small
   *  red triangle in the top-right corner (ECMA-376 §18.7.3 commentList). */
  commentCells: Set<string>;
  /** row:col → table-style overlay (bold header, banded rows, borders). */
  structuredStyleMap: Map<string, StructuredCellFormat>;
  /** row:col → render-ready SparklineModel for cells that host an
   *  `x14:sparkline`. Built once at viewport start by flattening the
   *  parser's SparklineGroup + per-cell Sparkline pair. */
  sparklineMap: Map<string, SparklineModel>;
  /** Off-screen cells whose unwrapped text reaches this viewport through empty
   *  neighbours. These anchors bypass the ordinary cell-rectangle cull so the
   *  existing overflow clip can paint the still-visible portion of the text. */
  overflowTextAnchors: Set<string>;
  /** Text-run reporting for this pane. Each pane paints the sheet in its own
   *  coordinates, so a value can also be painted as overflow into the other
   *  pane across the freeze line. `first..last` is the inclusive logical
   *  column range this pane owns; `ownerShiftX` converts this pane's un-mirrored
   *  canvas x into the owning pane's for any other column. */
  textRunPane: { first: number; last: number; ownerShiftX: number };
  /** Per-frame `onTextRun` buffer shared by all panes, so every painted value
   *  is reported once with its owning pane's cell geometry. */
  textRuns?: TextRunBuffer;
  /** This pane's first viewport column, before any overflow overscan. */
  firstViewportCol: number;
  /** Last column a `centerContinuous` selection (§18.18.40) may span in this
   *  pane. The frozen pane keeps its selections inside its own band whatever
   *  overflow overscan another row adds to its column list. */
  selectionLastCol: number;
  /** Max Digit Width resolved for the workbook's default font, `<fonts>[0]`
   *  (ECMA-376 §18.3.1.13). Used by `colWidthToPx` to convert character-
   *  unit column widths into pixels. */
  mdw: number;
  /** See {@link SheetFrame.pixel}. */
  pixel: number;
  /** Set on a printed page only. */
  pageLines?: PageLines;
  /** See {@link PageSelections.width}. Set on a printed page only. */
  selectionWidth?: PageSelections['width'];
  /** What was measured of each font a number cell of this render paints in
   *  ({@link numberCellFont}). */
  numberFonts: Map<string, NumberCellFont>;
  /** Sheet-level right-to-left grid mirror (ECMA-376 §18.3.1.87
   *  `<sheetView rightToLeft>`). When true the whole grid is mirrored:
   *  column A sits at the right edge, columns flow right-to-left, and the
   *  row-number header strip sits on the right of the canvas. Implemented
   *  by remapping each cell's canvas x to `canvasW - cx - cellW` (mirror
   *  about the cell-area band) — glyphs themselves are NOT flipped, and
   *  cell-level left/right alignment stays physical (Excel behavior). */
  rtl: boolean;
  /** Logical canvas width (device-independent px). Needed by the RTL
   *  mirror; identical to the value the top-level render fn computes. */
  canvasW: number;
  threeD?: ChartThreeDRenderer;
  regionMap?: ChartRegionMapRenderer;
}
