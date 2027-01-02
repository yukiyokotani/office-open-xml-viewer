/** One pane of the sheet as its drawings see it. All lengths are scaled CSS px;
 * x is measured before the right-to-left mirror. */
export interface DrawingPane {
  /** First row and column of the pane (1-based) and the offset inside them. */
  readonly startRow: number;
  readonly startCol: number;
  readonly scrollOffsetX: number;
  readonly scrollOffsetY: number;
  /** The canvas area the pane covers, which clips its drawings. */
  readonly scrollAreaX: number;
  readonly scrollAreaY: number;
  readonly scrollAreaW: number;
  readonly scrollAreaH: number;
}

/** The panes that show the drawings of a sheet, in the order its cells paint.
 *
 * A drawing is anchored to cells (ECMA-376 §20.5.2.33 twoCellAnchor), and
 * frozen rows and columns are panes of the same sheet (§18.3.1.66 pane). So
 * each pane shows the part of a drawing that lies over its own cells: the part
 * over frozen cells stays while the rest scrolls. The panes do not overlap,
 * hence no part shows twice. Paint, hit testing and the selection outline all
 * take the panes from here. */
export function drawingPanes(frame: {
  /** The scrollable pane's first row and column, and the offset inside them. */
  readonly startRow: number;
  readonly startCol: number;
  readonly scrollOffsetX: number;
  readonly scrollOffsetY: number;
  readonly headerW: number;
  readonly headerH: number;
  /** The frozen pane's first row and column: 1, unless a page repeats titles. */
  readonly frozenStartRow?: number;
  readonly frozenStartCol?: number;
  readonly frozenW: number;
  readonly frozenH: number;
  readonly canvasW: number;
  readonly canvasH: number;
}): DrawingPane[] {
  const frozenCols = {
    startCol: frame.frozenStartCol ?? 1, scrollOffsetX: 0, scrollAreaX: frame.headerW, scrollAreaW: frame.frozenW,
  };
  const frozenRows = {
    startRow: frame.frozenStartRow ?? 1, scrollOffsetY: 0, scrollAreaY: frame.headerH, scrollAreaH: frame.frozenH,
  };
  const scrollAreaX = frame.headerW + frame.frozenW;
  const scrollAreaY = frame.headerH + frame.frozenH;
  const scrollCols = {
    startCol: frame.startCol, scrollOffsetX: frame.scrollOffsetX,
    scrollAreaX, scrollAreaW: Math.max(0, frame.canvasW - scrollAreaX),
  };
  const scrollRows = {
    startRow: frame.startRow, scrollOffsetY: frame.scrollOffsetY,
    scrollAreaY, scrollAreaH: Math.max(0, frame.canvasH - scrollAreaY),
  };
  return [
    { ...frozenRows, ...frozenCols },
    { ...frozenRows, ...scrollCols },
    { ...scrollRows, ...frozenCols },
    { ...scrollRows, ...scrollCols },
  ].filter((pane) => !(pane.scrollAreaW <= 0 || pane.scrollAreaH <= 0));
}
