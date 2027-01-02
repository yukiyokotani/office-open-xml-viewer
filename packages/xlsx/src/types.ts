import type {
  OoxmlResourceUsageSnapshot,
  ChartModel,
  MathNode,
  Bullet,
  SpaceLine,
  Fill,
  ArrowEnd,
  ChartThreeDRenderer,
  ChartRegionMapRenderer,
  ChartExRenderer,
  BlipEffect,
} from '@silurus/ooxml-core';

export type ShapeFill = Exclude<Fill, { fillType: 'image' } | { fillType: 'none' }>
  | ShapeHatchFill | ShapeImageFill;

/** Parallel hatch lines over an optional background (an OpenDocument
 *  `draw:hatch`, ODF 1.3 Part 3 §16.42). Colours are `#RRGGBB`; `angle` is
 *  degrees counter-clockwise from the horizontal of the first line family;
 *  `lines` 2 adds the perpendicular family, 3 also the family 45° further
 *  counter-clockwise. */
export interface ShapeHatchFill {
  fillType: 'hatch';
  color: string;
  background?: string;
  angle: number;
  distancePt: number;
  lines: number;
  /** Opacity of the whole fill, 0 to 1 (absent: opaque). */
  alpha?: number;
}

/** One edge of a picture fill's size: points, or a fraction of the shape's
 *  edge. */
export type ShapeImageSize = { pt: number } | { fraction: number };

/** A picture filling the shape outline (an OpenDocument `draw:fill-image`,
 *  §16.41): stretched over the shape, repeated (`tile`) or drawn once
 *  (`once`; ODF §20.341 `style:repeat`). A repeated or single picture has
 *  the size `width` × `height` (an absent edge keeps the natural size at
 *  96 DPI) and is placed by `align`: the fractions of the free width and
 *  height left of and above the picture (one tile of a repeated picture).
 *  Repeated tiles are then moved by `offset` (fractions of the tile's width
 *  and height), and every second row (`rows`) or column (`columns`) of them
 *  by `shift`, a fraction of the tile along that row or column. */
export interface ShapeImageFill {
  fillType: 'image';
  imagePath: string;
  mimeType: string;
  layout: 'stretch' | 'tile' | 'once';
  width?: ShapeImageSize;
  height?: ShapeImageSize;
  align: [number, number];
  offset: [number, number];
  shift?: { rows: number } | { columns: number };
  /** Opacity of the picture, 0 to 1 (absent: opaque). */
  alpha?: number;
}
import type {
  NormalizedOoxmlResourcePolicy,
  PullSessionIdentity,
  WorkerErrorPayload,
} from '@silurus/ooxml-core/worker';

export interface Workbook {
  sheets: SheetMeta[];
  /** Workbook date system (`<workbookPr date1904>`, ECMA-376 §18.2.28).
   *  `true` selects the 1904 date system (Mac-authored workbooks); serial
   *  dates are resolved against the 1904 epoch (§18.17.4.1). Omitted from the
   *  parser JSON when false (default 1900 date system). */
  date1904?: boolean;
  /** #773 partial degradation: a WORKBOOK-LEVEL degradation that leaves every
   *  sheet openable. Set when a shared workbook part was PRESENT but corrupt —
   *  most commonly `xl/sharedStrings.xml` (§18.4.9): a broken shared-string table
   *  silently blanks every string cell across ALL sheets, so unlike a per-sheet
   *  break it can't be attributed to one placeholder sheet. Tagged with the
   *  offending part (e.g. `"xl/sharedStrings.xml: <detail>"`) so the loss is
   *  surfaced instead of silent, while every sheet still renders its non-string
   *  content. Absent (`undefined`) when every shared part read cleanly. Input that
   *  is not a SpreadsheetML package is rejected with `OoxmlError('not-ooxml')`.
   *  Also listed by `XlsxWorkbook.partFailures` as `kind: 'workbook'` (#1974). */
  parseError?: string;
}

/** Sheet visibility (`<sheet state>`, ECMA-376 §18.2.19 `ST_SheetState`). */
export type SheetVisibility = 'visible' | 'hidden' | 'veryHidden';

export interface SheetMeta {
  name: string;
  sheetId: number;
  rId: string;
  /** Sheet tab color (`<sheetPr><tabColor>`, ECMA-376 §18.3.1.93) resolved to
   *  `#RRGGBB`. Surfaced at workbook-list time so tabs can be painted up front.
   *  Absent when the sheet declares no tab color. */
  tabColor?: string | null;
  /** Sheet visibility (`<sheet state>`, ECMA-376 §18.2.19 `ST_SheetState`).
   *  Absent ⇒ visible. `'veryHidden'` sheets are revealable only
   *  programmatically in Excel. Read via `XlsxWorkbook.isHidden` /
   *  `XlsxWorkbook.sheetVisibility`. */
  visibility?: 'hidden' | 'veryHidden';
}

export interface MergeCell {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

export interface Worksheet {
  name: string;
  /** `true` for an `xl/chartsheets/*.xml` part. Chart sheets have no cell grid;
   *  their absolute-anchored drawing is the sheet content. */
  isChartSheet?: boolean;
  /** `true` for a legacy `xl/dialogsheets/*.xml` part. Dialog sheets define
   *  custom dialog forms rather than a worksheet cell grid. */
  isDialogSheet?: boolean;
  rows: Row[];
  colWidths: Record<number, number>;
  /** Compact `<col min max width>` declarations in document order. The parser
   *  normalizes overlapping legacy point entries in `colWidths` to the final
   *  effective width; later live point edits can therefore override ranges. */
  colWidthRanges?: Array<{ min: number; max: number; width: number }>;
  /** Compact `<col style>` defaults. A cell with its own `styleIndex`,
   * including explicit zero, overrides the owning column range. */
  colStyleRanges?: Array<{ min: number; max: number; styleIndex: number }>;
  rowHeights: Record<number, number>;
  /** Per-column outline (grouping) depth 0-7 (ECMA-376 §18.3.1.13
   *  `<col outlineLevel>`), keyed by 1-based column index. Present only for
   *  grouped columns; absent (⇒ level 0) on outline-free sheets. */
  colOutlineLevels?: Record<number, number>;
  /** Per-column `<col collapsed>` (§18.3.1.13): `true` on a summary column whose
   *  one-level-deeper detail columns are collapsed. Only `true` entries. */
  colCollapsed?: Record<number, boolean>;
  /** Per-column `<col hidden>` (§18.3.1.13): `true` when the column is hidden
   *  (e.g. a collapsed outline hides its detail columns). Distinct from
   *  `colWidths[c] === 0`. Only `true` entries. */
  colHidden?: Record<number, boolean>;
  defaultColWidth: number;
  /** `<sheetFormatPr baseColWidth>` (§18.3.1.81), when no explicit
   *  `defaultColWidth` is authored. */
  baseColWidth?: number;
  /** True only when `<sheetFormatPr>` is absent: `defaultColWidth` then holds
   *  the library's 8.43 UI-character fallback (padding excluded, ECMA-376
   *  §18.3.1.13) rather than a stored width. Omitted when false. */
  defaultColWidthIsUi?: boolean;
  defaultRowHeight: number;
  /** `<sheetFormatPr customHeight>` (ECMA-376 §18.3.1.81). When true, the
   *  manually authored default is the height of the rows without a `<row>`
   *  element; `<row>` elements without `ht` are fitted to their cells either
   *  way. Omitted when false. */
  defaultRowHeightCustom?: boolean;
  mergeCells: MergeCell[];
  freezeRows: number;
  freezeCols: number;
  conditionalFormats: ConditionalFormat[];
  images: ImageAnchor[];
  charts: ChartAnchor[];
  /** Grouped shapes from `<xdr:grpSp>` inside twoCellAnchors
   *  (ECMA-376 §20.5.2.17). Each anchor holds leaf shapes pre-flattened
   *  with normalized [0,1] geometry relative to the anchor rect. */
  shapeGroups?: ShapeAnchor[];
  /** Whether to display zero values (ECMA-376 §18.3.1.94). Defaults to true. */
  showZeros?: boolean;
  /** Whether to draw default grid lines (ECMA-376 §18.3.1.83
   *  `<sheetView showGridLines>`). Mirrors the Excel "View → Gridlines"
   *  checkbox. Defaults to true. */
  showGridlines?: boolean;
  /** Whether the sheet grid is laid out right-to-left, mirroring the entire
   *  grid so column A sits on the right (ECMA-376 §18.3.1.87
   *  `<sheetView rightToLeft>`). Defaults to false. */
  rightToLeft?: boolean;
  /** Outline display flags from `<sheetPr><outlinePr>` (ECMA-376 §18.3.1.61).
   *  Absent when the sheet declares no `<outlinePr>`; consumers apply the
   *  schema defaults (`summaryBelow` / `summaryRight` both `true`). Decides
   *  which side of a group the summary row/column (and its +/- toggle) sits. */
  outlinePr?: OutlinePr;
  /** How the sheet is printed. Absent when its part holds none of the values, and
   *  for a dialog sheet, whose content is not read. */
  printSettings?: PrintSettings;
  /** Sheet tab color (ECMA-376 §18.3.1.79). */
  tabColor?: string | null;
  /** AutoFilter header range (ECMA-376 §18.3.1.2). */
  autoFilter?: WorksheetCellRange | null;
  /** Hyperlinks in this worksheet (ECMA-376 §18.3.1.47). */
  hyperlinks?: Hyperlink[];
  /** A1-style cell refs of commented cells (ECMA-376 §18.7.3). Rendered as a
   *  small red triangle in each cell's top-right corner. */
  commentRefs?: string[];
  /** Classic notes or MS-XLSX threaded comments, including reply metadata.
   *  Parallel to {@link commentRefs}; the renderer uses the refs for indicators
   *  and the viewer surfaces these records in its hover popup. */
  comments?: XlsxComment[];
  /** Data-validation rules on this sheet (ECMA-376 §18.3.1.32–33). Exposed for
   *  tooling. The viewer draws a list-dropdown arrow on the active cell when the
   *  selection intersects a `list`-type rule's `sqref` (display only — opening
   *  the list / picking a value is out of scope for a viewer). */
  dataValidations?: DataValidation[];
  /** Defined names in scope for this sheet (ECMA-376 §18.2.5). Used by
   *  conditional-formatting `expression` rules that call named ranges
   *  (e.g. `task_start`, `today`). */
  definedNames?: DefinedName[];
  /** Excel Tables on this sheet (ECMA-376 §18.5). The renderer overlays a
   *  built-in style (bold header, banded rows) on the given ranges. */
  tables?: TableInfo[];
  /** Pivot / table slicers (Office 2010+ extension). Each anchor carries a
   *  caption and the saved item list (with selection flags) so the renderer
   *  can draw a static button bank without the live pivot engine. */
  slicers?: SlicerAnchor[];
  /** Metadata-only pivot facts (ECMA-376 §18.10). Consumers must treat saved
   * worksheet cell values and styles as authoritative. */
  pivotTables?: PivotTableMetadata[];
  /** Pivot parts skipped because their XML, identity, or location was invalid. */
  pivotDiagnostics?: PivotDiagnostic[];
  /** Sparkline groups (Office 2010+ extension `x14:sparklineGroup`).
   *  Cross-sheet `<xm:f>` data references are resolved to numeric values at
   *  parse time, and theme + tint colors are flattened to `#RRGGBB`. */
  sparklineGroups?: SparklineGroup[];
  /** Family name of the workbook's default font, `<fonts>[0]`. The renderer
   *  uses this together with `defaultFontSize` to compute the Max Digit Width
   *  for column-width pixel conversion (ECMA-376 §18.3.1.13); measured in
   *  Excel, columns follow `<fonts>[0]` rather than the Normal cell style.
   *  Workbook-wide value, denormalized onto every worksheet. */
  defaultFontFamily?: string;
  /** Point size of the workbook's default font (`<fonts>[0]`). */
  defaultFontSize?: number;
  /** Bold/italic bits of the default font (`<fonts>[0]`).
   * Omitted means false; MDW must use the same face tuple as Excel. */
  defaultFontBold?: boolean;
  defaultFontItalic?: boolean;
  /** `<fonts>[0]` `<family val>` (ST_FontFamily, §18.18.94) and `<charset
   *  val>`: MDW is measured with the same fallback the font paints with. */
  defaultFontFamilyClass?: number;
  defaultFontCharset?: number;
  /** Point size of the Normal cell style's font (`builtinId="0"`, else
   *  `<cellStyleXfs>[0]`): the automatic row-height baseline. Falls back to
   *  `defaultFontSize` when absent. */
  normalFontSize?: number;
  /** Workbook theme major Jpan face (`<a:majorFont><a:font script="Jpan">`).
   *  Used for scheme-marked cells when the workbook's load-time viewer language
   *  starts with 'ja', a proxy for Excel's unencoded UI/editing language on any
   *  OS. Re-open the workbook to apply a viewer language change. */
  themeJapaneseMajorFont?: string;
  /** Workbook theme minor Jpan face; see `themeJapaneseMajorFont`. */
  themeJapaneseMinorFont?: string;
  /** Workbook date system (`<workbookPr date1904>`, ECMA-376 §18.2.28),
   *  denormalized onto every worksheet by the parser so the cell formatter can
   *  resolve serial dates (§18.17.4.1) without a workbook back-reference.
   *  `true` = 1904 date system. Omitted (⇒ false) for the default 1900 system. */
  date1904?: boolean;
  /** RB7 partial degradation: set when THIS sheet's part could not be
   *  read/parsed. The workbook still opens with the OTHER sheets intact; this one
   *  is an empty placeholder (`rows` empty) whose `parseError` names the offending
   *  part (e.g. `"xl/worksheets/sheet3.xml: <detail>"`). Absent (`undefined`) for
   *  every healthy sheet. The renderer paints a visible error overlay. Also
   *  listed by `XlsxWorkbook.partFailures` once the sheet is loaded (#1974). */
  parseError?: string;
}

export interface PivotTableMetadata {
  name: string;
  /** Declarative identity fact only; cache resolution uses the pivot part relationship. */
  cacheId: number;
  location: PivotLocation;
  /** Signed field indexes; `-2` is the Values pseudo-field sentinel. */
  rowFields: number[];
  columnFields: number[];
  pageFields: PivotPageField[];
  dataFields: PivotDataField[];
  /** Absent when the cache definition could not be parsed; false includes the schema default. */
  refreshOnLoad?: boolean;
  /** Cache invalidity flag; absent when the cache definition did not parse. */
  cacheInvalid?: boolean;
  cacheDefinitionPart?: string;
  cacheSource?: PivotCacheSource;
  status: PivotMetadataStatus;
  extensionUris?: string[];
  /** ECMA-376 §18.10.1.97 applied PivotTable style, elements resolved. */
  style?: PivotTableStyle;
  /** ECMA-376 §18.10.1.84 row items, one per body row. */
  rowItems?: PivotAxisItem[];
  /** ECMA-376 §18.10.1.19 column items, one per data column. */
  columnItems?: PivotAxisItem[];
}

export interface PivotTableStyle {
  name: string;
  showRowHeaders: boolean;
  showColumnHeaders: boolean;
  showRowStripes: boolean;
  showColumnStripes: boolean;
  showLastColumn: boolean;
  elements: PivotTableStyleElement[];
}

export interface PivotTableStyleElement {
  /** ECMA-376 §18.18.77 ST_TableStyleType. */
  kind: string;
  /** Stripe band size (§18.8.41). */
  size: number;
  dxf: Dxf;
}

export interface PivotAxisItem {
  /** ECMA-376 §18.18.43 ST_ItemType (`data`, `default`, …, `grand`, `blank`). */
  kind: string;
  /** Zero-based field level of the item. */
  depth: number;
}

export interface PivotLocation extends WorksheetCellRange {
  firstHeaderRow: number;
  firstDataRow: number;
  firstDataCol: number;
}

export interface PivotPageField {
  field: number;
  item?: number;
  name?: string;
}

export interface PivotDataField {
  field: number;
  subtotal?: string;
  rawSubtotal?: string;
  name?: string;
}

export type PivotCacheSource =
  | { kind: 'worksheet'; sheet?: string; reference?: string; name?: string; relationshipId?: string }
  | { kind: 'external' }
  | { kind: 'consolidation' }
  | { kind: 'scenario' };

export type PivotMetadataStatus =
  | { state: 'complete' }
  | { state: 'partial'; reasons: PivotPartialReason[] };

export type PivotPartialReason =
  | { kind: 'missingCacheRelationship' }
  | { kind: 'malformedCacheRelationships' }
  | { kind: 'unreadableCacheRelationships' }
  | { kind: 'externalCacheRelationship' }
  | { kind: 'ambiguousCacheRelationship' }
  | { kind: 'unreadableCacheDefinition' }
  | { kind: 'malformedCacheDefinition' }
  | { kind: 'malformedField'; field: string }
  | { kind: 'unsupportedCacheSource'; sourceType: string }
  | { kind: 'unresolvedWorksheetSourceRelationship' }
  | { kind: 'unsupportedSemanticFeature'; feature: string };

export interface PivotDiagnostic {
  part: string;
  reason:
    | { kind: 'unreadableWorksheetRelationships' }
    | { kind: 'malformedWorksheetRelationships' }
    | { kind: 'malformedPivotRelationship' }
    | { kind: 'externalPivotRelationship' }
    | { kind: 'unreadablePart' }
    | { kind: 'malformedXml' }
    | { kind: 'missingIdentity' }
    | { kind: 'invalidLocation' };
}

export interface SparklineGroup {
  /** `line` (default) | `column` | `stem` (win-loss). */
  kind: 'line' | 'column' | 'stem';
  markers: boolean;
  high: boolean;
  low: boolean;
  first: boolean;
  last: boolean;
  negative: boolean;
  /** Show the horizontal axis line through 0 when data crosses it. */
  displayXAxis: boolean;
  /** `gap` (default) | `zero` | `span`. */
  displayEmptyCellsAs: string;
  /** `individual` (default) | `group` | `custom`. */
  minAxisType: string;
  maxAxisType: string;
  manualMin?: number;
  manualMax?: number;
  /** Stroke weight in pt for `line`. ECMA-376 default 0.75. */
  lineWeight: number;
  /** Resolved RGB hex strings (theme/tint already flattened by the parser). */
  colorSeries?: string;
  colorNegative?: string;
  colorAxis?: string;
  colorMarkers?: string;
  colorFirst?: string;
  colorLast?: string;
  colorHigh?: string;
  colorLow?: string;
  sparklines: Sparkline[];
}

export interface Sparkline {
  /** 1-based row of the destination cell (`<xm:sqref>`). */
  row: number;
  /** 1-based column of the destination cell. */
  col: number;
  /** Numeric values resolved from the `<xm:f>` range. `null` for empty
   *  / non-numeric cells; honored as gaps at render time. */
  values: (number | null)[];
}

export interface SlicerAnchor {
  fromCol: number;
  fromColOff: number;
  fromRow: number;
  fromRowOff: number;
  toCol: number;
  toColOff: number;
  toRow: number;
  toRowOff: number;
  caption: string;
  items: SlicerItem[];
  /** Resolved custom slicer style. Absent means use the built-in fallback. */
  style?: SlicerStyle;
}

export interface SlicerItem {
  name: string;
  selected: boolean;
}

export interface SlicerStyle {
  whole?: SlicerElementStyle;
  header?: SlicerElementStyle;
  selectedItemWithData?: SlicerElementStyle;
  unselectedItemWithData?: SlicerElementStyle;
}

export interface SlicerElementStyle {
  fontColor?: string;
  fontSize?: number;
  fontBold?: boolean;
  fontFamily?: string;
  fillColor?: string;
  borderColor?: string;
}

export interface TableInfo {
  range: WorksheetCellRange;
  styleName: string;
  headerRowCount: number;
  totalsRowCount: number;
  showRowStripes: boolean;
  showColumnStripes: boolean;
  showFirstColumn: boolean;
  showLastColumn: boolean;
  /** Accent color of a built-in style name under the file's theme
   *  (e.g. `TableStyleLight18` → accent3). Informational: rendering uses
   *  `styleElements`. */
  accentColor: string;
  /** `true` when `styleName` is defined in the file's `<tableStyles>` block,
   *  i.e. a *custom* style (ECMA-376 §18.5.1.2). Informational. */
  isCustom?: boolean;
  /** Workbook dxf index of the custom style's `wholeTable` element. The
   *  `*Dxf` indices below are informational: `styleElements` carries every
   *  element with its format inline. */
  wholeTableDxf?: number;
  /** Workbook dxf index of the custom style's `headerRow` element. */
  headerRowDxf?: number;
  /** Workbook dxf index of the `totalRow` element. */
  totalRowDxf?: number;
  /** Workbook dxf index of the `firstColumn` element. */
  firstColumnDxf?: number;
  /** Workbook dxf index of the `lastColumn` element. */
  lastColumnDxf?: number;
  /** Workbook dxf index of `firstRowStripe`. */
  band1HorizontalDxf?: number;
  /** Workbook dxf index of `secondRowStripe`. */
  band2HorizontalDxf?: number;
  /** The table style's elements (ECMA-376 §18.8.41) with their formats
   *  inline: a workbook `<tableStyle>` (§18.8.40), else the built-in Annex G
   *  style of that name. Absent when the table has no style, names no known
   *  style, or its style cannot be applied as authored (`styleError`). */
  styleElements?: PivotTableStyleElement[];
  /** The field that kept a workbook table style from being applied as
   *  authored; the table is then drawn without its style. */
  styleError?: string;
  /** Per-column DXF references (ECMA-376 §18.5.1.3 `tableColumn`). Index by
   *  `cellCol - range.left`. The renderer can use these to apply column-level
   *  overlays for named-style tables; for files where Excel pre-bakes the
   *  column DXF result into the cell `xf` (the common case), reading `xf` is
   *  sufficient and these fields are informational. */
  columns: TableColumnInfo[];
}

/** Per-column DXF references inside a `<table>` element
 *  (ECMA-376 §18.5.1.3 `tableColumn`). */
export interface TableColumnInfo {
  /** `<tableColumn dataDxfId>` — applied to data cells in this column. */
  dataDxfId?: number;
  /** `<tableColumn headerRowDxfId>` — applied to the header cell of this column. */
  headerRowDxfId?: number;
  /** `<tableColumn totalsRowDxfId>` — applied to the totals cell of this column. */
  totalsRowDxfId?: number;
}

export interface DefinedName {
  name: string;
  formula: string;
}

/** One cell-attached classic note or threaded-comment root. */
export interface XlsxComment {
  /** `note` for ECMA-376 §18.7; `thread` for MS-XLSX §2.3.7. */
  kind?: 'note' | 'thread';
  /** A1-style cell reference (`@ref` on the comment element). */
  cellRef: string;
  /** Source GUID: `CT_ThreadedComment@id` for a thread or a namespaced
   * `comment@uid` when a classic note carries one. */
  id?: string;
  /** MS-XLSX `CT_ThreadedComment@personId` for a threaded root. */
  personId?: string;
  author?: string;
  /** MS-XLSX `CT_ThreadedComment@dT` for a threaded root. */
  date?: string;
  /** Root message only. `text` remains the historical root-plus-replies
   * newline-flattened value for threaded comments. */
  rootText?: string;
  text: string;
  /** MS-XLSX `CT_ThreadedComment@done` for a threaded root. */
  resolved?: boolean;
  /** Thread replies in authored document order. Empty for classic notes. */
  replies?: XlsxCommentReply[];
}

export interface XlsxCommentReply {
  id: string;
  parentId: string;
  personId: string;
  author?: string;
  date?: string;
  text: string;
  resolved?: boolean;
}

/** One `<dataValidation>` rule (ECMA-376 §18.3.1.33). `type` is the constraint
 *  class (`list` | `whole` | `decimal` | `date` | `time` | `textLength` |
 *  `custom`); `operator` qualifies it (`between` | `notBetween` | `equal` | …).
 *  `formula1` / `formula2` are the operands (for `list`, `formula1` is the
 *  comma-separated literal list or a range/named reference). 1:1 with the Rust
 *  `DataValidation` (serde camelCase). */
export interface DataValidation {
  /** Affected cell ranges, verbatim from `@sqref` (space-separated A1 refs). */
  sqref: string;
  /** Constraint class. Absent means the spec default (`none`, no constraint). */
  validationType?: string;
  operator?: string;
  formula1?: string;
  formula2?: string;
  /** `@allowBlank` — empty input is permitted. */
  allowBlank?: boolean;
  promptTitle?: string;
  prompt?: string;
  errorTitle?: string;
  errorMessage?: string;
}

// ─── Chart types ─────────────────────────────────────────────────────────────
//
// The chart payload on `ChartAnchor` is the canonical {@link ChartModel} emitted
// by the Rust parser (`ooxml_common::chart::ChartModel`) — a single source of
// truth shared with the pptx parser and the core renderer. The former
// XLSX-local chart interfaces (`ChartData`, `XlsxChartSeries`, `ManualLayout`,
// etc.) that duplicated the core sub-types are gone; the parser now applies the
// old `adaptChartData` defaults in Rust before emit. The core sub-types are
// re-exported below (with back-compat aliases) so downstream code keeps a stable
// import surface.
export type {
  ArrowEnd,
  GradientFill,
  GradientStop,
  PatternFill,
  SolidFill,
  ChartModel,
  ChartPlotGroup,
  ChartPlotGroupAxisSlot,
  ChartPlotGroupKind,
  ChartSeries,
  ChartSeriesDataLabels,
  ChartDataLabelOverride,
  ChartDataTable,
  ChartDataPointOverride,
  ChartErrBars,
  ChartManualLayout,
  LegendManualLayout,
  BlipEffect,
} from '@silurus/ooxml-core';
export interface ChartAnchor {
  /** DrawingML document order; higher values paint above lower values. */
  zOrder?: number;
  fromCol: number; fromColOff: number;
  fromRow: number; fromRowOff: number;
  toCol: number;   toColOff: number;
  toRow: number;   toRowOff: number;
  /** The chart payload, already in the canonical {@link ChartModel} shape the
   *  Rust parser emits. The parser adapts its internal parse structure into
   *  `ChartModel` (formerly the TS `adaptChartData`); this is passed straight
   *  to `renderChart`. */
  chart: ChartModel;
}

/** Which DrawingML anchor element (ECMA-376 Part 1 §20.5.2) carried the
 *  object. This is a normative fact recorded from the actual XML element name
 *  and is never inferred from geometry. Absent means "not recorded" (older
 *  models, VML/OLE previews, producers without DrawingML anchors). An `absoluteAnchor` (§20.5.2.1) stores its
 *  position and size as `from`/`to` offsets from the corner of cell A1. */
export type DrawingAnchorTag = 'oneCellAnchor' | 'twoCellAnchor' | 'absoluteAnchor';

export interface ShapeAnchor {
  fromCol: number; fromColOff: number;
  fromRow: number; fromRowOff: number;
  toCol: number;   toColOff: number;
  toRow: number;   toRowOff: number;
  /** `twoCellAnchor@editAs` (ECMA-376 §20.5.2.33; normative fact). It governs
   *  how band edits move/resize the object (§20.5.3.2). Library policy:
   *  only untagged models with `"oneCell"` size from `nativeExtCx/Cy`.
   *  Absent ⇒ default `"twoCell"`. */
  editAs?: string;
  /** Raw EMU xfrm ext of the top-level grpSp (or the stand-alone sp/pic).
   *  Used for sizing only by the untagged compatibility policy.
   *  0 = unavailable. */
  nativeExtCx: number;
  nativeExtCy: number;
  /** XML anchor element kind (normative fact). Absent = not recorded. */
  anchorTag?: DrawingAnchorTag;
  /** `<xdr:oneCellAnchor><xdr:ext cx cy>` in EMU (§20.5.2.24): the
   *  anchor-level display size. It is distinct from `nativeExtCx/Cy`. Absent
   *  for twoCellAnchor and for a missing or unparsable attribute. */
  anchorExtCx?: number;
  anchorExtCy?: number;
  shapes: ShapeInfo[];
}

export interface ShapeInfo {
  /** DrawingML document order of this leaf within the drawing part. */
  zOrder?: number;
  /** Authored as `xdr:cxnSp` (ECMA-376 §20.5.2.13), even with custom geometry. */
  isConnector?: boolean;
  /** Normalized [0,1] position/size relative to the anchor rect. */
  x: number; y: number; w: number; h: number;
  /** Rotation in degrees, clockwise. */
  rot: number;
  /** Effective DrawingML reflection after composing parent groups. */
  flipH?: boolean;
  flipV?: boolean;
  fillColor?: string;
  /** Complete authored DrawingML fill; `fillColor` remains a compatibility fallback. */
  fill?: ShapeFill;
  strokeColor?: string;
  /** Stroke width in EMU. 0 = no stroke. */
  strokeWidth: number;
  /** Authored non-solid DrawingML line paint. */
  strokeFill?: Exclude<Fill, { fillType: 'image' } | { fillType: 'none' }>;
  strokeDashStyle?: string;
  strokeCustomDash?: Array<{ dash: number; space: number }>;
  strokeLineCap?: 'butt' | 'round' | 'square';
  strokeLineJoin?: 'round' | 'bevel' | 'miter';
  strokeMiterLimit?: number;
  strokeAlignment?: 'ctr' | 'in';
  strokeCmpd?: string;
  strokeHeadEnd?: ArrowEnd;
  strokeTailEnd?: ArrowEnd;
  geom: ShapeGeom;
  /** Optional text body (`<xdr:txBody>`, ECMA-376 §20.5.2.34). Present for
   *  text boxes (`txBox="1"`) and any other shape that carries visible text. */
  text?: ShapeText;
}

export interface ShapeText {
  /** DrawingML vertical text mode (ECMA-376 §20.1.10.83). */
  vert?: string;
  /** Center the longest column along its axis (§21.1.2.1.1). */
  anchorCtr?: boolean;
  /** Include spacing at the first/last paragraph edges (§21.1.2.1.1). */
  spcFirstLastPara?: boolean;
  /** `<a:bodyPr@anchor>` — vertical alignment of the text block within the
   *  shape rect. `t` (top, default), `ctr` (middle), `b` (bottom). */
  anchor: string;
  /** `<a:bodyPr@wrap>` — `square` (wrap to width) | `none`. */
  wrap: string;
  /** `<a:bodyPr>` autofit child — `'sp'` (`spAutoFit`), `'norm'` (`normAutofit`),
   *  or `'none'` (`noAutofit`/absent). ECMA-376 §21.1.2.1.1-.3. Always present
   *  (default `'none'`), mirroring the core `TextBody.autoFit`. */
  autoFit?: string;
  /** `<a:normAutofit@fontScale>` — stored font-shrink fraction (e.g. 0.625 for
   *  `fontScale="62500"`). Null/absent when unset. Modeled for parity with
   *  pptx; the xlsx renderer does not currently apply it. */
  fontScale?: number | null;
  /** `<a:normAutofit@lnSpcReduction>` — stored line-spacing reduction fraction
   *  (e.g. 0.20 for `lnSpcReduction="20000"`). Null/absent when unset. */
  lnSpcReduction?: number | null;
  /** `<a:bodyPr@vertOverflow>` (ECMA-376 §20.1.10.84): `'overflow'` (the
   *  default), `'ellipsis'` or `'clip'`. Absent when the source format has no
   *  such setting. */
  vertOverflow?: 'overflow' | 'ellipsis' | 'clip';
  /** `<a:bodyPr@horzOverflow>` (§20.1.10.69): `'overflow'` (the default) or
   *  `'clip'`. Absent when the source format has no such setting. */
  horzOverflow?: 'overflow' | 'clip';
  /** `<a:bodyPr@lIns>` — left text inset in EMU (ECMA-376 §21.1.2.1.1). Always
   *  present; the spec default 91440 EMU (7.2 pt) when the attribute is absent.
   *  Same EMU convention as `ShapeParagraph.marL`. */
  lIns: number;
  /** `<a:bodyPr@tIns>` — top text inset in EMU. Default 45720 (3.6 pt). */
  tIns: number;
  /** `<a:bodyPr@rIns>` — right text inset in EMU. Default 91440 (7.2 pt). */
  rIns: number;
  /** `<a:bodyPr@bIns>` — bottom text inset in EMU. Default 45720 (3.6 pt). */
  bIns: number;
  paragraphs: ShapeParagraph[];
}

export interface ShapeParagraph {
  /** `<a:pPr@algn>` — `l` (default) | `ctr` | `r` (default when `rtl`) |
   *  `just` | `dist`. */
  align: string;
  /** `<a:pPr@rtl>` — whether the paragraph reads right-to-left
   *  (ECMA-376 §21.1.2.2.7). Omitted (undefined) when false. */
  rtl?: boolean;
  /** `<a:pPr@marL>` — left margin in EMU (ECMA-376 §21.1.2.2.7,
   *  `CT_TextParagraphProperties`), from the paragraph or its level in the
   *  body's `a:lstStyle`, like the fields below. Omitted (undefined) when
   *  unset. */
  marL?: number;
  /** `<a:pPr@marR>` — right margin in EMU (ECMA-376 §21.1.2.2.7).
   *  Omitted (undefined) when unset. */
  marR?: number;
  /** `<a:pPr@indent>` — first-line indent in EMU (negative = hanging),
   *  ECMA-376 §21.1.2.2.7. Omitted (undefined) when unset. */
  indent?: number;
  /** `<a:pPr@defTabSz>` — default tab interval in EMU; omitted when unset. */
  defTabSz?: number;
  /** Authored `<a:pPr>/<a:tabLst>/<a:tab>` stops, in EMU. */
  tabStops?: { pos: number; algn: string }[];
  /** `<a:pPr>/<a:lnSpc>` line spacing (ECMA-376 §21.1.2.2.5);
   *  omitted when unset. */
  spaceLine?: SpaceLine | null;
  /** `<a:pPr>/<a:spcBef>` space before the paragraph (ECMA-376 §21.1.2.2.10);
   *  omitted when unset. */
  spaceBefore?: SpaceLine | null;
  /** `<a:pPr>/<a:spcAft>` space after the paragraph (ECMA-376 §21.1.2.2.9);
   *  omitted when unset. */
  spaceAfter?: SpaceLine | null;
  /** The list marker (ECMA-376 §21.1.2.4), `char` or `autoNum`, from the
   *  paragraph or its level in the body's `a:lstStyle`. `color` is a CSS
   *  colour, as in the runs; `lvl` is `<a:pPr@lvl>`, the level the numbers
   *  count on, omitted when 0. Without a marker it is omitted (undefined) on
   *  the first level and `none` with its `lvl` on a deeper one. */
  bullet?: Bullet & { lvl?: number };
  runs: ShapeTextRun[];
}

/** A run within a shape paragraph — tagged union mirroring the Rust enum
 *  (matches the pptx `TextRun` shape): styled text, a soft line break, or an
 *  OMML equation. Excel stores "Insert > Equation" as OMML inside the shared
 *  DrawingML `<xdr:txBody>` grammar (ECMA-376 §22.1), like PowerPoint. */
export type ShapeTextRun =
  | {
      type: 'text';
      text: string;
      bold: boolean;
      italic: boolean;
      /** Font size in points (already converted from `<a:rPr@sz>` 100ths-of-a-pt).
       *  0 = inherit (renderer falls back to its default). */
      size: number;
      /** `<a:rPr@spc>` in points (§20.1.10.74). */
      spacing?: number;
      color?: string;
      fontFace?: string;
      /** `<a:latin@charset>` (ECMA-376 §20.1.10.41, a signed byte): the
       *  document's record of {@link fontFace}'s code page. It decides Excel's
       *  Far East line class for the face; it does not select a face. */
      fontCharset?: number;
      /** East-Asian typeface (`<a:ea@typeface>`, ECMA-376 §21.1.2.3.1).
       *  A distinct face is retained for future script-run routing; the
       *  single-resource Office line projection declines mixed face slots. */
      fontFaceEa?: string;
      /** Complex-script typeface (`<a:cs@typeface>`, ECMA-376 §21.1.2.3.1).
       *  A distinct face is not applied to a whole-line metric until script
       *  runs can be resolved independently. */
      fontFaceCs?: string;
      /** Symbol typeface (`<a:sym@typeface>`, ECMA-376 §21.1.2.3.10): the
       *  face of the run's F0-shifted (U+F020..U+F0FF) symbol codes. */
      fontFaceSym?: string;
    }
  | {
      type: 'break';
      /** `<a:br>/<a:rPr@sz>` in points: the height of a line that holds only
       *  this break. Omitted (undefined) when unset. */
      fontSize?: number;
    }
  | {
      type: 'math';
      /** OMML AST (shared `MathNode` model) for the equation. */
      nodes: MathNode[];
      /** true = alone on its line, false = beside text. */
      display: boolean;
      /** Point size when the run carries an explicit `rPr@sz`; else 11. */
      fontSize?: number;
      color?: string;
    };

export type ShapeGeom =
  | {
      type: 'preset';
      name: string;
      /** Adjust handles from `<a:avLst><a:gd>` in `adj1..adj8` order
       *  (ECMA-376 §19.5.31.3 / §20.1.9.5). `null` entries mean "use the
       *  preset's declared default". Omitted entirely when the shape has no
       *  `<a:avLst>`. Consumed by the shared `renderPresetShape` engine. */
      adj?: (number | null)[];
    }
  | { type: 'custom'; paths: PathInfo[] }
  /** Bitmap (or vector) picture leaf inside a `<xdr:grpSp>`. `imagePath` is the
   *  zip path of the drawing's relationship target — the blip's raster `r:embed`
   *  fallback, or the SVG itself when no raster is embedded — and `mimeType` its
   *  MIME. Bytes are fetched lazily by path; nothing is inlined as base64. */
  | {
      type: 'image';
      imagePath: string;
      /** MIME type of the blip at {@link imagePath} (e.g. `image/png`, or
       *  `image/svg+xml` for the SVG-only fallback). */
      mimeType: string;
      /** Vector original from the Microsoft `asvg:svgBlip` extension
       *  (MS-ODRAWXML), as a zip path. Prefer this over `imagePath` (the raster
       *  fallback, or the SVG itself when no raster blip is embedded). Absent
       *  when the picture carries no svgBlip extension. Its MIME is always
       *  `image/svg+xml` and is owned by the SVG decoder. */
      svgImagePath?: string;
      /** ECMA-376 §20.1.8.55 `<a:srcRect>` source-image crop on the leaf pic
       *  (signed fractions from each edge; visible region `[l, t, 1-r,
       *  1-b]`). Absent ⇒ the whole blip fills the leaf rect. Honored identically
       *  to the top-level {@link ImageAnchor.srcRect} (raster only). */
      srcRect?: { l: number; t: number; r: number; b: number };
      /** Legacy whole-leaf opacity (0..1) for model-source callers, applied
       *  via `globalAlpha`. Parsed leaves carry `<a:alphaModFix>` in
       *  {@link blipEffects} instead, so it is never applied twice. */
      alpha?: number;
      /** ECMA-376 §20.1.8.23 `<a:duotone>` recolour on the leaf pic. Absent ⇒
       *  no effect. */
      duotone?: Duotone;
      /** Ordered CT_Blip effects (§20.1.8.13) on the leaf pic, applied to the
       *  decoded pixels in authored order. Absent for a plain picture or a
       *  lone duotone (see {@link duotone}). */
      blipEffects?: BlipEffect[];
    };

/** ECMA-376 §20.1.8.23 `<a:duotone>` image effect, resolved to its two endpoint
 *  colours (mirrors the shared Rust `ooxml_common::blip::Duotone`). `clr1` is the
 *  dark endpoint (luminance 0), `clr2` the light endpoint (luminance 1); both are
 *  6-char uppercase hex WITHOUT a leading `#`, with per-colour transforms already
 *  applied by the parser. */
export interface Duotone {
  clr1: string;
  clr2: string;
}

export interface PathInfo {
  w: number;
  h: number;
  /** ECMA-376 §20.1.9.15 `a:path@fill` when not `norm` (ST_PathFillMode
   *  §20.1.10.37). `none` leaves the path unfilled. */
  fill?: 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess';
  /** ECMA-376 §20.1.9.15 `a:path@stroke`; present only when `false`. */
  stroke?: false;
  commands: PathCmd[];
}

export type PathCmd =
  | { op: 'moveTo'; x: number; y: number }
  | { op: 'lineTo'; x: number; y: number }
  | { op: 'cubicBezTo'; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { op: 'quadBezTo'; x1: number; y1: number; x2: number; y2: number }
  /** ECMA-376 §20.1.9.3. stAng/swAng in 60000ths of a degree. wr/hr in
   *  the path's own coordinate units. Pen position is the arc start. */
  | { op: 'arcTo'; wr: number; hr: number; stAng: number; swAng: number }
  | { op: 'close' };

/**
 * Image anchored to a rectangle of cells (EMU offsets within the anchor cells).
 * 914400 EMU = 1 inch, 9525 EMU = 1 px @ 96 DPI.
 */
export interface ImageAnchor {
  /** DrawingML document order; higher values paint above lower values. */
  zOrder?: number;
  fromCol: number;
  fromColOff: number;
  fromRow: number;
  fromRowOff: number;
  toCol: number;
  toColOff: number;
  toRow: number;
  toRowOff: number;
  /** `twoCellAnchor@editAs` (ECMA-376 §20.5.2.33; normative fact). It governs
   *  how band edits move/resize the picture (§20.5.3.2). For a tagged
   *  `twoCellAnchor`, the initial display rect is always `from`/`to`.
   *  Library compatibility policy: only untagged `"oneCell"` models size from
   *  `nativeExtCx/Cy`. Absent ⇒ default `"twoCell"`. */
  editAs?: string;
  /** XML anchor element kind (normative fact). Absent = not recorded. */
  anchorTag?: DrawingAnchorTag;
  /** `<xdr:oneCellAnchor><xdr:ext cx cy>` in EMU (§20.5.2.24): the
   *  anchor-level display size. Absent for twoCellAnchor. */
  anchorExtCx?: number;
  anchorExtCy?: number;
  /** `<xdr:pic><xdr:spPr><a:xfrm><a:ext cx cy>` in EMU: the raw child
   *  transform extent. 0 = unavailable. */
  nativeExtCx: number;
  nativeExtCy: number;
  /** Non-identity `<a:xfrm>` transform. Rotation is clockwise degrees. */
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** Zip path of the blip inside the package (e.g. `xl/media/image1.png`). The
   *  blip's own `r:embed` raster fallback when an svgBlip extension is present;
   *  otherwise the only source. Falls back to the SVG part itself when the
   *  picture has no raster `r:embed`. Bytes are fetched lazily by path. */
  imagePath: string;
  /** MIME type of the blip at {@link ImageAnchor.imagePath} (e.g. `image/png`,
   *  or `image/svg+xml` for the SVG-only fallback). */
  mimeType: string;
  /** Vector original from the Microsoft `asvg:svgBlip` extension (MS-ODRAWXML),
   *  as a zip path. Preferred over `imagePath` (the raster fallback, or the SVG
   *  itself when no raster blip is embedded). Absent when the picture carries no
   *  svgBlip extension. Its MIME is always `image/svg+xml` and is owned by the
   *  SVG decoder. */
  svgImagePath?: string;
  /** ECMA-376 §20.1.8.55 `<a:srcRect>` source-image crop. Each edge inset is a
   *  signed fraction of the source bitmap, measured from its edge, so the visible
   *  source region is `[l, t, 1-r, 1-b]`. Absent (the common case) ⇒ the whole
   *  blip fills the anchor rect; when present, the renderer draws only the
   *  cropped sub-rectangle (raster only — a metafile is rasterized to the
   *  display box, so its crop can't be honored faithfully and is skipped). */
  srcRect?: { l: number; t: number; r: number; b: number };
  /** Legacy whole-picture opacity (0..1) for model-source callers. The
   *  renderer sets `ctx.globalAlpha` so the picture composites over the cells
   *  beneath it. Parsed pictures carry `<a:alphaModFix>` (§20.1.8.6) in
   *  {@link blipEffects} instead, so the modulation is applied exactly once. */
  alpha?: number;
  /** ECMA-376 §20.1.8.23 `<a:duotone>` recolour effect. Absent (the common case)
   *  ⇒ no effect. When present, the renderer remaps the image along the
   *  `clr1`→`clr2` luminance ramp before drawing. */
  duotone?: Duotone;
  /** Ordered CT_Blip effects (§20.1.8.13), shared with DOCX and PPTX: each
   *  duotone carries its own palette and alpha effects apply at their
   *  authored position. Absent for a plain picture or a lone duotone. */
  blipEffects?: BlipEffect[];
}

/** Rectangular worksheet-model range; distinct from Viewer selection state. */
export interface WorksheetCellRange {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

export interface Hyperlink {
  col: number;
  row: number;
  /** External target (ECMA-376 §18.3.1.47 `r:id`, resolved via worksheet rels).
   *  `null` for a purely internal hyperlink. */
  url: string | null;
  /** Internal target (§18.3.1.47 `location`): a defined name or a cell reference
   *  such as `Sheet1!A1`. Present when the hyperlink navigates within the
   *  workbook rather than to an external URL. */
  location?: string | null;
  /** Optional display text (§18.3.1.47 `display`). Not used for rendering. */
  display?: string | null;
}

export interface ConditionalFormat {
  sqref: WorksheetCellRange[];
  rules: CfRule[];
  /** Of this block's rules that apply a differential format, only the first
   *  that matches a cell applies to it (an OpenDocument conditional format;
   *  overlapping blocks still all apply). */
  firstMatch?: boolean;
}

/**
 * One `<cfRule>` (ECMA-376 §18.3.1.10). `stopIfTrue`: once this rule matches
 * a cell, no lower-priority rule applies to that cell. Every rule type carries
 * it (`expression` always; the others only when set, so an absent value means
 * false), including `colorScale` / `dataBar` / `iconSet`, which match every
 * numeric cell they format while their optional `activeFormula` (the rule's
 * own formula, [MS-XLSX] 2.6.27) is nonzero. Formulas are not evaluated: an
 * activity formula or `cellIs` operand is used only when it is a literal or
 * a single-cell reference to a cached value, and otherwise the rule does not
 * match. A rule the evaluator cannot evaluate neither formats nor stops lower
 * rules (#1547). `extThresholdFormula` marks an effective linked x14
 * threshold that cannot be admitted. Ambiguous extension IDs use an `other`
 * marker. Its provenance uses fixed bits expression=1, cellIs=2, activity=4,
 * threshold=8; unknown bits have no meaning.
 */
export type CfRule =
  | { type: 'cellIs'; operator: string; formulas: string[]; dxfId: number | null; priority: number; stopIfTrue?: boolean }
  | { type: 'expression'; formula: string; dxfId: number | null; priority: number; stopIfTrue: boolean }
  | { type: 'colorScale'; stops: CfStop[]; priority: number; activeFormula?: string; stopIfTrue?: boolean }
  | { type: 'dataBar'; color: string; min: CfValue; max: CfValue; priority: number; gradient: boolean; activeFormula?: string; extThresholdFormula?: boolean; stopIfTrue?: boolean }
  | { type: 'top10'; top: boolean; percent: boolean; rank: number; dxfId: number | null; priority: number; stopIfTrue?: boolean }
  | { type: 'aboveAverage'; aboveAverage: boolean; equalAverage?: boolean; stdDev?: number; dxfId: number | null; priority: number; stopIfTrue?: boolean }
  | { type: 'iconSet'; iconSet: string; cfvos: CfValue[]; reverse: boolean; priority: number; customIcons?: CfIcon[]; activeFormula?: string; stopIfTrue?: boolean }
  | { type: 'other'; kind: string; priority: number; unsupportedFormulaPhases?: number; stopIfTrue?: boolean };

export interface CfIcon {
  iconSet: string;
  iconId: number;
}

export interface CfStop {
  kind: string;
  value: string | null;
  color: string;
}

export interface CfValue {
  kind: string;
  value: string | null;
}

export interface Row {
  index: number;
  height: number | null;
  /** `<row customHeight>` (ECMA-376 §18.3.1.73). A true value suppresses
   *  display-time auto-fit even when `ht` is omitted. */
  customHeight?: boolean;
  cells: Cell[];
  /** Outline (grouping) depth 0-7 (ECMA-376 §18.3.1.73 `<row outlineLevel>`).
   *  Omitted on the wire when `0` (ungrouped); read as `outlineLevel ?? 0`. */
  outlineLevel?: number;
  /** `<row collapsed>` (§18.3.1.73): `true` on a summary row whose
   *  one-level-deeper detail rows are collapsed. Omitted when false. */
  collapsed?: boolean;
  /** `<row hidden>` (§18.3.1.73): `true` when the row is hidden — most often
   *  because a collapsed outline hides its detail rows. Distinct from
   *  `height === 0`. Omitted on the wire when false. */
  hidden?: boolean;
}

/** How a sheet is printed, in the terms of ECMA-376 §18.3.1. The library does not
 * print; the values are for applications that do. A value that the source does
 * not hold, or holds in an invalid form, is absent; where a default is named here,
 * it then applies.
 *
 * The print area and the print titles are not here: they are the entries
 * `_xlnm.Print_Area` and `_xlnm.Print_Titles` of {@link Worksheet.definedNames}. */
export interface PrintSettings {
  /** `<pageSetup>` (§18.3.1.63). Absent is not the same as present without
   *  `paperSize`: the first leaves the paper to the application, the second means
   *  the schema default, 1 (Letter). */
  pageSetup?: PageSetup;
  /** `<sheetPr><pageSetUpPr fitToPage>` (§18.3.1.65): scale to `fitToWidth` and
   *  `fitToHeight` instead of by `scale`. Default false. */
  fitToPage?: boolean;
  /** `<pageMargins>` (§18.3.1.62). */
  pageMargins?: PageMargins;
  /** `<printOptions>` (§18.3.1.70). */
  printOptions?: PrintOptions;
  /** Breaks between rows, `<rowBreaks>` (§18.3.1.74), in document order. */
  rowBreaks?: PageBreak[];
  /** Breaks between columns, `<colBreaks>` (§18.3.1.14), in document order. */
  colBreaks?: PageBreak[];
  /** `<headerFooter>` (§18.3.1.46). */
  headerFooter?: HeaderFooter;
}

/** Paper, scaling and page numbers of a printed sheet (ECMA-376 §18.3.1.63). */
export interface PageSetup {
  /** Number of a paper size, such as 9 for A4. Default 1, Letter. */
  paperSize?: number;
  /** Size of a custom paper with its unit, such as `210mm`. With `paperHeight`
   *  it takes the place of `paperSize`. */
  paperWidth?: string;
  paperHeight?: string;
  /** Default `default`. */
  orientation?: 'default' | 'portrait' | 'landscape';
  /** Percentage from 10 to 400. Default 100. */
  scale?: number;
  /** Number of pages across if the sheet is fitted; 0 sets no limit. Default 1. */
  fitToWidth?: number;
  /** Number of pages down if the sheet is fitted; 0 sets no limit. Default 1. */
  fitToHeight?: number;
  /** Default `downThenOver`. */
  pageOrder?: 'downThenOver' | 'overThenDown';
  /** Number of the first page if `useFirstPageNumber` is true. Default 1. */
  firstPageNumber?: number;
  /** Default false: pages are numbered automatically. */
  useFirstPageNumber?: boolean;
}

/** Page margins in inches (ECMA-376 §18.3.1.62). The schema requires all six and
 *  has no default for them. */
export interface PageMargins {
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  /** From the top edge of the paper to the header. */
  header?: number;
  /** From the bottom edge of the paper to the footer. */
  footer?: number;
}

/** What a printed sheet shows beside its cells (ECMA-376 §18.3.1.70). All default
 *  to false. */
export interface PrintOptions {
  /** Whether grid lines print: false also if the source's `gridLinesSet` is off. */
  gridLines?: boolean;
  /** Row and column headings. */
  headings?: boolean;
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
}

/** One page break (`CT_Break`, ECMA-376 §18.3.1.3). */
export interface PageBreak {
  /** 1-based number of the last row or column before the break. */
  id: number;
  /** Zero-based first column (of a row break) or row (of a column break) that the
   *  break covers. Default 0. */
  min?: number;
  /** Zero-based last column or row that the break covers. Default 0. */
  max?: number;
  /** Whether the break was set by hand. Default false. */
  man?: boolean;
}

/** Headers and footers of a printed sheet (ECMA-376 §18.3.1.46). The texts hold
 *  their codes, such as `&L` and `&P`, uninterpreted. */
export interface HeaderFooter {
  /** Header of every page that no other header is for. */
  oddHeader?: string;
  oddFooter?: string;
  /** Used only if `differentOddEven` is true. */
  evenHeader?: string;
  evenFooter?: string;
  /** Used only if `differentFirst` is true. */
  firstHeader?: string;
  firstFooter?: string;
  /** Default false. */
  differentFirst?: boolean;
  /** Default false. */
  differentOddEven?: boolean;
  /** Scale the texts with the sheet. Default true. */
  scaleWithDoc?: boolean;
  /** Align the texts with the left and right margins. Default true. */
  alignWithMargins?: boolean;
}

/** `<sheetPr><outlinePr>` flags (ECMA-376 §18.3.1.61). Both default to `true`. */
export interface OutlinePr {
  /** `true` (default) ⇒ a group's summary row sits *below* its detail rows;
   *  `false` ⇒ above. */
  summaryBelow: boolean;
  /** `true` (default) ⇒ a group's summary column sits to the *right* of its
   *  detail columns; `false` ⇒ to the left. */
  summaryRight: boolean;
}

export interface Cell {
  col: number;
  row: number;
  value: CellValue;
  /** Effective style index into the styles table. An omitted `c/@s` inherits
   *  its column's `<col style>` in the parser; absent here means Normal (0).
   *  Explicit `c/@s="0"` remains distinct while inheritance is resolved. */
  styleIndex?: number;
  /** Raw `<f>` formula text (ECMA-376 §18.3.1.40), when present. It is
   *  informational only (for example selection context): formulas are never
   *  calculated, and the cell always renders its cached `value`. */
  formula?: string;
  /** Whether this cell displays its phonetic hint (furigana). The parser
   *  resolves it as `cell/@ph ?? row/@ph ?? false` — the per-cell `<c ph>`
   *  (ECMA-376 §18.3.1.4) wins when present (an explicit `ph="0"` overrides an
   *  enabled row), otherwise the row-level `<row ph>` (§18.3.1.73) is inherited,
   *  otherwise the schema default (false). Omitted on the wire when false, so
   *  read as `showPhonetic ?? false`. A cell whose String Item carries `<rPh>`
   *  runs still shows NO furigana unless the resolved value is true. */
  showPhonetic?: boolean;
}

export type CellValue =
  | { type: 'empty' }
  | {
      type: 'text';
      text: string;
      runs?: Run[];
      /** ECMA-376 §18.4.6 phonetic runs (furigana) carried over from the
       *  resolved String Item. Present for inline strings, and populated by
       *  {@link resolveSharedStrings} for shared-string cells. Absent when the
       *  string has no furigana. */
      phoneticRuns?: PhoneticRun[];
      /** ECMA-376 §18.4.3 phonetic display properties (font index / char set /
       *  alignment) for the furigana above. Absent when the `<si>` had no
       *  `<phoneticPr>`. */
      phoneticPr?: PhoneticProperties;
      /** The line feeds of `text` are the boundaries of the cell's display
       *  content (the paragraphs and line breaks of an OpenDocument cell, the
       *  line breaks of a quoted CSV or TSV field), which start a line
       *  whatever the cell's `wrapText`. Absent for a SpreadsheetML string,
       *  whose line feeds break a line only under `wrapText` (ECMA-376
       *  §18.8.1). */
      explicitBreaks?: boolean;
    }
  | { type: 'number'; number: number }
  | { type: 'bool'; bool: boolean }
  | { type: 'error'; error: string }
  /** Shared-string reference into `ParsedWorkbook.sharedStrings` (ECMA-376
   *  §18.4.8). Resolved to `{ type: 'text', ... }` by the workbook before the
   *  renderer (or any other consumer) sees it, so downstream code never
   *  encounters this variant. */
  | { type: 'shared'; si: number };

/** ECMA-376 §18.4.6 `<rPh sb=".." eb="..">` — one furigana run. `sb`/`eb` are
 *  zero-based character offsets into the base text; the hint `text` is shown
 *  over base characters `[sb, eb)`. */
export interface PhoneticRun {
  /** Zero-based start character offset into the base text (inclusive). */
  sb: number;
  /** Zero-based end character offset into the base text (exclusive). */
  eb: number;
  /** The phonetic hint text (e.g. the katakana reading). */
  text: string;
}

/** ECMA-376 §18.18.57 ST_PhoneticType — the East-Asian character set the
 *  furigana is displayed in. Absent on {@link PhoneticProperties} defaults to
 *  `'fullwidthKatakana'` per the CT_PhoneticPr schema. */
export type PhoneticType =
  | 'fullwidthKatakana'
  | 'halfwidthKatakana'
  | 'Hiragana'
  | 'noConversion';

/** ECMA-376 §18.18.56 ST_PhoneticAlignment — how the furigana is aligned over
 *  the base text. Absent on {@link PhoneticProperties} defaults to `'left'`. */
export type PhoneticAlignment = 'left' | 'center' | 'distributed' | 'noControl';

/** ECMA-376 §18.4.3 `<phoneticPr>` — phonetic display properties. */
export interface PhoneticProperties {
  /** Zero-based index into `Styles.fonts` (§18.18.32 ST_FontId). Out of bounds
   *  falls back to font 0 (§18.4.3). Drives the furigana font size / family. */
  fontId: number;
  /** §18.18.57 — absent means `'fullwidthKatakana'` (schema default). */
  type?: PhoneticType;
  /** §18.18.56 — absent means `'left'` (schema default). */
  alignment?: PhoneticAlignment;
}

export interface Run {
  text: string;
  font?: RunFont;
}

export interface RunFont {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  size?: number;
  color?: string | null;
  name?: string | null;
  /** `<rPr><charset>` / `<family>` of the run's face (as on {@link CellFont}). */
  charset?: number;
  family?: number;
  /**
   * Underline style when not the default single line. ECMA-376 §18.4.13
   * (`ST_UnderlineValues`): "double" | "singleAccounting" | "doubleAccounting".
   * Absent means single (when `underline` is true) or no underline.
   */
  underlineStyle?: string;
  /**
   * ECMA-376 §18.4.6 (`ST_VerticalAlignRun`): "superscript" | "subscript".
   * Absent leaves the run on the baseline.
   */
  vertAlign?: 'superscript' | 'subscript';
  /** The run's `<rPr>` color is confirmed to be authored exactly like the
   *  Normal style font's color. Excel then draws a table style's font color
   *  over it; any other run keeps its own color. Omitted = false. */
  normalColor?: boolean;
}

export interface SharedString {
  text: string;
  runs?: Run[];
  /** ECMA-376 §18.4.6 phonetic runs (furigana). Absent when the `<si>` has no
   *  `<rPh>`. */
  phoneticRuns?: PhoneticRun[];
  /** ECMA-376 §18.4.3 phonetic display properties. Absent when the `<si>` has
   *  no `<phoneticPr>`. */
  phoneticPr?: PhoneticProperties;
}

export interface NumFmt {
  numFmtId: number;
  /** The format code. For an OpenDocument sheet a section may end in `[.]`,
   *  which SpreadsheetML does not have: its decimal point shows only before a
   *  decimal (`0.##[.]` writes 1 as `1`). One that ends in `[/]` shows the
   *  nearest fraction, not the one Excel chooses. */
  formatCode: string;
  /** Per numeric section of `formatCode` (the text section excluded), the
   *  divisor applied to the value once the section is selected: an
   *  OpenDocument `number:display-factor` (ODF 1.3 Part 3 §19.346), which a
   *  SpreadsheetML code cannot spell. Absent: no section divides. */
  sectionDivisors?: number[];
}

export interface Styles {
  fonts: CellFont[];
  fills: CellFill[];
  borders: Border[];
  cellXfs: CellXf[];
  numFmts: NumFmt[];
  dxfs: Dxf[];
}

export interface Dxf {
  font: CellFont | null;
  fill: CellFill | null;
  border: Border | null;
  /** Number format override from the dxf (ECMA-376 §18.8.17). When a
   *  conditional-formatting rule matches, this numFmt replaces the cell's own
   *  style numFmt for rendering — e.g. switching a calendar cell from `d` to
   *  `m"月"d"日"` on the first day of each month. */
  numFmt?: NumFmt | null;
  /** The dxf `<font>` toggles as authored, present when the dxf has a
   *  `<font>`: `font.bold` etc. cannot tell an absent element from an
   *  explicit off, which a differential format needs (see DxfFontToggles). */
  fontToggles?: DxfFontToggles;
}

/**
 * A differential font's toggles (ECMA-376 §18.8.14-15 dxf, §18.8.2 b
 * CT_BooleanProperty `val` default true): a key is absent when the dxf's
 * `<font>` omits the element (no change) and `false` for an explicit off
 * (`val="0"`, or `<u val="none"/>`), which turns off what an earlier format
 * turned on.
 */
export interface DxfFontToggles {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** `true` when the differential font names the automatic color
   *  (`<color auto="1"/>`), which a later layered format applies over an
   *  earlier color. */
  automaticColor?: boolean;
}

export interface CellFont {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  size: number;
  color: string | null;
  name: string | null;
  /** ECMA-376 §18.8.33: authored major/minor theme reference, distinct from name. */
  scheme?: 'major' | 'minor';
  /** Authored SpreadsheetML charset metadata; it does not select a face alone. */
  charset?: number;
  /** ECMA-376 §18.8.18 `<family val>` (ST_FontFamily §18.18.94): 1 Roman,
   *  2 Swiss, 3 Modern, 4 Script, 5 Decorative. The renderer's generic class. */
  family?: number;
  /** ECMA-376 §18.4.13 ST_UnderlineValues — see RunFont.underlineStyle. */
  underlineStyle?: string;
  /** ECMA-376 §18.4.6 ST_VerticalAlignRun on a cell-level <font>. */
  vertAlign?: 'superscript' | 'subscript';
}

export interface CellFill {
  patternType: string;
  fgColor: string | null;
  bgColor: string | null;
  /** Set when the style's `<fill>` was a `<gradientFill>`; patternType stays "none". */
  gradient?: GradientFillSpec | null;
}

export interface GradientFillSpec {
  /** "linear" (default) or "path". */
  gradientType: string;
  /** Rotation in degrees for linear gradients (0 = left→right). */
  degree: number;
  /** Path-gradient bounding box (0..1) — unused for linear. */
  left: number;
  right: number;
  top: number;
  bottom: number;
  stops: { position: number; color: string }[];
}

export interface Border {
  left: BorderEdge | null;
  right: BorderEdge | null;
  top: BorderEdge | null;
  bottom: BorderEdge | null;
  diagonalUp?: BorderEdge | null;
  diagonalDown?: BorderEdge | null;
  /** Inner horizontal rule between rows inside a region
   *  (ECMA-376 §18.8.40 `tableStyleElement/border/horizontal`).
   *  Only set on table-style dxfs; absent on cell-level borders. */
  horizontal?: BorderEdge | null;
  /** Inner vertical rule between columns inside a region. */
  vertical?: BorderEdge | null;
}

export interface BorderEdge {
  style: string;
  color: string | null;
}

export interface CellXf {
  fontId: number;
  fillId: number;
  borderId: number;
  numFmtId: number;
  alignH: string | null;
  alignV: string | null;
  wrapText: boolean;
  /** Indentation level (each level ≈ 3 characters, ECMA-376 §18.8.44) */
  indent?: number;
  /** Text rotation: 1–90 = counter-clockwise °, 91–180 = (val−90)° clockwise, 255 = stacked */
  textRotation?: number;
  shrinkToFit?: boolean;
  /** `<alignment readingOrder>` (ECMA-376 §18.8.1) — 0 = context (default),
   *  1 = LTR, 2 = RTL. Drives canvas `direction`. */
  readingOrder?: number;
  /** The font color is the cell's own formatting: the cell font's `<color>`,
   *  or its cell style's, is authored differently from the Normal style font's.
   *  Excel draws it over a table style's element font color. Omitted = false. */
  ownFontColor?: boolean;
}

export interface ParsedWorkbook {
  workbook: Workbook;
  styles: Styles;
  sharedStrings: SharedString[];
  /**
   * Host layout settled before parsing for a model-source workbook whose
   * archive asked the host to measure its Normal font (ECMA-376 §18.3.1.13
   * maximum digit width, in CSS pixels). Absent for OOXML packages, whose grid
   * measures the Normal font when it binds a worksheet.
   */
  layoutMetrics?: { maximumDigitWidth: number };
}

export interface ViewportRange {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

/** Emitted once per cell that has text, with the cell's canvas-pixel bounds. */
export interface XlsxTextRunInfo {
  /** Worksheet name used by Office CLI's `/Sheet/A1` addressing. */
  sheetName: string;
  /** Stable A1 cell reference within {@link sheetName}. */
  cellRef: string;
  text: string;
  /** Canvas CSS-pixel x of the cell's top-left corner. */
  x: number;
  /** Canvas CSS-pixel y of the cell's top-left corner. */
  y: number;
  /** Cell width in canvas CSS pixels. */
  width: number;
  /** Cell height in canvas CSS pixels. */
  height: number;
  row: number;
  col: number;
}

/** Public options for {@link XlsxWorkbook.renderViewport}. */
export interface XlsxRenderViewportOptions {
  width?: number;
  height?: number;
  dpr?: number;
  /** Decoded-raster budget shared with DOCX/PPTX. Adaptive mode lowers image
   *  resolution instead of rejecting the whole worksheet frame. */
  imageResources?: import('@silurus/ooxml-core').ImageResourceOptions;
  defaultFontFamily?: string;
  defaultFontSize?: number;
  scrollOffsetX?: number;
  scrollOffsetY?: number;
  freezeRows?: number;
  freezeCols?: number;
  /** Scale factor applied to all cell/header dimensions (default 1). */
  cellScale?: number;
  /** Called once per cell that contains text, with canvas-pixel position and cell address. */
  onTextRun?: (info: XlsxTextRunInfo) => void;
  /** Highlighted row range for selected row headers (1-indexed inclusive).
   *  `strong: true` → light blue + blue border (rows / cols / all selection modes).
   *  `strong: false` → slightly darker grey (cells selection mode). */
  selectedRowRange?: { start: number; end: number; strong: boolean } | null;
  /** Same shape as selectedRowRange, for column headers. */
  selectedColRange?: { start: number; end: number; strong: boolean } | null;
  /**
   * Replacement text for the `Sheet "…" could not be displayed` placeholder of
   * a sheet whose part failed to parse (see {@link XlsxWorkbook.partFailures}).
   * Static text, or a function of the failure evaluated on the main thread
   * (also in worker mode; it may run on every repaint of that sheet, so keep
   * it cheap and pure). Ignored for healthy sheets and dialogsheets.
   */
  errorPlaceholder?: import('@silurus/ooxml-core').ErrorPlaceholderOption<import('./part-failures').XlsxSheetPartFailure>;
}

/** @internal Resolved host CSS colors for Viewer-owned worksheet chrome. */
export interface XlsxChromeColors {
  readonly background?: string;
  readonly surface?: string;
  readonly mutedSurface?: string;
  readonly text?: string;
  readonly mutedText?: string;
  readonly border?: string;
  readonly selectedSurface?: string;
  readonly accent?: string;
}

/** @internal What the renderer reads from a font-source session
 *  (`LoadOptions.fonts`) in the painting realm: the substitutions whose served
 *  face loaded (keyed per lower-cased authored family; a script-scoped one
 *  paints only runs of its script) and regular full-name aliases
 *  ('lato regular' → 'Lato'), and the private families its faces are
 *  registered under. Absent without sources: font stacks are then exactly
 *  the offline stacks. */
export interface XlsxLoadedFontSources {
  readonly substitutions: ReadonlyMap<string, { readonly family: string; readonly script?: import('@silurus/ooxml-core').FontSubstituteScript }>;
  readonly regularAliases: ReadonlyMap<string, string>;
  /** Lower-cased served family → the private family the session registered
   *  its faces under; every stack names it before the served family
   *  (core `scopeServedFontFamilies`). */
  readonly families: ReadonlyMap<string, string>;
}

/** Internal renderer options. The workbook owns both the byte source and the
 * frame-local decoded image map, so these fields are not part of its public
 * method contract. */
export interface RenderViewportOptions extends XlsxRenderViewportOptions {
  /** @internal Workbook’s resolved regional format. */
  regionalFormat?: string;
  /** @internal Viewer/main-realm MDW for identical hit testing and worker paint.
   * Reapply after every font bind, including render-local row-height clones. */
  authoritativeMdw?: number;
  /** @internal Shape-text faces proven to resolve as themselves in this
   * canvas's realm (core `probeFontFamilyPresence`), by normalized family
   * name. Absent or without a family, that family's shape lines keep the
   * Canvas line box (shape-office-line.ts). */
  installedFontFamilies?: ReadonlySet<string>;
  /** @internal Substitutions and aliases this canvas realm's font-source
   * session (`LoadOptions.fonts`) loaded. Absent without sources. */
  fontSources?: XlsxLoadedFontSources;
  /** @internal The workbook's symbol-font oracle across its renders in this
   * realm (core symbol-face-cache.ts); absent, each render judges afresh. */
  symbolFaces?: import('@silurus/ooxml-core').SymbolFaceOracleCache;
  /** @internal Viewer chrome only; never applied to authored worksheet content. */
  chromeColors?: XlsxChromeColors;
  loadedImages?: Map<string, CanvasImageSource | null>;
  fetchImage?: (path: string, mimeType: string) => Promise<Blob>;
  /** @internal Optional synchronous 3-D chart renderer retained by the workbook. */
  threeD?: ChartThreeDRenderer;
  /** @internal Optional synchronous offline Region Map renderer. */
  regionMap?: ChartRegionMapRenderer;
  /** @internal Optional Microsoft ChartEx renderer. */
  chartEx?: ChartExRenderer;
  /** @internal Placeholder text resolved on the main thread (#1974). */
  errorPlaceholderText?: import('@silurus/ooxml-core/internal/part-failures').WireErrorPlaceholder;
}

export type WorkerRequest =
  | { type: 'init'; wasmUrl: string }
  | {
      type: 'parse';
      regionalFormat: string;
      id: number;
      data: ArrayBuffer;
      resourcePolicy: NormalizedOoxmlResourcePolicy;
      /** Normalized worksheet admission policy. Optional for older internal requests. */
      readonly worksheetPolicy?: import('./internal/worksheet-policy.js').NormalizedXlsxWorksheetPolicy;
      /** Application-selected model source (LoadOptions.legacyXls or ods). */
      source?: import('@silurus/ooxml-core').ModelSourceModuleDescriptor;
      sourceTransfer?: readonly Transferable[];
      sourceOwnerUrl?: string;
    }
  | ({ type: 'openSheetSession'; id: number; sheetIndex: number; sheetName: string } &
      PullSessionIdentity<number>)
  /** Pull one embedded image's raw bytes by zip path from the buffer the worker
   *  retained at parse time. Twin of pptx/docx `extractImage`; xlsx uses the
   *  `type` discriminant. */
  | { type: 'extractImage'; id: number; path: string }
  /** The cells of other sheets that formulas need (formula-cells.ts). Answered
   *  with bytes, as `extractImage` is. */
  | { type: 'readFormulaCells'; id: number; request: import('./formula-cells.js').FormulaCellsRequest }
  | { type: 'resourceUsage'; id: number }
  /** Project the retained archive to GitHub-flavoured markdown
   *  (`XlsxArchive.to_markdown`, the handle already opened at `parse` — no
   *  re-copy of the file). Twin of `extractImage`: the archive stays in the
   *  worker, only the string crosses back. */
  | { type: 'toMarkdown'; id: number };

export type WorkerResponse =
  // The workbook index / worksheet cross the worker boundary as raw UTF-8 JSON
  // bytes (transferred, not cloned); the main thread does the single
  // `TextDecoder.decode` + `JSON.parse` into a `ParsedWorkbook` / `Worksheet`.
  // See `parse_xlsx` (Rust) for why.
  | {
      type: 'parsed';
      id: number;
      workbookJson: ArrayBuffer;
      usage?: OoxmlResourceUsageSnapshot;
      /** Host layout settled for a model source (see ParsedWorkbook.layoutMetrics). */
      layoutMetrics?: { maximumDigitWidth: number };
    }
  | ({ type: 'sheetSessionOpened'; id: number } & PullSessionIdentity<number>)
  | { type: 'imageExtracted'; id: number; bytes: ArrayBuffer }
  // `usage` is absent when the loaded model source has no ZIP accounting.
  | { type: 'resourceUsage'; id: number; usage?: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot }
  | { type: 'markdownRendered'; id: number; markdown: string }
  | ({ type: 'error'; id: number } & WorkerErrorPayload);
