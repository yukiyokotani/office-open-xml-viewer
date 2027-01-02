export {
  XlsxWorkbook,
  type LoadOptions,
  type RenderViewportToBitmapOptions,
} from './workbook.js';
// Cancellation for the engine `load()` factories (not the Viewers).
export type { LoadSignalOptions } from '@silurus/ooxml-core';
export { XlsxViewer, XlsxSheetViewer } from './viewer.js';
// Resolved list-validation values (reachable via XlsxWorkbook.resolveValidationList).
export type { ResolvedList } from './validation-list.js';
export type {
  XlsxViewerOptions,
  XlsxSheetViewerOptions,
  XlsxSheetLoadOptions,
  XlsxViewportOffset,
  XlsxCellViewportRect,
  XlsxScrollToCellOptions,
  HiddenSheetMode,
  XlsxCopyResult,
} from './viewer.js';
export type { XlsxCommentsOptions } from './comment-card.js';
export type {
  ViewerCommentMessageContext,
  ViewerCommentThreadContext,
} from '@silurus/ooxml-core';
export type {
  CellAddress,
  XlsxSelectionArea,
  XlsxSelectionContext,
  XlsxRangeSelectionContext,
  XlsxPlace,
  XlsxElementAnchorMarker,
  XlsxElementContext,
  XlsxSelectionContextCell,
  XlsxSelectionContextOptions,
  XlsxSelectionInput,
  XlsxSelectionState,
} from './selection.js';
export {
  MAX_SELECTION_AREAS,
  MAX_SELECTION_CONTEXT_CELLS,
  MAX_SELECTION_CONTEXT_TEXT_CHARACTERS,
} from './selection.js';
// IX2 find-in-document: the xlsx match-location shape (sheet + A1 cell ref).
// `FindMatch` / `FindMatchesOptions` / `FindSession` come from core (shared across formats).
export type { XlsxMatchLocation } from './find.js';
export type { FindHighlightColors, FindMatch, FindMatchesOptions, FindQuery, FindSession, FindTerm, Mark, MarkBox, MarkMatch, MarkSession, MarkStatus } from '@silurus/ooxml-core';
export type {
  ChartAreaGroupDecorations,
  ChartBarGroupDecorations,
  ChartDecorationLineStyle,
  ChartLabelBox,
  ChartLegendEntryOverride,
  ChartLineGroupDecorations,
  ChartPlotGroup,
  ChartPlotGroupAxisSlot,
  ChartPlotGroupKind,
  ChartRect,
  ChartTextBox,
  ChartTextParagraph,
  ChartTextRun,
  ChartTrendline,
  ChartType,
  ChartOfPie,
  ChartStockBarPaint,
  ChartStockUpDownBarStyle,
  ChartClassicSurfaceBandStyles,
  ChartSurfaceBandFormat,
  ChartThreeD,
  ChartThreeDPictureOptions,
  ChartThreeDSurface,
  ChartThreeDSeriesAxis,
  ChartThreeDRenderer,
  ChartRegionMapRenderer,
  ChartExRenderer,
  TiffRenderer,
  TiffRenderOptions,
  ChartExElementStyle,
  ChartLineDashSegment,
  ChartexHistogramBinning,
  ChartexBoxSeries,
  ChartexBoxWhisker,
  ChartexSunburst,
  ChartexSunburstRow,
  ChartexTreemap,
  ChartexRegionMap,
  ChartexRegionMapRow,
  ChartexGeography,
  ChartexRegionMapColors,
  ChartexValueColorStop,
  DrawingMLCustomDashSegment,
  FillRect,
  Glow,
  ImageFill,
  MathAccent,
  MathArray,
  MathBar,
  MathBorderBox,
  MathBox,
  MathDelimiter,
  MathFraction,
  MathFunc,
  MathGroup,
  MathGroupChr,
  MathLimit,
  MathRenderer,
  MathNary,
  MathNode,
  MathPhant,
  MathRadical,
  MathRun,
  MathScript,
  MathSPre,
  MathStyle,
  MathSvg,
  ChartDisplayUnits,
  ChartDisplayUnitsLabel,
  ChartAxisNumberFormat,
  SecondaryValueAxis,
  SrcRect,
  NoFill,
  Reflection,
  Shadow,
  SoftEdge,
  SpaceLine,
  TileInfo,
  ViewerContextMenuEvent,
  ZoomableViewer,
} from '@silurus/ooxml-core';
export { autoResize, type AutoResizeOptions } from '@silurus/ooxml-core';
// IX1 — the shared hyperlink target shape surfaced by `XlsxViewerOptions.
// onHyperlinkClick`, plus the default "open in a new tab, sanitised" helper.
export { type HyperlinkTarget, openExternalHyperlink } from '@silurus/ooxml-core';
// Resolve `{type:'shared',si}` cells against a workbook's sharedStrings table
// (ECMA-376 §18.4.8). Exported so headless callers that parse a Worksheet
// directly (for example a bounded Node worksheet session) can concretize cell text.
export { resolveSharedStrings } from './shared-strings.js';
// Application-supplied model sources (LoadOptions.legacyXls or ods): the
// format-generic contract for opening input that is not an OOXML package.
export type {
  ModelSource,
  ModelSourceConfig,
  ModelSourceConfigValue,
  ModelSourceLoad,
  ModelSourceModule,
  ModelSourceModuleDescriptor,
  ModelSourceOpenContext,
  ModelSourceResourcePolicy,
  ModelSourceTarget,
  ModelSourceWorksheetLimits,
  OpenedModelSource,
} from '@silurus/ooxml-core';
// #1974 — failed package parts and the placeholder text option.
export type { ErrorPlaceholderOption, ErrorPlaceholderText } from '@silurus/ooxml-core';
export type { XlsxPartFailure, XlsxSheetPartFailure, XlsxWorkbookPartFailure } from './part-failures';
// Typed load-time error surfaced by XlsxWorkbook.load (e.g. a password-protected
// or legacy-binary .xls file). Re-exported so `@silurus/ooxml/xlsx` consumers can
// narrow on `err.code`.
export {
  OoxmlError,
  OoxmlDecodedImageLimitError,
  OoxmlResourceLimitError,
  TiffDecodeError,
  isOoxmlDecodedImageLimitError,
  isTiffDecodeError,
  type OoxmlDecodedImageLimitMetric,
  type DecodedImageBudgetStrategy,
  type ImageResourceOptions,
  type OoxmlErrorCode,
  type OoxmlErrorStage,
  type OoxmlFormat,
  type OoxmlResourceLimit,
  type OoxmlResourceLimitErrorDetails,
  type OoxmlUnsupportedContentDetails,
  type OoxmlFontSourceQuota,
  type OoxmlFontSourceViolation,
  type OoxmlResourceLimits,
  type XlsxWorksheetLimits,
  type CjkFallback,
  type OoxmlResourceMetric,
  type OoxmlResourceMetrics,
  type OoxmlResourceMetricsCheckpoint,
  type OoxmlResourceName,
  type OoxmlResourcePolicySnapshot,
  type OoxmlResourceUsageSnapshot,
  type OoxmlResourceViolation,
} from '@silurus/ooxml-core';
export type {
  Workbook,
  SheetMeta,
  SheetVisibility,
  Worksheet,
  WorksheetCellRange,
  // Outline (row/column grouping) display flags, reachable via Worksheet.outlinePr.
  OutlinePr,
  // How the sheet is printed, reachable via Worksheet.printSettings.
  PrintSettings,
  PageSetup,
  PageMargins,
  PrintOptions,
  PageBreak,
  HeaderFooter,
  Row,
  Cell,
  CellValue,
  Styles,
  CellFont,
  CellFill,
  Border,
  BorderEdge,
  CellXf,
  NumFmt,
  MergeCell,
  ParsedWorkbook,
  ViewportRange,
  XlsxTextRunInfo,
  XlsxRenderViewportOptions,
  // Rich-text run sub-types (reachable via Cell rich-text values).
  Run,
  RunFont,
  SharedString,
  // Phonetic hints / furigana (ECMA-376 §18.4.6 / §18.4.3), reachable via
  // Cell text values and SharedString.
  PhoneticRun,
  PhoneticProperties,
  PhoneticType,
  PhoneticAlignment,
  // Differential / gradient style sub-types (reachable via Styles).
  Dxf,
  DxfFontToggles,
  GradientFillSpec,
  // Conditional formatting (reachable via Worksheet.conditionalFormats).
  ConditionalFormat,
  CfRule,
  CfValue,
  CfStop,
  CfIcon,
  // Workbook-level metadata.
  DefinedName,
  Hyperlink,
  // Cell comments / notes (reachable via Worksheet.comments).
  XlsxComment,
  XlsxCommentReply,
  // Data validation rules (reachable via Worksheet.dataValidations).
  DataValidation,
  // Excel tables (reachable via Worksheet.tables).
  TableInfo,
  TableColumnInfo,
  // Slicers.
  SlicerAnchor,
  SlicerItem,
  SlicerStyle,
  SlicerElementStyle,
  // Metadata-only pivot facts (reachable via Worksheet.pivotTables).
  PivotTableMetadata,
  PivotTableStyle,
  PivotTableStyleElement,
  PivotAxisItem,
  PivotLocation,
  PivotPageField,
  PivotDataField,
  PivotCacheSource,
  PivotMetadataStatus,
  PivotPartialReason,
  PivotDiagnostic,
  // Sparklines (reachable via Worksheet sparkline groups).
  SparklineGroup,
  Sparkline,
  // Drawings / shapes (reachable via Worksheet drawings).
  DrawingAnchorTag,
  ImageAnchor,
  Duotone,
  BlipEffect,
  ChartAnchor,
  ShapeAnchor,
  ShapeInfo,
  ShapeFill,
  ShapeHatchFill,
  ShapeImageFill,
  ShapeImageSize,
  ShapeGeom,
  ShapeText,
  ShapeParagraph,
  ShapeTextRun,
  PathInfo,
  PathCmd,
  ArrowEnd,
  GradientFill,
  GradientStop,
  PatternFill,
  SolidFill,
  // Canonical chart model (shared with core / pptx). `ChartAnchor.chart` is a
  // `ChartModel`.
  ChartModel,
  ChartSeries,
  ChartSeriesDataLabels,
  ChartDataLabelOverride,
  ChartDataTable,
  ChartDataPointOverride,
  ChartErrBars,
  ChartManualLayout,
  LegendManualLayout,
} from './types.js';

// The list marker of ShapeParagraph.bullet: without the picture bullet that
// the `Bullet` of the PPTX model adds.
export type { Bullet } from '@silurus/ooxml-core';
export type { BlendMode, BlipEffectContainer, BlipEffectFill, BlipEffectImageFill } from '@silurus/ooxml-core';
// Font sources for `LoadOptions.fonts` (structured-clone-safe descriptors).
export {
  fontCssApi,
  fontCss,
  fontFiles,
  fontResolver,
  googleFonts,
  GOOGLE_FONTS_SUBSTITUTIONS as googleFontsSubstitutions,
  OFFICE_FONT_SUBSTITUTIONS as officeFontSubstitutions,
  type FontCssApiOptions,
  type FontCssOptions,
  type FontDemand,
  type FontFaceDeclaration,
  type FontFilesOptions,
  type FontResolverContext,
  type FontResolver,
  type FontResolverOptions,
  type FontSource,
  type FontSourceCredentials,
  type FontSubstitution,
  type GoogleFontsOptions,
} from '@silurus/ooxml-core/internal/font-sources';
export type { FontSubstituteScript } from '@silurus/ooxml-core';
