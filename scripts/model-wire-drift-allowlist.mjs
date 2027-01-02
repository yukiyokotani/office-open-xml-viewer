// Known differences between the Rust model wire format and the hand-written
// TS model types, checked by scripts/check-model-wire-drift.mjs.
//
// Keys are exactly what `node scripts/check-model-wire-drift.mjs --list`
// prints: `<owner>.<field>: <category>[ <payload>]`. The owner is the Rust
// type (`<Type><tag=value>` for a tagged-union variant, `Rust(ts TsName)` when
// the TS type has a different name); the payload pins concrete values, so an
// allowlisted difference cannot silently grow. Matching is exact. Every entry
// must still match: once a difference is fixed the checker reports the entry
// as stale and it must be deleted.
//
// Categories:
//   missing-in-ts          Rust emits the field; the TS type does not declare it.
//   ts-only                The TS type declares a field Rust never emits.
//   rust-optional          Rust may omit the field; the TS type requires it.
//   rust-null              Rust emits `null`; the TS type does not allow null.
//   literal-missing-in-ts  Rust emits literal values the TS type does not accept.
//   literal-never-emitted  TS accepts literal values Rust never emits.
//   ts-narrower-literal    Rust emits any string/number/boolean; TS narrows it.
//   ts-null / ts-optional  Harmless TS widenings (listed per owner in
//                          MODEL_WIRE_TS_WIDENING_ALLOWLIST below).
//   ts-undefined           TS accepts `undefined` as a value (not absence).
//   ts-wider-primitive     Rust emits a closed literal set; TS accepts any
//                          string/number/boolean.
//   ts-closed-keys         Rust emits a map; TS names a closed key set.
//   ts-wider-length        A TS tuple accepts lengths Rust never emits.
//   ts-narrower-pattern    Rust emits any string; TS narrows it to a template
//                          literal or string-mapping type.
//   variant-missing-in-ts  A union alternative Rust emits is absent in TS.
//   variant-never-emitted  A TS union alternative Rust never emits.
//   rust-untyped/ts-untyped  One side is unconstrained (any), so unchecked.
//   type-mismatch          Incompatible shapes.
//
// Entries marked DRIFT are genuine inaccuracies reported for follow-up; the
// rest are intentional. Differences in the shared ooxml-common types (charts,
// math, effects) that every format reaches are listed once in COMMON.

/** Shared ooxml-common types reached from every format root. */
const COMMON = {
  // ---- Intentional: internal parser→layout channels -------------------------
  // `__`-prefixed fields are private acquisition facts that the layout layer
  // reads through internal wire types (packages/docx/src/layout/*-input.ts,
  // page-object-wire.ts, parser-model.ts, core math); they are deliberately
  // not part of the public model types. Each one is listed, so a new channel
  // needs a reviewed entry.
  'ChartModel.__catAxisFormatLocales: missing-in-ts': 'internal ODF separator metadata',
  'ChartModel.__valAxisFormatLocales: missing-in-ts': 'internal ODF separator metadata',
  'ChartSeriesDataLabels.__categoryFirst: missing-in-ts': 'internal ODF order of label parts',
  'ChartSeriesDataLabels.__formatLocales: missing-in-ts': 'internal ODF separator metadata',
  'ChartSeriesDataLabels.__percentFormatLocales: missing-in-ts': 'internal ODF separator metadata',
  'ChartSeriesDataLabels.__widthShare: missing-in-ts': 'internal ODF width of label text',
  'SecondaryValueAxis.__formatLocales: missing-in-ts': 'internal ODF separator metadata',
  'MathNode<kind=array>.__format: missing-in-ts': 'internal channel',
  'MathNode<kind=box>.__break: missing-in-ts': 'internal channel',
  'MathNode<kind=box>.__operator: missing-in-ts': 'internal channel',
  'MathNode<kind=delimiter>.__fixed: missing-in-ts': 'internal channel',
  'MathNode<kind=delimiter>.__sep: missing-in-ts': 'internal channel',
  'MathNode<kind=fraction>.__level: missing-in-ts': 'internal channel',
  'MathNode<kind=fraction>.__skewed: missing-in-ts': 'internal channel',
  'MathNode<kind=group>.__color: missing-in-ts': 'internal channel',
  'MathNode<kind=group>.__size: missing-in-ts': 'internal channel',
  'MathNode<kind=group>.__spacing: missing-in-ts': 'internal channel',
  'MathNode<kind=run>.__break: missing-in-ts': 'internal channel',
  'MathNode<kind=run>.__color: missing-in-ts': 'internal channel',
  'MathNode<kind=run>.__nor: missing-in-ts': 'internal channel',
  'MathNode<kind=run>.__script: missing-in-ts': 'internal channel',
  'MathNode<kind=run>.__size: missing-in-ts': 'internal channel',
  'MathNode<kind=run>.__spacing: missing-in-ts': 'internal channel',

  // ---- Intentional: shared TS interfaces ------------------------------------
  // One TS interface serves several Rust shapes (MathScript for sub and sup;
  // BlipEffectImageFill for every image effect fill).
  'EffectFill<fillType=image>.alpha: ts-only': 'shared TS interface',
  'EffectFill<fillType=image>.duotone: ts-only': 'shared TS interface',
  'ChartStyleFill<fillType=image>.dpi: ts-only': 'shared TS interface',
  'MathNode<kind=sub>.sup: ts-only': 'shared TS interface',
  'MathNode<kind=sup>.sub: ts-only': 'shared TS interface',

  // ---- Intentional: chart fields derived on the TS side ---------------------
  // Filled by packages/core/src/chart (label-box style merge, effective-style)
  // or by the chart host after parsing.
  'ChartLabelBox.effectFallbackIndex: ts-only': 'derived by core chart code',
  'ChartLabelBox.effectFallbackStyle: ts-only': 'derived by core chart code',
  'ChartLabelBox.effectStyleIndex: ts-only': 'derived by core chart code',
  'ChartModel.fontSubstitutions: ts-only': 'derived by core chart code',
  'ChartModel.linkedChartStyleRoles: ts-only': 'derived by core chart code',
  'ChartModel.regionalFormat: ts-only': 'attached by the chart host to the render-time view',
  'ChartModel.varyingPointChartStyleRoles: ts-only': 'derived by core chart code',
  'ChartModel.varyingPointChartStyleRolesByGroup: ts-only': 'derived by core chart code',

  // ---- Intentional: shared core Fill union ----------------------------------
  // These TS fields use the shared core `Fill` union, which also accepts
  // variants the Rust field type does not have (ChartStyleFill has no `none`;
  // the XLSX shape stroke paint is never solid, which uses the color field).
  'ChartDataPointOverride.markerFillPaint<fillType=none>: variant-never-emitted': 'shared core Fill union',
  'ChartExElementStyle.fillPaints[]<fillType=none>: variant-never-emitted': 'shared core Fill union',
  'ChartLabelBox.fillPaint<fillType=none>: variant-never-emitted': 'shared core Fill union',
  'ChartModel.chartFill<fillType=none>: variant-never-emitted': 'shared core Fill union',
  'ChartModel.legendFill<fillType=none>: variant-never-emitted': 'shared core Fill union',
  'ChartModel.plotAreaFill<fillType=none>: variant-never-emitted': 'shared core Fill union',
  'ChartSeries.markerFillPaint<fillType=none>: variant-never-emitted': 'shared core Fill union',
  'ChartStockBarPaint.fill<fillType=none>: variant-never-emitted': 'shared core Fill union',

  // ---- Intentional: DrawingML line paints -----------------------------------
  // A DrawingML line (`a:ln`, ECMA-376 §20.1.2.2.24) cannot hold a blipFill, so
  // the TS line-paint types exclude the image variant of ChartStyleFill. The
  // PPTX Stroke.fill carries only gradient/pattern line paint (solid uses
  // `color`, noFill drops the stroke; pptx parser fill.rs).
  'ChartDecorationLineStyle.fill<fillType=image>: variant-missing-in-ts': 'a:ln has no blipFill',
  'ChartExElementStyle.linePaints[]<fillType=image>: variant-missing-in-ts': 'a:ln has no blipFill',
  'ChartLabelBox.borderFill<fillType=image>: variant-missing-in-ts': 'a:ln has no blipFill',
  'ChartModel.chartBorderLineFill<fillType=image>: variant-missing-in-ts': 'a:ln has no blipFill',
  'ChartModel.legendLineFill<fillType=image>: variant-missing-in-ts': 'a:ln has no blipFill',
  'ChartModel.plotAreaLineFill<fillType=image>: variant-missing-in-ts': 'a:ln has no blipFill',

  // ---- Intentional: chart style role tables ---------------------------------
  // Rust keys these maps by role name (String); TS names the closed set of
  // MS-ODRAWXML §2.8.3.1 CT_ChartStyle roles the parser fills in. The payload
  // pins the role list.
  'ChartModel.chartStyleRoles: ts-closed-keys ["axisTitle","categoryAxis","chartArea","dataLabel","dataLabelCallout","dataPoint","dataPoint3D","dataPointLine","dataPointMarker","dataPointWireframe","dataTable","downBar","dropLine","errorBar","floor","gridlineMajor","gridlineMinor","hiLoLine","leaderLine","legend","plotArea","plotArea3D","seriesAxis","seriesLine","title","trendline","trendlineLabel","upBar","valueAxis","wall"]': 'chart style role names',
  'ChartModel.classicChartStyleRoles: ts-closed-keys ["axisTitle","categoryAxis","chartArea","dataLabel","dataLabelCallout","dataPoint","dataPoint3D","dataPointLine","dataPointMarker","dataPointWireframe","dataTable","downBar","dropLine","errorBar","floor","gridlineMajor","gridlineMinor","hiLoLine","leaderLine","legend","plotArea","plotArea3D","seriesAxis","seriesLine","title","trendline","trendlineLabel","upBar","valueAxis","wall"]': 'chart style role names',
  'ChartModel.classicVaryingPointChartStyleRoles: ts-closed-keys ["axisTitle","categoryAxis","chartArea","dataLabel","dataLabelCallout","dataPoint","dataPoint3D","dataPointLine","dataPointMarker","dataPointWireframe","dataTable","downBar","dropLine","errorBar","floor","gridlineMajor","gridlineMinor","hiLoLine","leaderLine","legend","plotArea","plotArea3D","seriesAxis","seriesLine","title","trendline","trendlineLabel","upBar","valueAxis","wall"]': 'chart style role names',
  'ChartModel.classicVaryingPointChartStyleRolesByGroup[]: ts-closed-keys ["axisTitle","categoryAxis","chartArea","dataLabel","dataLabelCallout","dataPoint","dataPoint3D","dataPointLine","dataPointMarker","dataPointWireframe","dataTable","downBar","dropLine","errorBar","floor","gridlineMajor","gridlineMinor","hiLoLine","leaderLine","legend","plotArea","plotArea3D","seriesAxis","seriesLine","title","trendline","trendlineLabel","upBar","valueAxis","wall"]': 'chart style role names',

  // ---- Intentional: vocabularies narrowed in TS -----------------------------
  // The Rust field is a `String` (or number) holding a value from a closed
  // OOXML simple type (ST_*), which the parser copies or normalizes; TS names
  // that vocabulary. The payload pins the TS literals, so changing them must
  // update this entry. Making the Rust field an enum would turn these into
  // checked comparisons.
  'BlipEffect<type=blend>.blend: ts-narrower-literal ["darken","lighten","mult","over","screen"]': 'OOXML closed vocabulary',
  'BlipEffect<type=fillOverlay>.blend: ts-narrower-literal ["darken","lighten","mult","over","screen"]': 'OOXML closed vocabulary',
  'BlipReflection.algn: ts-narrower-literal ["b","bl","br","ctr","l","r","t","tl","tr"]': 'OOXML closed vocabulary',
  'ChartModel.bubbleSizeRepresents: ts-narrower-literal ["area","w"]': 'OOXML closed vocabulary',
  'ChartModel.catAxisTitleVerticalMode: ts-narrower-literal ["eaVert","horz","mongolianVert","vert","vert270","wordArtVert","wordArtVertRtl"]': 'OOXML closed vocabulary',
  'ChartModel.legendPos: ts-narrower-literal ["b","l","r","t","tr"]': 'OOXML closed vocabulary',
  'ChartModel.valAxisTitleVerticalMode: ts-narrower-literal ["eaVert","horz","mongolianVert","vert","vert270","wordArtVert","wordArtVertRtl"]': 'OOXML closed vocabulary',
  'ChartOfPie.splitType: ts-narrower-literal ["auto","cust","percent","pos","val"]': 'OOXML closed vocabulary',
  'ChartOfPie.type: ts-narrower-literal ["bar","pie"]': 'OOXML closed vocabulary',
  'ChartPatternFill(ts PatternFill).fillType: ts-narrower-literal ["pattern"]': 'OOXML closed vocabulary',
  'ChartPlotGroup.bubbleSizeRepresents: ts-narrower-literal ["area","w"]': 'OOXML closed vocabulary',
  'ChartPlotGroup.categoryAxis: ts-narrower-literal ["none","primary","secondary","unresolved"]': 'OOXML closed vocabulary',
  'ChartPlotGroup.kind: ts-narrower-literal ["area","area3D","bar","bar3D","bubble","doughnut","line","line3D","ofPie","pie","pie3D","radar","scatter","stock","surface","surface3D"]': 'OOXML closed vocabulary',
  'ChartPlotGroup.seriesAxis: ts-narrower-literal ["none","primary","secondary","unresolved"]': 'OOXML closed vocabulary',
  'ChartPlotGroup.valueAxis: ts-narrower-literal ["none","primary","secondary","unresolved"]': 'OOXML closed vocabulary',
  'ChartThreeDSeriesAxis.titleVerticalMode: ts-narrower-literal ["eaVert","horz","mongolianVert","vert","vert270","wordArtVert","wordArtVertRtl"]': 'OOXML closed vocabulary',
  'ChartexHistogramBinning.intervalClosed: ts-narrower-literal ["l","r"]': 'OOXML closed vocabulary',
  'ChartexRegionMap.regionLabelLayout: ts-narrower-literal ["bestFitOnly","none","showAll"]': 'OOXML closed vocabulary',
  'ChartexRegionMapColors.stopCount: ts-narrower-literal [2,3]': 'OOXML closed vocabulary',
  'EffectContainer(ts BlipEffectContainer).kind: ts-narrower-literal ["sib","tree"]': 'OOXML closed vocabulary',
  'MathNode<kind=array>.align: ts-narrower-literal ["center","eq","left"]': 'OOXML closed vocabulary',
  'MathNode<kind=bar>.pos: ts-narrower-literal ["bot","top"]': 'OOXML closed vocabulary',
  'MathNode<kind=groupChr>.pos: ts-narrower-literal ["bot","top"]': 'OOXML closed vocabulary',
  'MathNode<kind=run>.style: ts-narrower-literal ["bold","boldItalic","italic","roman"]': 'OOXML closed vocabulary',
  'SecondaryValueAxis.labelAlignment: ts-narrower-literal ["ctr","l","r"]': 'OOXML closed vocabulary',
  'SecondaryValueAxis.titleVerticalMode: ts-narrower-literal ["eaVert","horz","mongolianVert","vert","vert270","wordArtVert","wordArtVertRtl"]': 'OOXML closed vocabulary',
  'Shadow.algn: ts-narrower-literal ["b","bl","br","ctr","l","r","t","tl","tr"]': 'OOXML closed vocabulary',
};

export const MODEL_WIRE_DRIFT_ALLOWLIST = {
  docx: {
    ...COMMON,
    // ---- Intentional: internal parser→layout channels -----------------------
    // `__`-prefixed fields are private acquisition facts that the layout layer
    // reads through internal wire types (packages/docx/src/layout/*-input.ts,
    // page-object-wire.ts, parser-model.ts, core math); they are deliberately
    // not part of the public model types. Each one is listed, so a new channel
    // needs a reviewed entry.
    'AnchorHostMetrics<type=anchorHost>.__anchorOccurrenceId: missing-in-ts': 'internal channel',
    'AnchorHostMetrics<type=anchorHost>.__listLabel: missing-in-ts': 'internal channel',
    'BodyElement<type=columnBreak>.__leadingLine: missing-in-ts': 'internal channel',
    'BodyElement<type=pageBreak>.__breakLine: missing-in-ts': 'internal channel',
    'BodyElement<type=pageBreak>.__breakLineSplitMark: missing-in-ts': 'internal channel',
    'BodyElement<type=pageBreak>.__pageBreakBefore: missing-in-ts': 'internal channel',
    'BodyElement<type=sectionBreak>.__breakLine: missing-in-ts': 'internal channel',
    'BodyElement<type=sectionBreak>.__sectionPlacement: missing-in-ts': 'internal channel',
    'ChartRun<type=chart>.__anchorAcquisition: missing-in-ts': 'internal channel',
    'ChartRun<type=chart>.__inlinePosition: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__bookmarksBefore: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__complexFieldBoundaries: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__headingParts: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__indentsFromFloats: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__measuredText: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__breakLineSpaces: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__justifiedCompression: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__lineExtraAbove: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__noHangingIndentTab: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__paragraphTypographyAcquisition: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__runRevisions: missing-in-ts': 'internal channel',
    'DocParagraph<type=paragraph>.__topLinePunctSourceExcluded: missing-in-ts': 'internal channel',
    'DocTable<type=table>.__tableLayout: missing-in-ts': 'internal channel',
    'DocTableCell.__tableCellLayout: missing-in-ts': 'internal channel',
    'DocTableRow.__cutsInPlace: missing-in-ts': 'internal channel',
    'DocTableRow.__tableRowLayout: missing-in-ts': 'internal channel',
    'Document(ts DocxDocumentModel).__documentTypographySettings: missing-in-ts': 'internal channel',
    'Document(ts DocxDocumentModel).__noteLayoutSettings: missing-in-ts': 'internal channel',
    'Document(ts DocxDocumentModel).__pageBackground: missing-in-ts': 'internal channel',
    'Document(ts DocxDocumentModel).__styleReferences: missing-in-ts': 'internal channel',
    'NumberingInfo.__referenceNumbers: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__characterStyleId: missing-in-ts': 'internal channel',
    'Document(ts DocxDocumentModel).__pageLayoutSettings: missing-in-ts': 'internal channel',
    'Document(ts DocxDocumentModel).__pageObjects: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__eastAsianDefaultFont: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__footnoteColumnBands: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__libreOfficeLineBoxes: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__libreOfficeMsWordGridMetrics: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__libreOfficeNoExternalLeading: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__noLeading: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__pageTablesPassMargin: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__plainFontLineBoxes: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__physicalSectionParity: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__plainTableRowPagination: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__wholeHeaderFooterStories: missing-in-ts': 'internal channel',
    'DocumentSettings(ts DocSettings).__wpJustification: missing-in-ts': 'internal channel',
    'FieldRun<type=field>.__fieldLock: missing-in-ts': 'internal channel',
    'FieldRun<type=field>.__typographyAcquisition: missing-in-ts': 'internal channel',
    'FramePr.__anchorLock: missing-in-ts': 'internal channel',
    'FramePr.__wAutomatic: missing-in-ts': 'internal channel',
    'ImageRun(ts Pick).__anchorAcquisition: missing-in-ts': 'internal channel',
    'ImageRun(ts Pick).__geometry: missing-in-ts': 'internal channel',
    'ImageRun(ts Pick).__inlineObjectFontFacts: missing-in-ts': 'internal channel',
    'ImageRun(ts Pick).__inlineObjectOrigin: missing-in-ts': 'internal channel',
    'ImageRun(ts Pick).__inlinePosition: missing-in-ts': 'internal channel',
    'ImageRun(ts Pick).__listLabel: missing-in-ts': 'internal channel',
    'ImageRun(ts Pick).__outline: missing-in-ts': 'internal channel',
    'ImageRun<type=image>.__anchorAcquisition: missing-in-ts': 'internal channel',
    'ImageRun<type=image>.__geometry: missing-in-ts': 'internal channel',
    'ImageRun<type=image>.__inlineObjectFontFacts: missing-in-ts': 'internal channel',
    'ImageRun<type=image>.__inlineObjectOrigin: missing-in-ts': 'internal channel',
    'ImageRun<type=image>.__inlinePosition: missing-in-ts': 'internal channel',
    'ImageRun<type=image>.__listLabel: missing-in-ts': 'internal channel',
    'ImageRun<type=image>.__outline: missing-in-ts': 'internal channel',
    'SectionProps.__sectionPlacement: missing-in-ts': 'internal channel',
    'ShapeRun<type=shape>.__anchorAcquisition: missing-in-ts': 'internal channel',
    'ShapeRun<type=shape>.__inlineObjectFontFacts: missing-in-ts': 'internal channel',
    'ShapeRun<type=shape>.__inlineObjectOrigin: missing-in-ts': 'internal channel',
    'ShapeRun<type=shape>.__inlineGroupRotation: missing-in-ts': 'internal channel',
    'ShapeRun<type=shape>.__inlinePosition: missing-in-ts': 'internal channel',
    'ShapeRun<type=shape>.__vmlHorizontalRule: missing-in-ts': 'internal channel (parser-model.ts projects it to ParagraphShapeRun.horizontalRule)',
    'TextRun<type=text>.__fieldValue: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__listLabel: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__noBreakAfter: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__noBreakBefore: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__noteSeparatorMarker: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__rubyBaseContinuation: missing-in-ts': 'internal channel consumed by DOCX parser-model acquisition',
    'TextRun<type=text>.__noBreakHyphenOffsets: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__optionalHyphen: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__spaceAdvancePt: missing-in-ts': 'internal channel',
    'TextRun<type=text>.__symbolCharacter: missing-in-ts': 'internal channel consumed by DOCX parser-model acquisition',
    'TextRun<type=text>.__typographyAcquisition: missing-in-ts': 'internal channel',

    // ---- Intentional: facts read through internal (non-public) wire types ---
    // The public model types omit these; parser-model.ts and the layout types read
    // them (typography acquisition, VML drawing plan, VML text path, textbox).
    'DocParagraph<type=paragraph>.paragraphMarkFontFacts: missing-in-ts': 'read by parser-model.ts',
    'Document(ts DocxDocumentModel).diagnostics: missing-in-ts': 'parser diagnostics read by parser-model.ts',
    'Document(ts DocxDocumentModel).fontFamilyCharsets: missing-in-ts': 'read by the layout source store and font services',
    'Document(ts DocxDocumentModel).fontFamilyPanoses: missing-in-ts': 'read by the layout source store and font services',
    'Document(ts DocxDocumentModel).fontFamilyCodePages: missing-in-ts': 'read by the layout source store and font services',
    'Document(ts DocxDocumentModel).fontFamilyAltNames: missing-in-ts': 'read by the layout source store, font services and font plan',
    'FieldRun<type=field>.boldCs: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.cs: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.fontFamilyCs: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.fontFamilyEastAsia: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.fontFamilyHighAnsi: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.fontHint: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.fontSizeCs: missing-in-ts': 'typography acquisition input',
    'DocRun<type=break>.clear: missing-in-ts': 'line-breaker input (BreakRunLayoutFacts, types.ts)',
    'DocRun<type=break>.fontFacts: missing-in-ts': 'line-breaker input (BreakRunLayoutFacts, types.ts)',
    'FieldRun<type=field>.fontSlots: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.italicCs: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.langBidi: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.langEastAsia: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.lang: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.langScriptClass: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.langEastAsiaAutomatic: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.langBidiAutomatic: missing-in-ts': 'typography acquisition input',
    'FieldRun<type=field>.rtl: missing-in-ts': 'typography acquisition input',
    'NumberingInfo.fontFacts: missing-in-ts': 'read by parser-model.ts',
    'ShapeRun<type=shape>.textBoxContent: missing-in-ts': 'textbox acquisition input',
    'ShapeRun<type=shape>.textHorzOverflow: missing-in-ts': 'textbox acquisition input (ShapeTextBodyAcquisitionFacts, layout/types.ts)',
    'ShapeRun<type=shape>.textVertOverflow: missing-in-ts': 'textbox acquisition input (ShapeTextBodyAcquisitionFacts, layout/types.ts)',
    'ShapeRun<type=shape>.vmlConcentricGradient: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlEdgeStrokes: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlGroupTransform: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlInsetPen: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlSkew: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlStrokeFill: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlStrokePattern: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlTextBox: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'ShapeRun<type=shape>.vmlTextRects: missing-in-ts': 'VML drawing plan (layout/types.ts)',
    'TextPath.fitPath: missing-in-ts': 'VML text path acquisition (parser-model.ts)',
    'TextPath.fitShape: missing-in-ts': 'VML text path acquisition (parser-model.ts)',
    'TextPath.fontSizePt: missing-in-ts': 'VML text path acquisition (parser-model.ts)',
    'TextPath.on: missing-in-ts': 'VML text path acquisition (parser-model.ts)',
    'TextPath.textPathOk: missing-in-ts': 'VML text path acquisition (parser-model.ts)',
    'TextPath.trim: missing-in-ts': 'VML text path acquisition (parser-model.ts)',
    'TextPath.xScale: missing-in-ts': 'VML text path acquisition (parser-model.ts)',
    'TextRun<type=text>.fontFamilyHighAnsi: missing-in-ts': 'typography acquisition input',
    'TextRun<type=text>.fontHint: missing-in-ts': 'typography acquisition input',
    'TextRun<type=text>.fontSlots: missing-in-ts': 'typography acquisition input',
    'TextRun<type=text>.langEastAsia: missing-in-ts': 'typography acquisition input',
    'TextRun<type=text>.lang: missing-in-ts': 'typography acquisition input',
    'TextRun<type=text>.langScriptClass: missing-in-ts': 'typography acquisition input',
    'TextRun<type=text>.langEastAsiaAutomatic: missing-in-ts': 'typography acquisition input',
    'TextRun<type=text>.langBidiAutomatic: missing-in-ts': 'typography acquisition input',

    // ---- Intentional: ShapeRun.vmlPicture projection ------------------------
    // `ShapeRun.vmlPicture` is a full Rust ImageRun; TS deliberately types it as
    // `Pick<ImageRun, ...>` with only the picture-fill fields it paints.
    'ImageRun(ts Pick).allowOverlap: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).alpha: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchor: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorXAlign: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorXFromMargin: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorXPt: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorXRelativeFrom: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorYAlign: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorYFromPara: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorYPt: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).anchorYRelativeFrom: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).distBottom: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).distLeft: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).distRight: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).distTop: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).flipH: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).flipV: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).heightPt: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).inlineEffectExtent: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).rotation: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).svgImagePath: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).widthPt: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).wrapMode: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',
    'ImageRun(ts Pick).wrapSide: missing-in-ts': 'vmlPicture Pick<ImageRun> projection',

    // ---- Intentional: parser-private or stripped values ---------------------
    // UnavailableDrawing runs are parser-private (recovered through a sidecar and
    // typed as layout/text.ts UnavailableDrawingAcquisitionRun); Word rendered-page
    // break hints are stripped by the parser before serialization; a visible sheet
    // omits `visibility` (skip_serializing_if = is_visible).
    'DocParagraph<type=paragraph>.runs[]<type=unavailableDrawing>: variant-missing-in-ts': 'parser-private UnavailableDrawing',
    'DocRun<type=break>.breakType: literal-missing-in-ts ["renderedPage"]': 'renderedPage runs are stripped by the parser',

    // ---- Intentional: DocRun revision widening ------------------------------
    // `DocRun = DocRunContent & { revision?: RunRevision }` lets every run kind
    // carry a revision; Rust emits it on text runs only.
    'AnchorHostMetrics<type=anchorHost>.revision: ts-only': 'DocRun intersection',
    'ChartRun<type=chart>.revision: ts-only': 'DocRun intersection',
    'DocRun<type=break>.revision: ts-only': 'DocRun intersection',
    'DocRun<type=math>.revision: ts-only': 'DocRun intersection',
    'DocRun<type=ptab>.revision: ts-only': 'DocRun intersection',
    'FieldRun<type=field>.revision: ts-only': 'DocRun intersection',
    'ImageRun<type=image>.revision: ts-only': 'DocRun intersection',
    'ShapeRun<type=shape>.revision: ts-only': 'DocRun intersection',

    // ---- Intentional: TS input widening -------------------------------------
    // `fitTextId` also accepts numbers for direct model construction and layout
    // tests (types.ts); the parser always emits the XSD integer as a string.
    'TextRun<type=text>.fitTextId: variant-never-emitted (TS number)': 'numeric ids accepted for direct model construction',

    // ---- Intentional: values the parser restricts ---------------------------
    // `PathPaint.stroke` is serialized only when false (skip_serializing_if on
    // true), which TS types as `stroke?: false`. `TextRunData.patternFill` only
    // ever holds a pattern fill (pptx parser text.rs); the full glyph fill choice
    // travels separately.
    'PathPaint.stroke: ts-narrower-literal [false]': 'serialized only when false',

    // ---- Intentional: vocabularies narrowed in TS ---------------------------
    // The Rust field is a `String` (or number) holding a value from a closed
    // OOXML simple type (ST_*), which the parser copies or normalizes; TS names
    // that vocabulary. The payload pins the TS literals, so changing them must
    // update this entry. Making the Rust field an enum would turn these into
    // checked comparisons.
    'BodyElement<type=pageBreak>.parity: ts-narrower-literal ["even","odd"]': 'OOXML closed vocabulary',
    'DocRun<type=ptab>.alignment: ts-narrower-literal ["center","left","right"]': 'OOXML closed vocabulary',
    'DocRun<type=ptab>.leader: ts-narrower-literal ["dot","hyphen","middleDot","none","underscore"]': 'OOXML closed vocabulary',
    'DocRun<type=ptab>.relativeTo: ts-narrower-literal ["indent","margin"]': 'OOXML closed vocabulary',
    'DocTableCell.vAlign: ts-narrower-literal ["bottom","center","top"]': 'OOXML closed vocabulary',
    'EmbeddedFont(ts EmbeddedFontRef).style: ts-narrower-literal ["bold","boldItalic","italic","regular"]': 'OOXML closed vocabulary',
    'FieldRun<type=field>.emphasisMark: ts-narrower-literal ["circle","comma","dot","underDot"]': 'OOXML closed vocabulary',
    'FieldRun<type=field>.vertAlign: ts-narrower-literal ["sub","super"]': 'OOXML closed vocabulary',
    'LineSpacing.rule: ts-narrower-literal ["atLeast","auto","exact"]': 'OOXML closed vocabulary',
    'PathPaint.fill: ts-narrower-literal ["darken","darkenLess","lighten","lightenLess","none"]': 'OOXML closed vocabulary',
    'PathPaint.fillRule: ts-narrower-literal ["evenodd","nonzero"]': 'OOXML closed vocabulary',
    'ShapeRun<type=shape>.strokeAlignment: ts-narrower-literal ["ctr","in"]': 'OOXML closed vocabulary',
    'ShapeRun<type=shape>.strokeCap: ts-narrower-literal ["butt","round","square"]': 'OOXML closed vocabulary',
    'ShapeRun<type=shape>.strokeJoin: ts-narrower-literal ["bevel","miter","round"]': 'OOXML closed vocabulary',
    'TabStop.alignment: ts-narrower-literal ["bar","center","clear","decimal","end","left","num","right","start"]': 'OOXML closed vocabulary',
    'TabStop.leader: ts-narrower-literal ["dot","heavy","hyphen","middleDot","none","underscore"]': 'OOXML closed vocabulary',
    'TextRun<type=text>.emphasisMark: ts-narrower-literal ["circle","comma","dot","underDot"]': 'OOXML closed vocabulary',
    'TextRun<type=text>.vertAlign: ts-narrower-literal ["sub","super"]': 'OOXML closed vocabulary',
    'VmlShadow.kind: ts-narrower-literal ["double","emboss","perspective","single"]': 'OOXML closed vocabulary',
  },
  xlsx: {
    ...COMMON,
    'ShapeTextRun<type=math>.__continues: missing-in-ts': 'internal channel',
    'ShapeTextRun<type=math>.__jc: missing-in-ts': 'internal channel',
    'PathInfo.__evenOdd: missing-in-ts': 'internal ODF fill rule',
    'NumFmt.__sectionLocales: missing-in-ts': 'internal ODF separator metadata',
    'Worksheet.__defaultFontScheme: missing-in-ts': 'internal channel',
    'ImageAnchor.__turnedBox: missing-in-ts': 'internal channel',
    'ShapeAnchor.__turnedBox: missing-in-ts': 'internal channel',
    'HeaderFooter.__picturesPart: missing-in-ts': 'internal channel',
    'HeaderFooter.__themeColors: missing-in-ts': 'internal channel',
    // showValue="0"; read by conditional-format.ts through its own type.
    'CfRule<type=dataBar>.hideValue: missing-in-ts': 'internal channel',
    'CfRule<type=iconSet>.hideValue: missing-in-ts': 'internal channel',
    // minLength and maxLength; read there in the same way.
    'CfRule<type=dataBar>.lengths: missing-in-ts': 'internal channel',
    // The axis of an x14 data bar; read there in the same way.
    'CfRule<type=dataBar>.axis: missing-in-ts': 'internal channel',
    // What conditional-formatting formulas need beside the public model; read by
    // conditional-format.ts and formula.ts through their own types.
    'CfRule<type=cellIs>.dxf: missing-in-ts': 'internal channel',
    'CfRule<type=expression>.dxf: missing-in-ts': 'internal channel',
    'TableInfo.name: missing-in-ts': 'internal channel',
    'TableColumnInfo.name: missing-in-ts': 'internal channel',
    'Worksheet.activeFilters: missing-in-ts': 'internal channel',
    'Worksheet.formulaSheets: missing-in-ts': 'internal channel',
    // ---- Intentional: parser-private or stripped values ---------------------
    // UnavailableDrawing runs are parser-private (recovered through a sidecar and
    // typed as layout/text.ts UnavailableDrawingAcquisitionRun); Word rendered-page
    // break hints are stripped by the parser before serialization; a visible sheet
    // omits `visibility` (skip_serializing_if = is_visible).
    'SheetMeta.visibility: literal-missing-in-ts ["visible"]': 'Visible is never serialized',

    // ---- Intentional: shared core Fill union --------------------------------
    // These TS fields use the shared core `Fill` union, which also accepts
    // variants the Rust field type does not have (ChartStyleFill has no `none`;
    // the XLSX shape stroke paint is never solid, which uses the color field).
    'ShapeInfo.strokeFill<fillType=solid>: variant-never-emitted': 'shared core Fill union',

    // ---- Intentional: vocabularies narrowed in TS ---------------------------
    // The Rust field is a `String` (or number) holding a value from a closed
    // OOXML simple type (ST_*), which the parser copies or normalizes; TS names
    // that vocabulary. The payload pins the TS literals, so changing them must
    // update this entry. Making the Rust field an enum would turn these into
    // checked comparisons.
    'Font(ts CellFont).scheme: ts-narrower-literal ["major","minor"]': 'OOXML closed vocabulary',
    'Font(ts CellFont).vertAlign: ts-narrower-literal ["subscript","superscript"]': 'OOXML closed vocabulary',
    'PhoneticProperties.alignment: ts-narrower-literal ["center","distributed","left","noControl"]': 'OOXML closed vocabulary',
    'PhoneticProperties.type: ts-narrower-literal ["Hiragana","fullwidthKatakana","halfwidthKatakana","noConversion"]': 'OOXML closed vocabulary',
    'PathInfo.fill: ts-narrower-literal ["darken","darkenLess","lighten","lightenLess","none"]': 'OOXML closed vocabulary',
    'PathInfo.stroke: ts-narrower-literal [false]': 'OOXML closed vocabulary',
    'RunFont.vertAlign: ts-narrower-literal ["subscript","superscript"]': 'OOXML closed vocabulary',
    'ShapeInfo.strokeAlignment: ts-narrower-literal ["ctr","in"]': 'OOXML closed vocabulary',
    'ShapeInfo.strokeLineCap: ts-narrower-literal ["butt","round","square"]': 'OOXML closed vocabulary',
    'ShapeInfo.strokeLineJoin: ts-narrower-literal ["bevel","miter","round"]': 'OOXML closed vocabulary',
    'ShapeParagraph.bullet<type=blip>: variant-missing-in-ts': 'the parser keeps char and autoNum markers only',
    'ShapeText.horzOverflow: ts-narrower-literal ["clip","overflow"]': 'OOXML closed vocabulary',
    'ShapeText.vertOverflow: ts-narrower-literal ["clip","ellipsis","overflow"]': 'OOXML closed vocabulary',
  },
  pptx: {
    ...COMMON,
    'TextRun<type=math>.__continues: missing-in-ts': 'internal channel',
    'TextRun<type=math>.__jc: missing-in-ts': 'internal channel',
    // ---- Intentional: DrawingML line paints ---------------------------------
    // A DrawingML line (`a:ln`, ECMA-376 §20.1.2.2.24) cannot hold a blipFill, so
    // the TS line-paint types exclude the image variant of ChartStyleFill. The
    // PPTX Stroke.fill carries only gradient/pattern line paint (solid uses
    // `color`, noFill drops the stroke; pptx parser fill.rs).
    'Stroke.fill<fillType=image>: variant-missing-in-ts': 'pptx parser stores only gradient/pattern line paint',
    'Stroke.fill<fillType=none>: variant-missing-in-ts': 'pptx parser stores only gradient/pattern line paint',

    // ---- Intentional: values the parser restricts ---------------------------
    // `PathPaint.stroke` is serialized only when false (skip_serializing_if on
    // true), which TS types as `stroke?: false`. `TextRunData.patternFill` only
    // ever holds a pattern fill (pptx parser text.rs); the full glyph fill choice
    // travels separately.
    'TextRunData(ts Omit).patternFill<fillType=gradient>: variant-missing-in-ts': 'parser stores only pattern fills here',
    'TextRunData(ts Omit).patternFill<fillType=image>: variant-missing-in-ts': 'parser stores only pattern fills here',
    'TextRunData(ts Omit).patternFill<fillType=none>: variant-missing-in-ts': 'parser stores only pattern fills here',
    'TextRunData(ts Omit).patternFill<fillType=solid>: variant-missing-in-ts': 'parser stores only pattern fills here',
    'TextRunData<type=text>.patternFill<fillType=gradient>: variant-missing-in-ts': 'parser stores only pattern fills here',
    'TextRunData<type=text>.patternFill<fillType=image>: variant-missing-in-ts': 'parser stores only pattern fills here',
    'TextRunData<type=text>.patternFill<fillType=none>: variant-missing-in-ts': 'parser stores only pattern fills here',
    'TextRunData<type=text>.patternFill<fillType=solid>: variant-missing-in-ts': 'parser stores only pattern fills here',

    // ---- Intentional: PPTX picture bullets ----------------------------------
    // The PPTX `Paragraph` extends the core paragraph, and a TS interface cannot
    // widen the inherited core `bullet` union; readers narrow with `asBullet`
    // (packages/pptx/src/types.ts documents this).
    'Paragraph.bullet<type=blip>: variant-missing-in-ts': 'read through asBullet',

    // ---- Intentional: vocabularies narrowed in TS ---------------------------
    // The Rust field is a `String` (or number) holding a value from a closed
    // OOXML simple type (ST_*), which the parser copies or normalizes; TS names
    // that vocabulary. The payload pins the TS literals, so changing them must
    // update this entry. Making the Rust field an enum would turn these into
    // checked comparisons.
    'MediaElement<type=media>.mediaKind: ts-narrower-literal ["audio","video"]': 'OOXML closed vocabulary',
    'Paragraph.fontAlgn: ts-narrower-literal ["b","ctr","t"]': 'OOXML closed vocabulary',
    'PathPaint.fillRule: ts-narrower-literal ["evenodd","nonzero"]': 'OOXML closed vocabulary',
    'PptxComment.status: ts-narrower-literal ["active","closed","resolved"]': 'OOXML closed vocabulary',
    'PptxCommentReply(ts Readonly).status: ts-narrower-literal ["active","closed","resolved"]': 'OOXML closed vocabulary',
    'Stroke.alignment: ts-narrower-literal ["ctr","in"]': 'OOXML closed vocabulary',
    'Stroke.lineCap: ts-narrower-literal ["butt","round","square"]': 'OOXML closed vocabulary',
    'Stroke.lineJoin: ts-narrower-literal ["bevel","miter","round"]': 'OOXML closed vocabulary',
    'TableCell.horzOverflow: ts-narrower-literal ["clip","overflow"]': 'OOXML closed vocabulary',
    'TextRunData(ts Omit).caps: ts-narrower-literal ["all","none","small"]': 'OOXML closed vocabulary',
    'TextRunData<type=text>.caps: ts-narrower-literal ["all","none","small"]': 'OOXML closed vocabulary',
  },
};

// Harmless TS widenings, listed per Rust owner type so that a new or removed
// case still changes this file:
//   ts-null      TS also accepts `null` where Rust never emits null (Rust omits
//                the field instead). The TS model types, notably the core
//                chart types shared by every format, declare optional fields
//                as `?: T | null` by convention.
//   ts-optional  TS marks optional a field Rust always emits (readers already
//                handle its absence).
export const MODEL_WIRE_TS_WIDENING_ALLOWLIST = {
  docx: {
    'ts-null': {
      'AnchorHostMetrics<type=anchorHost>': ['fontFamily', 'fontFamilyEastAsia'],
      'BodyElement<type=sectionBreak>': ['columns', 'pageNumType', 'textDirection'],
      'ChartAreaGroupDecorations': ['dropLines'],
      'ChartAxisNumberFormat': ['sourceLinked'],
      'ChartBarGroupDecorations': ['seriesLines'],
      'ChartClassicSurfaceBandStyles': ['byBandCount', 'byBandCount[]', 'fixed'],
      'ChartDataPointOverride': [
        'bubble3D', 'chartexStyle', 'markerFillPaint', 'markerFillPaintAuthored',
        'markerLinePaintAuthored', 'markerStyle',
      ],
      'ChartDataTable': [
        'fill', 'fillColor', 'fillHidden', 'fillPaintAuthored', 'fontBold', 'fontColor', 'fontFace',
        'fontHidden', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'lineColor', 'lineDash',
        'lineHidden', 'linePaintAuthored', 'lineWidthEmu', 'style',
      ],
      'ChartDecorationLineStyle': [
        'cap', 'color', 'dash', 'fill', 'hidden', 'join', 'paintAuthored', 'style', 'widthEmu',
      ],
      'ChartDisplayUnits': ['builtInUnit', 'label'],
      'ChartDisplayUnitsLabel': [
        'boxStyle', 'fontBold', 'fontColor', 'fontFace', 'fontHidden', 'fontItalic',
        'fontPaintAuthored', 'fontSizeHpt', 'manualLayout', 'rotation', 'text',
      ],
      'ChartErrBars': ['linePaintAuthored', 'style'],
      'ChartExElementStyle': [
        'allowNoFillOverride', 'allowNoLineOverride', 'effectAuthored', 'effectColorIndex',
        'effectFormattingIndices', 'effectNoStyle', 'effectUnsupported', 'fillColorIndex',
        'fillColors', 'fillFormattingIndices', 'fillHidden', 'fillNoStyle', 'fillPaintAuthored',
        'fillPaints', 'fillSemanticFallbackIndices', 'fontBaseline', 'fontBold', 'fontColor',
        'fontColorIndex', 'fontColors', 'fontFace', 'fontFormattingIndices', 'fontHidden',
        'fontItalic', 'fontLanguage', 'fontPaintAuthored', 'fontSizeHpt', 'glows', 'innerShadows',
        'lineCap', 'lineColorIndex', 'lineColors', 'lineCompound', 'lineCustomDash', 'lineDash',
        'lineDashAuthored', 'lineFormattingIndices', 'lineHidden', 'lineJoin', 'lineNoStyle',
        'linePaintAuthored', 'linePaints', 'lineSemanticFallbackIndices', 'lineWidthEmu',
        'reflections', 'shadows', 'shapePropertiesPresent', 'softEdges', 'textBInsEmu',
        'textBodyAuthored', 'textLInsEmu', 'textRInsEmu', 'textRotation', 'textTInsEmu',
        'textVerticalAnchor', 'textVerticalMode', 'textWrap',
      ],
      'ChartLabelBox': [
        'borderCap', 'borderCompound', 'borderCustomDash', 'borderDash', 'borderDashAuthored',
        'borderFill', 'borderHidden', 'borderJoin', 'borderPaintAuthored', 'fillHidden',
        'fillPaint', 'fillPaintAuthored', 'style',
      ],
      'ChartLegendEntryOverride': [
        'deleted', 'fontBold', 'fontColor', 'fontFace', 'fontItalic', 'fontSizeHpt',
      ],
      'ChartLineGroupDecorations': ['dropLines', 'hiLowLines', 'upDownBars'],
      'ChartModel': [
        'areaGroupDecorations', 'barGapWidth', 'barGroupDecorations', 'barOverlap', 'bubbleScale',
        'bubbleSizeRepresents', 'cartesianAutoLayoutProfile', 'catAxisBaseTimeUnit',
        'catAxisCrosses', 'catAxisCrossesAt', 'catAxisDisplayUnits', 'catAxisFontBold',
        'catAxisFontColor', 'catAxisFontFace', 'catAxisFontItalic', 'catAxisFontPaintAuthored',
        'catAxisFormatCode', 'catAxisFormatDivisors', 'catAxisGridlineColor', 'catAxisGridlineDash',
        'catAxisGridlinePaintAuthored', 'catAxisGridlineWidthEmu', 'catAxisIsDate',
        'catAxisLabelAlignment', 'catAxisLabelOffsetPercent', 'catAxisLabelRotation',
        'catAxisLineColor', 'catAxisLineDash', 'catAxisLinePaintAuthored', 'catAxisLineWidthEmu',
        'catAxisLogBase', 'catAxisMajorGridlineStyle', 'catAxisMajorGridlines',
        'catAxisMajorTimeUnit', 'catAxisMajorUnit', 'catAxisMax', 'catAxisMin',
        'catAxisMinorGridlineColor', 'catAxisMinorGridlineDash',
        'catAxisMinorGridlinePaintAuthored', 'catAxisMinorGridlineStyle',
        'catAxisMinorGridlineWidthEmu', 'catAxisMinorGridlines', 'catAxisMinorTickMark',
        'catAxisMinorTimeUnit', 'catAxisMinorUnit', 'catAxisNoMultiLevelLabels',
        'catAxisNumberFormat', 'catAxisOrientation', 'catAxisStyle', 'catAxisTickLabelPos',
        'catAxisTickLabelSkip', 'catAxisTickMarkSkip', 'catAxisTitleFontBold',
        'catAxisTitleFontColor', 'catAxisTitleFontFace', 'catAxisTitleFontItalic',
        'catAxisTitleFontPaintAuthored', 'catAxisTitleFontSizeHpt', 'catAxisTitleManualLayout',
        'catAxisTitleRotation', 'catAxisTitleStyle', 'catAxisTitleTextVerticalInsetEmu',
        'catAxisTitleVerticalMode', 'categoryLevels', 'categorySourceHidden', 'chartAreaStyle',
        'chartBorderCap', 'chartBorderColor', 'chartBorderCompound', 'chartBorderCustomDash',
        'chartBorderDash', 'chartBorderDashAuthored', 'chartBorderHidden', 'chartBorderJoin',
        'chartBorderLineFill', 'chartBorderPaintAuthored', 'chartBorderWidthEmu', 'chartFill',
        'chartFillHidden', 'chartFillPaintAuthored', 'chartStyleColorMethod',
        'chartStyleColorPalette', 'chartStyleMarkerSizePt', 'chartStyleMarkerSymbol',
        'chartStyleRoles', 'chartTextBoxes', 'chartTextStyle', 'chartexAccents', 'chartexBox',
        'chartexColorPalette', 'chartexColorStyleMethod', 'chartexConnectorLines',
        'chartexDataPointLineStyle', 'chartexDataPointMarkerStyle', 'chartexDataPointStyle',
        'chartexHistogramBinning', 'chartexMarkerSizePt', 'chartexMarkerSymbol',
        'chartexParetoFlatEndpoint', 'chartexParetoOutlineOwner', 'chartexParetoOwnerIndex',
        'chartexParetoSortDescending', 'chartexPrimaryAxisRight', 'chartexRegionMap',
        'chartexSeriesLineStyle', 'chartexShowUnpairedPercentageAxis', 'chartexSunburst',
        'chartexSuppressGeometry', 'chartexTreemap', 'classicChartStyleRoles',
        'classicSurfaceBandStyles', 'classicVaryingPointChartStyleRoles',
        'classicVaryingPointChartStyleRolesByGroup', 'dataLabelFontBaseline', 'dataLabelFontBold',
        'dataLabelFontColor', 'dataLabelFontFace', 'dataLabelFontItalic', 'dataLabelFontLanguage',
        'dataLabelFontPaintAuthored', 'dataLabelFormatCode', 'dataLabelPosition', 'dataTable',
        'dispBlanksAs', 'firstSliceAngle', 'holeSize', 'legacyChartStyle', 'legendEntries',
        'legendFill', 'legendFillColor', 'legendFillHidden', 'legendFillPaintAuthored',
        'legendFontBaseline', 'legendFontBold', 'legendFontColor', 'legendFontFace',
        'legendFontItalic', 'legendFontLanguage', 'legendFontPaintAuthored', 'legendFontSizeHpt',
        'legendLineCap', 'legendLineColor', 'legendLineCompound', 'legendLineCustomDash',
        'legendLineDash', 'legendLineDashAuthored', 'legendLineFill', 'legendLineHidden',
        'legendLineJoin', 'legendLinePaintAuthored', 'legendLineWidthEmu', 'legendManualLayout',
        'legendOverlay', 'legendStyle', 'lineGroupDecorations', 'ofPie', 'plotAreaFill',
        'plotAreaFillAutomatic', 'plotAreaFillHidden', 'plotAreaFillPaintAuthored',
        'plotAreaLineCap', 'plotAreaLineColor', 'plotAreaLineCompound', 'plotAreaLineCustomDash',
        'plotAreaLineDash', 'plotAreaLineDashAuthored', 'plotAreaLineFill', 'plotAreaLineHidden',
        'plotAreaLineJoin', 'plotAreaLinePaintAuthored', 'plotAreaLineWidthEmu',
        'plotAreaManualLayout', 'plotAreaStyle', 'plotGroups', 'plotVisibleOnly', 'radarStyle',
        'roundedCorners', 'scatterStyle', 'secondaryCatAxis', 'secondaryValAxis',
        'showDataLabelsOverMax', 'showNegativeBubbles', 'stockAutomaticStyle', 'stockDropLines',
        'stockHiLowLineColor', 'stockHiLowLineStyle', 'stockHiLowLines', 'stockUpDownBarStyle',
        'stockUpDownBars', 'surfaceBandFormats', 'surfaceWireframe', 'themeAccentColors',
        'themeMajorFontLatin', 'themeMinorFontLatin', 'threeD', 'titleFontBaseline',
        'titleFontBold', 'titleFontItalic', 'titleFontLanguage', 'titleFontPaintAuthored',
        'titleManualLayout', 'titleOverlay', 'titleRichRuns', 'titleStyle', 'valAxisCrosses',
        'valAxisCrossesAt',
        'valAxisDisplayUnits', 'valAxisFontBold', 'valAxisFontColor', 'valAxisFontFace',
        'valAxisFontItalic', 'valAxisFontPaintAuthored', 'valAxisFormatCode',
        'valAxisFormatDivisors', 'valAxisGridlineColor', 'valAxisGridlineDash',
        'valAxisGridlinePaintAuthored', 'valAxisGridlineWidthEmu', 'valAxisLineColor',
        'valAxisLineDash', 'valAxisLinePaintAuthored', 'valAxisLineWidthEmu', 'valAxisLogBase',
        'valAxisMajorGridlineStyle', 'valAxisMajorGridlines', 'valAxisMajorUnit',
        'valAxisMinorGridlineColor', 'valAxisMinorGridlineDash',
        'valAxisMinorGridlinePaintAuthored', 'valAxisMinorGridlineStyle',
        'valAxisMinorGridlineWidthEmu', 'valAxisMinorGridlines', 'valAxisMinorTickMark',
        'valAxisMinorUnit', 'valAxisNumberFormat', 'valAxisOrientation', 'valAxisStyle',
        'valAxisTickLabelPos', 'valAxisTitleFontBold', 'valAxisTitleFontColor',
        'valAxisTitleFontFace', 'valAxisTitleFontItalic', 'valAxisTitleFontPaintAuthored',
        'valAxisTitleFontSizeHpt', 'valAxisTitleManualLayout', 'valAxisTitleRotation',
        'valAxisTitleStyle', 'valAxisTitleTextVerticalInsetEmu', 'valAxisTitleVerticalMode',
        'varyColors',
      ],
      'ChartOfPie': [
        'customSplitIndices', 'seriesLineStyle', 'splitPos', 'splitPosAuthored',
        'splitTypeAuthored',
      ],
      'ChartPlotGroup': [
        'axisIds', 'barDirection', 'bubbleScale', 'bubbleSizeRepresents', 'gapWidth', 'grouping',
        'overlap', 'radarStyle', 'scatterStyle', 'showNegativeBubbles', 'varyColors',
      ],
      'ChartRun<type=chart>': [
        'anchorXAlign', 'anchorXRelativeFrom', 'anchorYAlign', 'anchorYRelativeFrom',
      ],
      'ChartSeries': [
        'areaGroupIndex', 'automaticMarkerSymbol', 'automaticNegativeStyle', 'barGroupDirection',
        'barGroupGapWidth', 'barGroupGrouping', 'barGroupIndex', 'barGroupOverlap', 'bubble3D',
        'bubble3DGroupDefault', 'bubbleSizes', 'bubbleXSourceIsString', 'catFormatBuiltinId',
        'catFormatCode', 'catFormatCodes', 'categories', 'chartexFormatIdx', 'chartexStyle',
        'dataLabelColors', 'dataLabelOverrides', 'dataPointColors', 'dataPointOverrides', 'errBars',
        'explosion', 'fillPattern', 'invertIfNegative', 'invertedFill', 'invertedFillAuthored',
        'invertedFillHidden', 'invertedLineAuthored', 'invertedLineColor', 'invertedLineHidden',
        'invertedLineWidthEmu', 'labelColor', 'lineColor', 'lineGroupIndex', 'lineHidden',
        'lineWidthEmu', 'markerFill', 'markerFillPaint', 'markerFillPaintAuthored', 'markerLine',
        'markerLinePaintAuthored', 'markerLineWidthEmu', 'markerSize', 'markerStyle',
        'markerSymbol', 'seriesDataLabels', 'seriesType', 'showMarker', 'smooth', 'sourceHidden',
        'threeDShape', 'trendLines', 'useSecondaryAxis', 'valFormatCode',
      ],
      'ChartSeriesDataLabels': [
        'deleted', 'formatDivisors', 'leaderLinePaintAuthored', 'leaderLineStyle',
        'percentFormatCode', 'percentFormatDivisors',
      ],
      'ChartStockBarPaint': [
        'fill', 'fillColor', 'fillHidden', 'fillPaintAuthored', 'lineCap', 'lineColor', 'lineDash',
        'lineHidden', 'lineJoin', 'linePaintAuthored', 'lineWidthEmu', 'style',
      ],
      'ChartSurfaceBandFormat': [
        'fill', 'fillHidden', 'lineColor', 'lineHidden', 'lineWidthEmu', 'style',
      ],
      'ChartTextBox': ['verticalAnchor', 'wrap'],
      'ChartTextParagraph': ['align'],
      'ChartTextRun': [
        'baseline', 'bold', 'color', 'colorHidden', 'colorPaintAuthored', 'fontFace', 'fontSizeHpt',
        'italic', 'language', 'paragraphAlign',
      ],
      'ChartThreeD': [
        'backWall', 'barGrouping', 'depthPercent', 'depthPercentAuthored', 'floor',
        'gapDepthPercent', 'gapDepthPercentAuthored', 'heightPercent', 'heightPercentAuthored',
        'perspective', 'perspectiveAuthored', 'rightAngleAxes', 'rightAngleAxesAuthored',
        'rotationX', 'rotationXAuthored', 'rotationY', 'rotationYAuthored', 'seriesAxis', 'shape',
        'sideWall', 'view3dPresent',
      ],
      'ChartThreeDPictureOptions': [
        'applyToEnd', 'applyToFront', 'applyToSides', 'pictureFormat', 'pictureFormatAuthored',
        'pictureStackUnit', 'pictureStackUnitAuthored',
      ],
      'ChartThreeDSeriesAxis': [
        'fontColor', 'fontFace', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'lineColor',
        'lineDash', 'linePaintAuthored', 'lineWidthEmu', 'majorGridlineStyle', 'minorGridlineStyle',
        'minorTickMark', 'orientation', 'style', 'tickLabelPos', 'tickLabelSkip', 'tickMarkSkip',
        'title', 'titleFontBold', 'titleFontColor', 'titleFontFace', 'titleFontItalic',
        'titleFontPaintAuthored', 'titleFontSizeHpt', 'titleManualLayout', 'titleRotation',
        'titleStyle', 'titleVerticalMode',
      ],
      'ChartThreeDSurface': [
        'fillColor', 'fillHidden', 'lineColor', 'lineDash', 'lineHidden', 'lineWidthEmu',
        'pictureOptions', 'style', 'thicknessPercent',
      ],
      'ChartTrendline': [
        'backward', 'dispEq', 'dispRSqr', 'forward', 'intercept', 'labelBox', 'labelFontBaseline',
        'labelFontBold', 'labelFontColor', 'labelFontFace', 'labelFontHidden', 'labelFontItalic',
        'labelFontLanguage', 'labelFontPaintAuthored', 'labelFontSizeHpt', 'labelFormatCode',
        'labelFormatSourceLinked', 'labelManualLayout', 'labelRichRuns', 'labelText',
        'labelTextAlign', 'labelTextBInsEmu', 'labelTextBodyAuthored', 'labelTextLInsEmu',
        'labelTextRInsEmu', 'labelTextRotation', 'labelTextTInsEmu', 'labelTextVerticalAnchor',
        'labelTextVerticalMode', 'labelTextWrap', 'lineColor', 'lineDash', 'lineHidden',
        'linePaintAuthored', 'lineWidthEmu', 'name', 'order', 'period', 'style',
      ],
      'ChartexBoxSeries': [
        'chartexFormatIdx', 'chartexStyle', 'color', 'lineColor', 'lineWidthEmu',
      ],
      'ChartexGeography': [
        'attribution', 'cacheProvider', 'cultureLanguage', 'cultureRegion', 'projectionType',
        'viewedRegionType',
      ],
      'ChartexHistogramBinning': [
        'binCount', 'binSize', 'edgeFormatCode', 'intervalClosed', 'overflow', 'underflow',
      ],
      'ChartexRegionMap': ['colors', 'geography', 'regionLabelLayout'],
      'ChartexRegionMapColors': [
        'maxColor', 'maxPosition', 'midColor', 'midPosition', 'minColor', 'minPosition',
        'stopCount',
      ],
      'ChartexRegionMapRow': ['entityId', 'value'],
      'ChartexTreemap': ['parentLabelLayout'],
      'ChartexValueColorStop': ['value'],
      'DocParagraph<type=paragraph>': [
        'borders', 'defaultFontFamily', 'defaultFontFamilyEastAsia', 'paragraphMarkColor',
        'shading', 'styleId',
      ],
      'DocTableCell': ['marginBottom', 'marginLeft', 'marginRight', 'marginTop'],
      // Text and field runs accept the same nullable hyperlink inputs.
      'FieldRun<type=field>': ['highlight', 'hyperlink', 'hyperlinkAnchor'],
      'ImageRun(ts Pick)': ['srcRect'],
      'ImageRun<type=image>': [
        'anchorXAlign', 'anchorXRelativeFrom', 'anchorYAlign', 'anchorYRelativeFrom', 'srcRect',
      ],
      'NumberingInfo': ['color', 'fontFamily', 'fontFamilyEastAsia'],
      'ParagraphBorders': ['between', 'bottom', 'left', 'right', 'top'],
      'PictureBulletTransform(ts Pick)': ['srcRect'],
      'SecondaryValueAxis': [
        'crossBetween', 'crosses', 'crossesAt', 'dateAxis', 'displayUnits', 'fontBold', 'fontColor',
        'fontFace', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'formatCode',
        'formatDivisors', 'labelAlignment', 'labelOffsetPercent', 'lineColor', 'lineDash',
        'linePaintAuthored', 'lineWidthEmu', 'logBase', 'majorGridlineColor', 'majorGridlineDash',
        'majorGridlinePaintAuthored', 'majorGridlineStyle', 'majorGridlineWidthEmu', 'majorUnit',
        'minorGridlineColor', 'minorGridlineDash', 'minorGridlinePaintAuthored',
        'minorGridlineStyle', 'minorGridlineWidthEmu', 'minorTickMark', 'minorUnit', 'numberFormat',
        'orientation', 'pairedBesidePrimary', 'style', 'tickLabelPos', 'tickLabelSkip',
        'tickMarkSkip', 'titleFontBold', 'titleFontColor', 'titleFontFace', 'titleFontItalic',
        'titleFontPaintAuthored', 'titleFontSizeHpt', 'titleManualLayout', 'titleRotation',
        'titleStyle', 'titleVerticalMode',
      ],
      'SectionProps': [
        'columns', 'docGridCharSpace', 'docGridLinePitch', 'docGridType', 'lineNumbering',
        'pageBorders', 'pageNumType', 'sectionStart', 'textDirection', 'vAlign',
      ],
      'ShapeRun<type=shape>': [
        'anchorXAlign', 'anchorXRelativeFrom', 'anchorYAlign', 'anchorYRelativeFrom',
        'defaultTextColor', 'fill', 'fillOpacity', 'groupHeightPt', 'groupWidthPt', 'headEnd',
        'heightPct', 'heightRelativeFrom', 'pctPosH', 'pctPosV', 'presetGeometry',
        'strokeAlignment', 'strokeCap', 'strokeCompound', 'strokeDash', 'strokeFill', 'strokeJoin',
        'strokeMiterLimit', 'tailEnd', 'textAnchor', 'textAutofit', 'textPath', 'textUpright',
        'textVert', 'textWrap', 'widthPct', 'widthRelativeFrom', 'wrapMode', 'wrapSide',
      ],
      'ShapeText': ['color', 'fontFamily', 'numbering', 'styleId'],
      'ShapeTextRun': ['color', 'fontFamily', 'fontFamilyCs', 'fontFamilyEastAsia', 'ruby'],
      'TextPath': ['fontFamily'],
      'TextRun<type=text>': [
        'border', 'colorAuto', 'fontFamilyEastAsia', 'highlight', 'hyperlinkAnchor',
      ],
    },
    'ts-optional': {
      'BlipEffect<type=duotone>': ['clr1', 'clr2'],
      'BlipReflection': ['algn', 'fadeDir', 'kx', 'ky', 'rotWithShape'],
      'BodyElement<type=sectionBreak>': ['footers', 'headers', 'titlePage'],
      'ChartManualLayout': ['hMode', 'wMode', 'xMode', 'yMode'],
      'ChartOfPie': ['splitPosAuthored', 'splitTypeAuthored'],
      'ChartTextBox': ['bIns', 'lIns', 'rIns', 'tIns'],
      'ChartThreeDSeriesAxis': ['fontBold'],
      'ChartexBoxWhisker': ['oneBoxPerSeries'],
      'DocParagraph<type=paragraph>': ['overflowPunct', 'widowControl'],
      'DocTableRow': ['cantSplit', 'gridAfter', 'gridBefore'],
      'EffectFill<fillType=image>': ['blipEffects', 'stretch'],
      'ImageRun(ts Pick)': ['colorReplaceFrom'],
      'ImageRun<type=image>': [
        'allowOverlap', 'anchor', 'anchorXFromMargin', 'anchorXPt', 'anchorYFromPara', 'anchorYPt',
        'colorReplaceFrom',
      ],
      'LegendManualLayout': ['hMode', 'wMode', 'xMode', 'yMode'],
      'MathNode<kind=sub>': ['sub'],
      'MathNode<kind=subSup>': ['sub', 'sup'],
      'MathNode<kind=sup>': ['sup'],
      'NumberingInfo': ['jc'],
      'PictureBulletTransform(ts Pick)': ['flipH', 'flipV', 'rotation'],
      'RunBorder(ts DocxRunBorder)': ['color'],
      'SecondaryValueAxis': ['majorGridlines', 'minorGridlines'],
      'ShapeText': ['paragraphMarkColor'],
    },
  },
  xlsx: {
    'ts-null': {
      'Border': ['diagonalDown', 'diagonalUp', 'horizontal', 'vertical'],
      'ChartAreaGroupDecorations': ['dropLines'],
      'ChartAxisNumberFormat': ['sourceLinked'],
      'ChartBarGroupDecorations': ['seriesLines'],
      'ChartClassicSurfaceBandStyles': ['byBandCount', 'byBandCount[]', 'fixed'],
      'ChartDataPointOverride': [
        'bubble3D', 'chartexStyle', 'markerFillPaint', 'markerFillPaintAuthored',
        'markerLinePaintAuthored', 'markerStyle',
      ],
      'ChartDataTable': [
        'fill', 'fillColor', 'fillHidden', 'fillPaintAuthored', 'fontBold', 'fontColor', 'fontFace',
        'fontHidden', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'lineColor', 'lineDash',
        'lineHidden', 'linePaintAuthored', 'lineWidthEmu', 'style',
      ],
      'ChartDecorationLineStyle': [
        'cap', 'color', 'dash', 'fill', 'hidden', 'join', 'paintAuthored', 'style', 'widthEmu',
      ],
      'ChartDisplayUnits': ['builtInUnit', 'label'],
      'ChartDisplayUnitsLabel': [
        'boxStyle', 'fontBold', 'fontColor', 'fontFace', 'fontHidden', 'fontItalic',
        'fontPaintAuthored', 'fontSizeHpt', 'manualLayout', 'rotation', 'text',
      ],
      'ChartErrBars': ['linePaintAuthored', 'style'],
      'ChartExElementStyle': [
        'allowNoFillOverride', 'allowNoLineOverride', 'effectAuthored', 'effectColorIndex',
        'effectFormattingIndices', 'effectNoStyle', 'effectUnsupported', 'fillColorIndex',
        'fillColors', 'fillFormattingIndices', 'fillHidden', 'fillNoStyle', 'fillPaintAuthored',
        'fillPaints', 'fillSemanticFallbackIndices', 'fontBaseline', 'fontBold', 'fontColor',
        'fontColorIndex', 'fontColors', 'fontFace', 'fontFormattingIndices', 'fontHidden',
        'fontItalic', 'fontLanguage', 'fontPaintAuthored', 'fontSizeHpt', 'glows', 'innerShadows',
        'lineCap', 'lineColorIndex', 'lineColors', 'lineCompound', 'lineCustomDash', 'lineDash',
        'lineDashAuthored', 'lineFormattingIndices', 'lineHidden', 'lineJoin', 'lineNoStyle',
        'linePaintAuthored', 'linePaints', 'lineSemanticFallbackIndices', 'lineWidthEmu',
        'reflections', 'shadows', 'shapePropertiesPresent', 'softEdges', 'textBInsEmu',
        'textBodyAuthored', 'textLInsEmu', 'textRInsEmu', 'textRotation', 'textTInsEmu',
        'textVerticalAnchor', 'textVerticalMode', 'textWrap',
      ],
      'ChartLabelBox': [
        'borderCap', 'borderCompound', 'borderCustomDash', 'borderDash', 'borderDashAuthored',
        'borderFill', 'borderHidden', 'borderJoin', 'borderPaintAuthored', 'fillHidden',
        'fillPaint', 'fillPaintAuthored', 'style',
      ],
      'ChartLegendEntryOverride': [
        'deleted', 'fontBold', 'fontColor', 'fontFace', 'fontItalic', 'fontSizeHpt',
      ],
      'ChartLineGroupDecorations': ['dropLines', 'hiLowLines', 'upDownBars'],
      'ChartModel': [
        'areaGroupDecorations', 'barGapWidth', 'barGroupDecorations', 'barOverlap', 'bubbleScale',
        'bubbleSizeRepresents', 'cartesianAutoLayoutProfile', 'catAxisBaseTimeUnit',
        'catAxisCrosses', 'catAxisCrossesAt', 'catAxisDisplayUnits', 'catAxisFontBold',
        'catAxisFontColor', 'catAxisFontFace', 'catAxisFontItalic', 'catAxisFontPaintAuthored',
        'catAxisFormatCode', 'catAxisFormatDivisors', 'catAxisGridlineColor', 'catAxisGridlineDash',
        'catAxisGridlinePaintAuthored', 'catAxisGridlineWidthEmu', 'catAxisIsDate',
        'catAxisLabelAlignment', 'catAxisLabelOffsetPercent', 'catAxisLabelRotation',
        'catAxisLineColor', 'catAxisLineDash', 'catAxisLinePaintAuthored', 'catAxisLineWidthEmu',
        'catAxisLogBase', 'catAxisMajorGridlineStyle', 'catAxisMajorGridlines',
        'catAxisMajorTimeUnit', 'catAxisMajorUnit', 'catAxisMax', 'catAxisMin',
        'catAxisMinorGridlineColor', 'catAxisMinorGridlineDash',
        'catAxisMinorGridlinePaintAuthored', 'catAxisMinorGridlineStyle',
        'catAxisMinorGridlineWidthEmu', 'catAxisMinorGridlines', 'catAxisMinorTickMark',
        'catAxisMinorTimeUnit', 'catAxisMinorUnit', 'catAxisNoMultiLevelLabels',
        'catAxisNumberFormat', 'catAxisOrientation', 'catAxisStyle', 'catAxisTickLabelPos',
        'catAxisTickLabelSkip', 'catAxisTickMarkSkip', 'catAxisTitleFontBold',
        'catAxisTitleFontColor', 'catAxisTitleFontFace', 'catAxisTitleFontItalic',
        'catAxisTitleFontPaintAuthored', 'catAxisTitleFontSizeHpt', 'catAxisTitleManualLayout',
        'catAxisTitleRotation', 'catAxisTitleStyle', 'catAxisTitleTextVerticalInsetEmu',
        'catAxisTitleVerticalMode', 'categoryLevels', 'categorySourceHidden', 'chartAreaStyle',
        'chartBorderCap', 'chartBorderColor', 'chartBorderCompound', 'chartBorderCustomDash',
        'chartBorderDash', 'chartBorderDashAuthored', 'chartBorderHidden', 'chartBorderJoin',
        'chartBorderLineFill', 'chartBorderPaintAuthored', 'chartBorderWidthEmu', 'chartFill',
        'chartFillHidden', 'chartFillPaintAuthored', 'chartStyleColorMethod',
        'chartStyleColorPalette', 'chartStyleMarkerSizePt', 'chartStyleMarkerSymbol',
        'chartStyleRoles', 'chartTextBoxes', 'chartTextStyle', 'chartexAccents', 'chartexBox',
        'chartexColorPalette', 'chartexColorStyleMethod', 'chartexConnectorLines',
        'chartexDataPointLineStyle', 'chartexDataPointMarkerStyle', 'chartexDataPointStyle',
        'chartexHistogramBinning', 'chartexMarkerSizePt', 'chartexMarkerSymbol',
        'chartexParetoFlatEndpoint', 'chartexParetoOutlineOwner', 'chartexParetoOwnerIndex',
        'chartexParetoSortDescending', 'chartexPrimaryAxisRight', 'chartexRegionMap',
        'chartexSeriesLineStyle', 'chartexShowUnpairedPercentageAxis', 'chartexSunburst',
        'chartexSuppressGeometry', 'chartexTreemap', 'classicChartStyleRoles',
        'classicSurfaceBandStyles', 'classicVaryingPointChartStyleRoles',
        'classicVaryingPointChartStyleRolesByGroup', 'dataLabelFontBaseline', 'dataLabelFontBold',
        'dataLabelFontColor', 'dataLabelFontFace', 'dataLabelFontItalic', 'dataLabelFontLanguage',
        'dataLabelFontPaintAuthored', 'dataLabelFormatCode', 'dataLabelPosition', 'dataTable',
        'dispBlanksAs', 'firstSliceAngle', 'holeSize', 'legacyChartStyle', 'legendEntries',
        'legendFill', 'legendFillColor', 'legendFillHidden', 'legendFillPaintAuthored',
        'legendFontBaseline', 'legendFontBold', 'legendFontColor', 'legendFontFace',
        'legendFontItalic', 'legendFontLanguage', 'legendFontPaintAuthored', 'legendFontSizeHpt',
        'legendLineCap', 'legendLineColor', 'legendLineCompound', 'legendLineCustomDash',
        'legendLineDash', 'legendLineDashAuthored', 'legendLineFill', 'legendLineHidden',
        'legendLineJoin', 'legendLinePaintAuthored', 'legendLineWidthEmu', 'legendManualLayout',
        'legendOverlay', 'legendStyle', 'lineGroupDecorations', 'ofPie', 'plotAreaFill',
        'plotAreaFillAutomatic', 'plotAreaFillHidden', 'plotAreaFillPaintAuthored',
        'plotAreaLineCap', 'plotAreaLineColor', 'plotAreaLineCompound', 'plotAreaLineCustomDash',
        'plotAreaLineDash', 'plotAreaLineDashAuthored', 'plotAreaLineFill', 'plotAreaLineHidden',
        'plotAreaLineJoin', 'plotAreaLinePaintAuthored', 'plotAreaLineWidthEmu',
        'plotAreaManualLayout', 'plotAreaStyle', 'plotGroups', 'plotVisibleOnly', 'radarStyle',
        'roundedCorners', 'scatterStyle', 'secondaryCatAxis', 'secondaryValAxis',
        'showDataLabelsOverMax', 'showNegativeBubbles', 'stockAutomaticStyle', 'stockDropLines',
        'stockHiLowLineColor', 'stockHiLowLineStyle', 'stockHiLowLines', 'stockUpDownBarStyle',
        'stockUpDownBars', 'surfaceBandFormats', 'surfaceWireframe', 'themeAccentColors',
        'themeMajorFontLatin', 'themeMinorFontLatin', 'threeD', 'titleFontBaseline',
        'titleFontBold', 'titleFontItalic', 'titleFontLanguage', 'titleFontPaintAuthored',
        'titleManualLayout', 'titleOverlay', 'titleRichRuns', 'titleStyle', 'valAxisCrosses',
        'valAxisCrossesAt',
        'valAxisDisplayUnits', 'valAxisFontBold', 'valAxisFontColor', 'valAxisFontFace',
        'valAxisFontItalic', 'valAxisFontPaintAuthored', 'valAxisFormatCode',
        'valAxisFormatDivisors', 'valAxisGridlineColor', 'valAxisGridlineDash',
        'valAxisGridlinePaintAuthored', 'valAxisGridlineWidthEmu', 'valAxisLineColor',
        'valAxisLineDash', 'valAxisLinePaintAuthored', 'valAxisLineWidthEmu', 'valAxisLogBase',
        'valAxisMajorGridlineStyle', 'valAxisMajorGridlines', 'valAxisMajorUnit',
        'valAxisMinorGridlineColor', 'valAxisMinorGridlineDash',
        'valAxisMinorGridlinePaintAuthored', 'valAxisMinorGridlineStyle',
        'valAxisMinorGridlineWidthEmu', 'valAxisMinorGridlines', 'valAxisMinorTickMark',
        'valAxisMinorUnit', 'valAxisNumberFormat', 'valAxisOrientation', 'valAxisStyle',
        'valAxisTickLabelPos', 'valAxisTitleFontBold', 'valAxisTitleFontColor',
        'valAxisTitleFontFace', 'valAxisTitleFontItalic', 'valAxisTitleFontPaintAuthored',
        'valAxisTitleFontSizeHpt', 'valAxisTitleManualLayout', 'valAxisTitleRotation',
        'valAxisTitleStyle', 'valAxisTitleTextVerticalInsetEmu', 'valAxisTitleVerticalMode',
        'varyColors',
      ],
      'ChartOfPie': [
        'customSplitIndices', 'seriesLineStyle', 'splitPos', 'splitPosAuthored',
        'splitTypeAuthored',
      ],
      'ChartPlotGroup': [
        'axisIds', 'barDirection', 'bubbleScale', 'bubbleSizeRepresents', 'gapWidth', 'grouping',
        'overlap', 'radarStyle', 'scatterStyle', 'showNegativeBubbles', 'varyColors',
      ],
      'ChartSeries': [
        'areaGroupIndex', 'automaticMarkerSymbol', 'automaticNegativeStyle', 'barGroupDirection',
        'barGroupGapWidth', 'barGroupGrouping', 'barGroupIndex', 'barGroupOverlap', 'bubble3D',
        'bubble3DGroupDefault', 'bubbleSizes', 'bubbleXSourceIsString', 'catFormatBuiltinId',
        'catFormatCode', 'catFormatCodes', 'categories', 'chartexFormatIdx', 'chartexStyle',
        'dataLabelColors', 'dataLabelOverrides', 'dataPointColors', 'dataPointOverrides', 'errBars',
        'explosion', 'fillPattern', 'invertIfNegative', 'invertedFill', 'invertedFillAuthored',
        'invertedFillHidden', 'invertedLineAuthored', 'invertedLineColor', 'invertedLineHidden',
        'invertedLineWidthEmu', 'labelColor', 'lineColor', 'lineGroupIndex', 'lineHidden',
        'lineWidthEmu', 'markerFill', 'markerFillPaint', 'markerFillPaintAuthored', 'markerLine',
        'markerLinePaintAuthored', 'markerLineWidthEmu', 'markerSize', 'markerStyle',
        'markerSymbol', 'seriesDataLabels', 'seriesType', 'showMarker', 'smooth', 'sourceHidden',
        'threeDShape', 'trendLines', 'useSecondaryAxis', 'valFormatCode',
      ],
      'ChartSeriesDataLabels': [
        'deleted', 'formatDivisors', 'leaderLinePaintAuthored', 'leaderLineStyle',
        'percentFormatCode', 'percentFormatDivisors',
      ],
      'ChartStockBarPaint': [
        'fill', 'fillColor', 'fillHidden', 'fillPaintAuthored', 'lineCap', 'lineColor', 'lineDash',
        'lineHidden', 'lineJoin', 'linePaintAuthored', 'lineWidthEmu', 'style',
      ],
      'ChartSurfaceBandFormat': [
        'fill', 'fillHidden', 'lineColor', 'lineHidden', 'lineWidthEmu', 'style',
      ],
      'ChartTextBox': ['verticalAnchor', 'wrap'],
      'ChartTextParagraph': ['align'],
      'ChartTextRun': [
        'baseline', 'bold', 'color', 'colorHidden', 'colorPaintAuthored', 'fontFace', 'fontSizeHpt',
        'italic', 'language', 'paragraphAlign',
      ],
      'ChartThreeD': [
        'backWall', 'barGrouping', 'depthPercent', 'depthPercentAuthored', 'floor',
        'gapDepthPercent', 'gapDepthPercentAuthored', 'heightPercent', 'heightPercentAuthored',
        'perspective', 'perspectiveAuthored', 'rightAngleAxes', 'rightAngleAxesAuthored',
        'rotationX', 'rotationXAuthored', 'rotationY', 'rotationYAuthored', 'seriesAxis', 'shape',
        'sideWall', 'view3dPresent',
      ],
      'ChartThreeDPictureOptions': [
        'applyToEnd', 'applyToFront', 'applyToSides', 'pictureFormat', 'pictureFormatAuthored',
        'pictureStackUnit', 'pictureStackUnitAuthored',
      ],
      'ChartThreeDSeriesAxis': [
        'fontColor', 'fontFace', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'lineColor',
        'lineDash', 'linePaintAuthored', 'lineWidthEmu', 'majorGridlineStyle', 'minorGridlineStyle',
        'minorTickMark', 'orientation', 'style', 'tickLabelPos', 'tickLabelSkip', 'tickMarkSkip',
        'title', 'titleFontBold', 'titleFontColor', 'titleFontFace', 'titleFontItalic',
        'titleFontPaintAuthored', 'titleFontSizeHpt', 'titleManualLayout', 'titleRotation',
        'titleStyle', 'titleVerticalMode',
      ],
      'ChartThreeDSurface': [
        'fillColor', 'fillHidden', 'lineColor', 'lineDash', 'lineHidden', 'lineWidthEmu',
        'pictureOptions', 'style', 'thicknessPercent',
      ],
      'ChartTrendline': [
        'backward', 'dispEq', 'dispRSqr', 'forward', 'intercept', 'labelBox', 'labelFontBaseline',
        'labelFontBold', 'labelFontColor', 'labelFontFace', 'labelFontHidden', 'labelFontItalic',
        'labelFontLanguage', 'labelFontPaintAuthored', 'labelFontSizeHpt', 'labelFormatCode',
        'labelFormatSourceLinked', 'labelManualLayout', 'labelRichRuns', 'labelText',
        'labelTextAlign', 'labelTextBInsEmu', 'labelTextBodyAuthored', 'labelTextLInsEmu',
        'labelTextRInsEmu', 'labelTextRotation', 'labelTextTInsEmu', 'labelTextVerticalAnchor',
        'labelTextVerticalMode', 'labelTextWrap', 'lineColor', 'lineDash', 'lineHidden',
        'linePaintAuthored', 'lineWidthEmu', 'name', 'order', 'period', 'style',
      ],
      'ChartexBoxSeries': [
        'chartexFormatIdx', 'chartexStyle', 'color', 'lineColor', 'lineWidthEmu',
      ],
      'ChartexGeography': [
        'attribution', 'cacheProvider', 'cultureLanguage', 'cultureRegion', 'projectionType',
        'viewedRegionType',
      ],
      'ChartexHistogramBinning': [
        'binCount', 'binSize', 'edgeFormatCode', 'intervalClosed', 'overflow', 'underflow',
      ],
      'ChartexRegionMap': ['colors', 'geography', 'regionLabelLayout'],
      'ChartexRegionMapColors': [
        'maxColor', 'maxPosition', 'midColor', 'midPosition', 'minColor', 'minPosition',
        'stopCount',
      ],
      'ChartexRegionMapRow': ['entityId', 'value'],
      'ChartexTreemap': ['parentLabelLayout'],
      'ChartexValueColorStop': ['value'],
      'Fill(ts CellFill)': ['gradient'],
      'RunFont': ['color', 'name'],
      'SecondaryValueAxis': [
        'crossBetween', 'crosses', 'crossesAt', 'dateAxis', 'displayUnits', 'fontBold', 'fontColor',
        'fontFace', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'formatCode',
        'formatDivisors', 'labelAlignment', 'labelOffsetPercent', 'lineColor', 'lineDash',
        'linePaintAuthored', 'lineWidthEmu', 'logBase', 'majorGridlineColor', 'majorGridlineDash',
        'majorGridlinePaintAuthored', 'majorGridlineStyle', 'majorGridlineWidthEmu', 'majorUnit',
        'minorGridlineColor', 'minorGridlineDash', 'minorGridlinePaintAuthored',
        'minorGridlineStyle', 'minorGridlineWidthEmu', 'minorTickMark', 'minorUnit', 'numberFormat',
        'orientation', 'pairedBesidePrimary', 'style', 'tickLabelPos', 'tickLabelSkip',
        'tickMarkSkip', 'titleFontBold', 'titleFontColor', 'titleFontFace', 'titleFontItalic',
        'titleFontPaintAuthored', 'titleFontSizeHpt', 'titleManualLayout', 'titleRotation',
        'titleStyle', 'titleVerticalMode',
      ],
      'ShapeParagraph': ['spaceAfter', 'spaceBefore', 'spaceLine'],
      'ShapeText': ['fontScale', 'lnSpcReduction'],
      'SheetMeta': ['tabColor'],
      'Worksheet': ['autoFilter', 'tabColor'],
    },
    'ts-optional': {
      'BlipEffect<type=duotone>': ['clr1', 'clr2'],
      'BlipReflection': ['algn', 'fadeDir', 'kx', 'ky', 'rotWithShape'],
      'ChartAnchor': ['zOrder'],
      'ChartManualLayout': ['hMode', 'wMode', 'xMode', 'yMode'],
      'ChartOfPie': ['splitPosAuthored', 'splitTypeAuthored'],
      'ChartTextBox': ['bIns', 'lIns', 'rIns', 'tIns'],
      'ChartThreeDSeriesAxis': ['fontBold'],
      'ChartexBoxWhisker': ['oneBoxPerSeries'],
      'Dxf': ['numFmt'],
      'EffectFill<fillType=image>': ['blipEffects', 'stretch'],
      'Hyperlink': ['display', 'location'],
      'ImageAnchor': ['zOrder'],
      'LegendManualLayout': ['hMode', 'wMode', 'xMode', 'yMode'],
      'MathNode<kind=sub>': ['sub'],
      'MathNode<kind=subSup>': ['sub', 'sup'],
      'MathNode<kind=sup>': ['sup'],
      'SecondaryValueAxis': ['majorGridlines', 'minorGridlines'],
      'ShapeBullet<type=autoNum>': ['fontFamily', 'sizePct'],
      'ShapeInfo': ['zOrder'],
      'ShapeText': ['anchorCtr', 'autoFit', 'spcFirstLastPara', 'vert'],
      'TableInfo': ['isCustom'],
      'Worksheet': [
        'commentRefs', 'definedNames', 'hyperlinks', 'rightToLeft', 'shapeGroups', 'showGridlines',
        'showZeros', 'slicers', 'sparklineGroups', 'tables',
      ],
      'XlsxComment': ['kind'],
    },
  },
  pptx: {
    'ts-null': {
      'ChartAreaGroupDecorations': ['dropLines'],
      'ChartAxisNumberFormat': ['sourceLinked'],
      'ChartBarGroupDecorations': ['seriesLines'],
      'ChartClassicSurfaceBandStyles': ['byBandCount', 'byBandCount[]', 'fixed'],
      'ChartDataPointOverride': [
        'bubble3D', 'chartexStyle', 'markerFillPaint', 'markerFillPaintAuthored',
        'markerLinePaintAuthored', 'markerStyle',
      ],
      'ChartDataTable': [
        'fill', 'fillColor', 'fillHidden', 'fillPaintAuthored', 'fontBold', 'fontColor', 'fontFace',
        'fontHidden', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'lineColor', 'lineDash',
        'lineHidden', 'linePaintAuthored', 'lineWidthEmu', 'style',
      ],
      'ChartDecorationLineStyle': [
        'cap', 'color', 'dash', 'fill', 'hidden', 'join', 'paintAuthored', 'style', 'widthEmu',
      ],
      'ChartDisplayUnits': ['builtInUnit', 'label'],
      'ChartDisplayUnitsLabel': [
        'boxStyle', 'fontBold', 'fontColor', 'fontFace', 'fontHidden', 'fontItalic',
        'fontPaintAuthored', 'fontSizeHpt', 'manualLayout', 'rotation', 'text',
      ],
      'ChartErrBars': ['linePaintAuthored', 'style'],
      'ChartExElementStyle': [
        'allowNoFillOverride', 'allowNoLineOverride', 'effectAuthored', 'effectColorIndex',
        'effectFormattingIndices', 'effectNoStyle', 'effectUnsupported', 'fillColorIndex',
        'fillColors', 'fillFormattingIndices', 'fillHidden', 'fillNoStyle', 'fillPaintAuthored',
        'fillPaints', 'fillSemanticFallbackIndices', 'fontBaseline', 'fontBold', 'fontColor',
        'fontColorIndex', 'fontColors', 'fontFace', 'fontFormattingIndices', 'fontHidden',
        'fontItalic', 'fontLanguage', 'fontPaintAuthored', 'fontSizeHpt', 'glows', 'innerShadows',
        'lineCap', 'lineColorIndex', 'lineColors', 'lineCompound', 'lineCustomDash', 'lineDash',
        'lineDashAuthored', 'lineFormattingIndices', 'lineHidden', 'lineJoin', 'lineNoStyle',
        'linePaintAuthored', 'linePaints', 'lineSemanticFallbackIndices', 'lineWidthEmu',
        'reflections', 'shadows', 'shapePropertiesPresent', 'softEdges', 'textBInsEmu',
        'textBodyAuthored', 'textLInsEmu', 'textRInsEmu', 'textRotation', 'textTInsEmu',
        'textVerticalAnchor', 'textVerticalMode', 'textWrap',
      ],
      'ChartLabelBox': [
        'borderCap', 'borderCompound', 'borderCustomDash', 'borderDash', 'borderDashAuthored',
        'borderFill', 'borderHidden', 'borderJoin', 'borderPaintAuthored', 'fillHidden',
        'fillPaint', 'fillPaintAuthored', 'style',
      ],
      'ChartLegendEntryOverride': [
        'deleted', 'fontBold', 'fontColor', 'fontFace', 'fontItalic', 'fontSizeHpt',
      ],
      'ChartLineGroupDecorations': ['dropLines', 'hiLowLines', 'upDownBars'],
      'ChartModel': [
        'areaGroupDecorations', 'barGapWidth', 'barGroupDecorations', 'barOverlap', 'bubbleScale',
        'bubbleSizeRepresents', 'cartesianAutoLayoutProfile', 'catAxisBaseTimeUnit',
        'catAxisCrosses', 'catAxisCrossesAt', 'catAxisDisplayUnits', 'catAxisFontBold',
        'catAxisFontColor', 'catAxisFontFace', 'catAxisFontItalic', 'catAxisFontPaintAuthored',
        'catAxisFormatCode', 'catAxisFormatDivisors', 'catAxisGridlineColor', 'catAxisGridlineDash',
        'catAxisGridlinePaintAuthored', 'catAxisGridlineWidthEmu', 'catAxisIsDate',
        'catAxisLabelAlignment', 'catAxisLabelOffsetPercent', 'catAxisLabelRotation',
        'catAxisLineColor', 'catAxisLineDash', 'catAxisLinePaintAuthored', 'catAxisLineWidthEmu',
        'catAxisLogBase', 'catAxisMajorGridlineStyle', 'catAxisMajorGridlines',
        'catAxisMajorTimeUnit', 'catAxisMajorUnit', 'catAxisMax', 'catAxisMin',
        'catAxisMinorGridlineColor', 'catAxisMinorGridlineDash',
        'catAxisMinorGridlinePaintAuthored', 'catAxisMinorGridlineStyle',
        'catAxisMinorGridlineWidthEmu', 'catAxisMinorGridlines', 'catAxisMinorTickMark',
        'catAxisMinorTimeUnit', 'catAxisMinorUnit', 'catAxisNoMultiLevelLabels',
        'catAxisNumberFormat', 'catAxisOrientation', 'catAxisStyle', 'catAxisTickLabelPos',
        'catAxisTickLabelSkip', 'catAxisTickMarkSkip', 'catAxisTitleFontBold',
        'catAxisTitleFontColor', 'catAxisTitleFontFace', 'catAxisTitleFontItalic',
        'catAxisTitleFontPaintAuthored', 'catAxisTitleFontSizeHpt', 'catAxisTitleManualLayout',
        'catAxisTitleRotation', 'catAxisTitleStyle', 'catAxisTitleTextVerticalInsetEmu',
        'catAxisTitleVerticalMode', 'categoryLevels', 'categorySourceHidden', 'chartAreaStyle',
        'chartBorderCap', 'chartBorderColor', 'chartBorderCompound', 'chartBorderCustomDash',
        'chartBorderDash', 'chartBorderDashAuthored', 'chartBorderHidden', 'chartBorderJoin',
        'chartBorderLineFill', 'chartBorderPaintAuthored', 'chartBorderWidthEmu', 'chartFill',
        'chartFillHidden', 'chartFillPaintAuthored', 'chartStyleColorMethod',
        'chartStyleColorPalette', 'chartStyleMarkerSizePt', 'chartStyleMarkerSymbol',
        'chartStyleRoles', 'chartTextBoxes', 'chartTextStyle', 'chartexAccents', 'chartexBox',
        'chartexColorPalette', 'chartexColorStyleMethod', 'chartexConnectorLines',
        'chartexDataPointLineStyle', 'chartexDataPointMarkerStyle', 'chartexDataPointStyle',
        'chartexHistogramBinning', 'chartexMarkerSizePt', 'chartexMarkerSymbol',
        'chartexParetoFlatEndpoint', 'chartexParetoOutlineOwner', 'chartexParetoOwnerIndex',
        'chartexParetoSortDescending', 'chartexPrimaryAxisRight', 'chartexRegionMap',
        'chartexSeriesLineStyle', 'chartexShowUnpairedPercentageAxis', 'chartexSunburst',
        'chartexSuppressGeometry', 'chartexTreemap', 'classicChartStyleRoles',
        'classicSurfaceBandStyles', 'classicVaryingPointChartStyleRoles',
        'classicVaryingPointChartStyleRolesByGroup', 'dataLabelFontBaseline', 'dataLabelFontBold',
        'dataLabelFontColor', 'dataLabelFontFace', 'dataLabelFontItalic', 'dataLabelFontLanguage',
        'dataLabelFontPaintAuthored', 'dataLabelFormatCode', 'dataLabelPosition', 'dataTable',
        'dispBlanksAs', 'firstSliceAngle', 'holeSize', 'legacyChartStyle', 'legendEntries',
        'legendFill', 'legendFillColor', 'legendFillHidden', 'legendFillPaintAuthored',
        'legendFontBaseline', 'legendFontBold', 'legendFontColor', 'legendFontFace',
        'legendFontItalic', 'legendFontLanguage', 'legendFontPaintAuthored', 'legendFontSizeHpt',
        'legendLineCap', 'legendLineColor', 'legendLineCompound', 'legendLineCustomDash',
        'legendLineDash', 'legendLineDashAuthored', 'legendLineFill', 'legendLineHidden',
        'legendLineJoin', 'legendLinePaintAuthored', 'legendLineWidthEmu', 'legendManualLayout',
        'legendOverlay', 'legendStyle', 'lineGroupDecorations', 'ofPie', 'plotAreaFill',
        'plotAreaFillAutomatic', 'plotAreaFillHidden', 'plotAreaFillPaintAuthored',
        'plotAreaLineCap', 'plotAreaLineColor', 'plotAreaLineCompound', 'plotAreaLineCustomDash',
        'plotAreaLineDash', 'plotAreaLineDashAuthored', 'plotAreaLineFill', 'plotAreaLineHidden',
        'plotAreaLineJoin', 'plotAreaLinePaintAuthored', 'plotAreaLineWidthEmu',
        'plotAreaManualLayout', 'plotAreaStyle', 'plotGroups', 'plotVisibleOnly', 'radarStyle',
        'roundedCorners', 'scatterStyle', 'secondaryCatAxis', 'secondaryValAxis',
        'showDataLabelsOverMax', 'showNegativeBubbles', 'stockAutomaticStyle', 'stockDropLines',
        'stockHiLowLineColor', 'stockHiLowLineStyle', 'stockHiLowLines', 'stockUpDownBarStyle',
        'stockUpDownBars', 'surfaceBandFormats', 'surfaceWireframe', 'themeAccentColors',
        'themeMajorFontLatin', 'themeMinorFontLatin', 'threeD', 'titleFontBaseline',
        'titleFontBold', 'titleFontItalic', 'titleFontLanguage', 'titleFontPaintAuthored',
        'titleManualLayout', 'titleOverlay', 'titleRichRuns', 'titleStyle', 'valAxisCrosses',
        'valAxisCrossesAt',
        'valAxisDisplayUnits', 'valAxisFontBold', 'valAxisFontColor', 'valAxisFontFace',
        'valAxisFontItalic', 'valAxisFontPaintAuthored', 'valAxisFormatCode',
        'valAxisFormatDivisors', 'valAxisGridlineColor', 'valAxisGridlineDash',
        'valAxisGridlinePaintAuthored', 'valAxisGridlineWidthEmu', 'valAxisLineColor',
        'valAxisLineDash', 'valAxisLinePaintAuthored', 'valAxisLineWidthEmu', 'valAxisLogBase',
        'valAxisMajorGridlineStyle', 'valAxisMajorGridlines', 'valAxisMajorUnit',
        'valAxisMinorGridlineColor', 'valAxisMinorGridlineDash',
        'valAxisMinorGridlinePaintAuthored', 'valAxisMinorGridlineStyle',
        'valAxisMinorGridlineWidthEmu', 'valAxisMinorGridlines', 'valAxisMinorTickMark',
        'valAxisMinorUnit', 'valAxisNumberFormat', 'valAxisOrientation', 'valAxisStyle',
        'valAxisTickLabelPos', 'valAxisTitleFontBold', 'valAxisTitleFontColor',
        'valAxisTitleFontFace', 'valAxisTitleFontItalic', 'valAxisTitleFontPaintAuthored',
        'valAxisTitleFontSizeHpt', 'valAxisTitleManualLayout', 'valAxisTitleRotation',
        'valAxisTitleStyle', 'valAxisTitleTextVerticalInsetEmu', 'valAxisTitleVerticalMode',
        'varyColors',
      ],
      'ChartOfPie': [
        'customSplitIndices', 'seriesLineStyle', 'splitPos', 'splitPosAuthored',
        'splitTypeAuthored',
      ],
      'ChartPlotGroup': [
        'axisIds', 'barDirection', 'bubbleScale', 'bubbleSizeRepresents', 'gapWidth', 'grouping',
        'overlap', 'radarStyle', 'scatterStyle', 'showNegativeBubbles', 'varyColors',
      ],
      'ChartSeries': [
        'areaGroupIndex', 'automaticMarkerSymbol', 'automaticNegativeStyle', 'barGroupDirection',
        'barGroupGapWidth', 'barGroupGrouping', 'barGroupIndex', 'barGroupOverlap', 'bubble3D',
        'bubble3DGroupDefault', 'bubbleSizes', 'bubbleXSourceIsString', 'catFormatBuiltinId',
        'catFormatCode', 'catFormatCodes', 'categories', 'chartexFormatIdx', 'chartexStyle',
        'dataLabelColors', 'dataLabelOverrides', 'dataPointColors', 'dataPointOverrides', 'errBars',
        'explosion', 'fillPattern', 'invertIfNegative', 'invertedFill', 'invertedFillAuthored',
        'invertedFillHidden', 'invertedLineAuthored', 'invertedLineColor', 'invertedLineHidden',
        'invertedLineWidthEmu', 'labelColor', 'lineColor', 'lineGroupIndex', 'lineHidden',
        'lineWidthEmu', 'markerFill', 'markerFillPaint', 'markerFillPaintAuthored', 'markerLine',
        'markerLinePaintAuthored', 'markerLineWidthEmu', 'markerSize', 'markerStyle',
        'markerSymbol', 'seriesDataLabels', 'seriesType', 'showMarker', 'smooth', 'sourceHidden',
        'threeDShape', 'trendLines', 'useSecondaryAxis', 'valFormatCode',
      ],
      'ChartSeriesDataLabels': [
        'deleted', 'formatDivisors', 'leaderLinePaintAuthored', 'leaderLineStyle',
        'percentFormatCode', 'percentFormatDivisors',
      ],
      'ChartStockBarPaint': [
        'fill', 'fillColor', 'fillHidden', 'fillPaintAuthored', 'lineCap', 'lineColor', 'lineDash',
        'lineHidden', 'lineJoin', 'linePaintAuthored', 'lineWidthEmu', 'style',
      ],
      'ChartSurfaceBandFormat': [
        'fill', 'fillHidden', 'lineColor', 'lineHidden', 'lineWidthEmu', 'style',
      ],
      'ChartTextBox': ['verticalAnchor', 'wrap'],
      'ChartTextParagraph': ['align'],
      'ChartTextRun': [
        'baseline', 'bold', 'color', 'colorHidden', 'colorPaintAuthored', 'fontFace', 'fontSizeHpt',
        'italic', 'language', 'paragraphAlign',
      ],
      'ChartThreeD': [
        'backWall', 'barGrouping', 'depthPercent', 'depthPercentAuthored', 'floor',
        'gapDepthPercent', 'gapDepthPercentAuthored', 'heightPercent', 'heightPercentAuthored',
        'perspective', 'perspectiveAuthored', 'rightAngleAxes', 'rightAngleAxesAuthored',
        'rotationX', 'rotationXAuthored', 'rotationY', 'rotationYAuthored', 'seriesAxis', 'shape',
        'sideWall', 'view3dPresent',
      ],
      'ChartThreeDPictureOptions': [
        'applyToEnd', 'applyToFront', 'applyToSides', 'pictureFormat', 'pictureFormatAuthored',
        'pictureStackUnit', 'pictureStackUnitAuthored',
      ],
      'ChartThreeDSeriesAxis': [
        'fontColor', 'fontFace', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'lineColor',
        'lineDash', 'linePaintAuthored', 'lineWidthEmu', 'majorGridlineStyle', 'minorGridlineStyle',
        'minorTickMark', 'orientation', 'style', 'tickLabelPos', 'tickLabelSkip', 'tickMarkSkip',
        'title', 'titleFontBold', 'titleFontColor', 'titleFontFace', 'titleFontItalic',
        'titleFontPaintAuthored', 'titleFontSizeHpt', 'titleManualLayout', 'titleRotation',
        'titleStyle', 'titleVerticalMode',
      ],
      'ChartThreeDSurface': [
        'fillColor', 'fillHidden', 'lineColor', 'lineDash', 'lineHidden', 'lineWidthEmu',
        'pictureOptions', 'style', 'thicknessPercent',
      ],
      'ChartTrendline': [
        'backward', 'dispEq', 'dispRSqr', 'forward', 'intercept', 'labelBox', 'labelFontBaseline',
        'labelFontBold', 'labelFontColor', 'labelFontFace', 'labelFontHidden', 'labelFontItalic',
        'labelFontLanguage', 'labelFontPaintAuthored', 'labelFontSizeHpt', 'labelFormatCode',
        'labelFormatSourceLinked', 'labelManualLayout', 'labelRichRuns', 'labelText',
        'labelTextAlign', 'labelTextBInsEmu', 'labelTextBodyAuthored', 'labelTextLInsEmu',
        'labelTextRInsEmu', 'labelTextRotation', 'labelTextTInsEmu', 'labelTextVerticalAnchor',
        'labelTextVerticalMode', 'labelTextWrap', 'lineColor', 'lineDash', 'lineHidden',
        'linePaintAuthored', 'lineWidthEmu', 'name', 'order', 'period', 'style',
      ],
      'ChartexBoxSeries': [
        'chartexFormatIdx', 'chartexStyle', 'color', 'lineColor', 'lineWidthEmu',
      ],
      'ChartexGeography': [
        'attribution', 'cacheProvider', 'cultureLanguage', 'cultureRegion', 'projectionType',
        'viewedRegionType',
      ],
      'ChartexHistogramBinning': [
        'binCount', 'binSize', 'edgeFormatCode', 'intervalClosed', 'overflow', 'underflow',
      ],
      'ChartexRegionMap': ['colors', 'geography', 'regionLabelLayout'],
      'ChartexRegionMapColors': [
        'maxColor', 'maxPosition', 'midColor', 'midPosition', 'minColor', 'minPosition',
        'stopCount',
      ],
      'ChartexRegionMapRow': ['entityId', 'value'],
      'ChartexTreemap': ['parentLabelLayout'],
      'ChartexValueColorStop': ['value'],
      'PictureElement<type=picture>': ['custGeom', 'stroke'],
      'SecondaryValueAxis': [
        'crossBetween', 'crosses', 'crossesAt', 'dateAxis', 'displayUnits', 'fontBold', 'fontColor',
        'fontFace', 'fontItalic', 'fontPaintAuthored', 'fontSizeHpt', 'formatCode',
        'formatDivisors', 'labelAlignment', 'labelOffsetPercent', 'lineColor', 'lineDash',
        'linePaintAuthored', 'lineWidthEmu', 'logBase', 'majorGridlineColor', 'majorGridlineDash',
        'majorGridlinePaintAuthored', 'majorGridlineStyle', 'majorGridlineWidthEmu', 'majorUnit',
        'minorGridlineColor', 'minorGridlineDash', 'minorGridlinePaintAuthored',
        'minorGridlineStyle', 'minorGridlineWidthEmu', 'minorTickMark', 'minorUnit', 'numberFormat',
        'orientation', 'pairedBesidePrimary', 'style', 'tickLabelPos', 'tickLabelSkip',
        'tickMarkSkip', 'titleFontBold', 'titleFontColor', 'titleFontFace', 'titleFontItalic',
        'titleFontPaintAuthored', 'titleFontSizeHpt', 'titleManualLayout', 'titleRotation',
        'titleStyle', 'titleVerticalMode',
      ],
      'TableCell': ['diagonalTl', 'diagonalTr'],
      'TextBody': ['fontScale', 'lnSpcReduction'],
      'TextRun<type=math>': ['color', 'fontSize'],
    },
    'ts-optional': {
      'BlipEffect<type=duotone>': ['clr1', 'clr2'],
      'BlipReflection': ['algn', 'fadeDir', 'kx', 'ky', 'rotWithShape'],
      'Bullet<type=autoNum>': ['fontFamily', 'sizePct'],
      'ChartManualLayout': ['hMode', 'wMode', 'xMode', 'yMode'],
      'ChartOfPie': ['splitPosAuthored', 'splitTypeAuthored'],
      'ChartTextBox': ['bIns', 'lIns', 'rIns', 'tIns'],
      'ChartThreeDSeriesAxis': ['fontBold'],
      'ChartexBoxWhisker': ['oneBoxPerSeries'],
      'EffectFill<fillType=image>': ['blipEffects', 'stretch'],
      'LegendManualLayout': ['hMode', 'wMode', 'xMode', 'yMode'],
      'MathNode<kind=sub>': ['sub'],
      'MathNode<kind=subSup>': ['sub', 'sup'],
      'MathNode<kind=sup>': ['sup'],
      'SecondaryValueAxis': ['majorGridlines', 'minorGridlines'],
      'Slide': ['elementSources'],
      'TextRunData(ts Omit)': ['fieldType'],
      'TextRunData<type=text>': ['fieldType'],
    },
  },
};
