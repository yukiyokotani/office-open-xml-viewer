// ===== Output JSON model (mirrors Rust types) =====

import type {
  MathNode,
  ChartModel,
  Duotone,
  BlipEffect,
  FillRect,
  HyperlinkTarget,
  TextQuote,
  TileInfo,
} from '@silurus/ooxml-core';
import type {
  NormalizedOoxmlResourcePolicy,
  PullSessionIdentity,
  WorkerErrorPayload,
} from '@silurus/ooxml-core/worker';

/** A parser/layout limitation or resource acquisition failure. These immutable
 * values use the same contract in main-thread and worker rendering. */
export type DocxDiagnosticCode =
  | 'FLOW_OVERLAP'
  | 'BOTTOM_MARGIN_INVASION'
  | 'FLOW_DOMAIN_INVASION'
  | 'INVALID_REFERENCE'
  | 'INVALID_GEOMETRY'
  | 'INVALID_VALUE'
  | 'MISSING_RESOURCE'
  | 'NON_CONVERGENCE'
  | 'UNSUPPORTED_FEATURE';

export interface DocxDiagnostic {
  readonly code: DocxDiagnosticCode;
  readonly severity: 'warning' | 'error';
  readonly source?: Readonly<DocxStorySource>;
  readonly message: string;
}

export interface DocxDocumentModel {
  /** Authored `w15:docId` of the settings part, preserved verbatim; absent when
   *  the file has none. */
  docId?: string;
  section: SectionProps;
  body: BodyElement[];
  headers: HeadersFooters;
  footers: HeadersFooters;
  /** Theme `<a:fontScheme><a:majorFont><a:latin@typeface>` (heading face). */
  majorFont?: string;
  /** Theme `<a:fontScheme><a:minorFont><a:latin@typeface>` (body face). */
  minorFont?: string;
  /**
   * ECMA-376 §17.8.3.10 — font family classification from `word/fontTable.xml`.
   * Maps each primary font name and §17.8.3.1 alternate name to
   * `<w:family @w:val>`: "roman" | "swiss" | "modern" |
   * "script" | "decorative" | "auto". The renderer uses this as the primary
   * source for serif/sans-serif decisions (roman→serif, swiss→sans-serif,
   * fixed pitch→monospace); an absent or "auto" entry takes the default
   * generic (sans-serif). Face names are never classified.
   */
  fontFamilyClasses?: Record<string, string>;
  /**
   * ECMA-376 §17.8.3.14 — per-font pitch from `word/fontTable.xml`
   * (`<w:pitch>`, ST_Pitch §17.18.66): primary font name and each §17.8.3.1
   * alternate name → "fixed" | "variable" | "default". Present only for fonts
   * that declare `<w:pitch>`. The renderer
   * pairs this with {@link fontFamilyClasses}: a `family="modern"` face is
   * treated as monospace ONLY when its pitch is "fixed"; "variable" /
   * "default" / absent are not monospace (§17.8.3.10 `family` classifies the
   * design, not the pitch — issue #855).
   */
  fontFamilyPitches?: Record<string, string>;
  /** ECMA-376 §17.8.3.3-.6 — embedded fonts from `word/fontTable.xml`, resolved
   *  to their `.odttf` part paths + fontKey. The viewer de-obfuscates (§17.8.1)
   *  and registers each as a FontFace before pagination so text measures/draws
   *  with the authored typeface. */
  embeddedFonts?: EmbeddedFontRef[];
  /** ECMA-376 §17.13.5 — flat list of insertion, deletion, move-source, and
   *  move-destination events in the
   *  body. Each entry carries author / date / text. The renderer marks
   *  runs inline via {@link DocxTextRun.revision}; this array is primarily for
   *  tooling (MCP, agents, change-summary panels). */
  revisions?: DocRevision[];
  /** ECMA-376 §17.13.4 — `word/comments.xml`. Each comment carries id,
   *  author, initials, date, and plain-text body. */
  comments?: DocComment[];
  /** ECMA-376 §17.11.10 — `word/footnotes.xml` (id + text). Excludes the
   *  spec-defined separator / continuation-separator entries. */
  footnotes?: DocNote[];
  /** ECMA-376 §17.11.4 — `word/endnotes.xml` (id + text). Same shape as
   *  `footnotes`. */
  endnotes?: DocNote[];
  /** ECMA-376 §17.15.1.* — document-wide compatibility / typography settings
   *  from `word/settings.xml`. Currently carries the Japanese line-breaking
   *  (kinsoku) configuration. Absent when settings.xml has no relevant
   *  elements (the renderer then uses spec defaults: kinsoku ON). */
  settings?: DocSettings;
  /** RB7 partial degradation: set when `word/document.xml` (the body part) is
   *  present but could not be parsed. The document still "opens" — `body` is
   *  empty and this part-tagged error (e.g. `"word/document.xml: <detail>"`) is
   *  carried — so the viewer shows a visible placeholder page instead of
   *  throwing. Absent (`undefined`) for every healthy document. Input that is not
   *  a WordprocessingML package (not a ZIP, no `[Content_Types].xml`, or no main
   *  document part) is rejected with `OoxmlError('not-ooxml')` instead.
   *  Also listed by `DocxDocument.partFailures` (#1974). */
  parseError?: string;
}

/** ECMA-376 §17.8.3.3-.6 — one embedded font-style slot from
 *  `word/fontTable.xml`, resolved to its obfuscated part path + fontKey. */
export interface EmbeddedFontRef {
  fontName: string;
  style: 'regular' | 'bold' | 'italic' | 'boldItalic';
  partPath: string;
  fontKey: string;
}

/** ECMA-376 §17.15.1.58/.59 `CT_Kinsoku`: one custom kinsoku set. */
export interface DocKinsokuCustomTable {
  /** `w:lang`: the language the set applies to. */
  lang?: string;
  /** `w:val`: the complete set of characters. */
  val: string;
}

/** The §17.15.1.58/.59 custom kinsoku sets of `word/settings.xml`, each with
 *  its own `w:lang`, in document order. */
export interface DocKinsokuCustomTables {
  /** `w:noLineBreaksBefore`: characters that cannot begin a line (行頭禁則). */
  noLineBreaksBefore?: DocKinsokuCustomTable[];
  /** `w:noLineBreaksAfter`: characters that cannot end a line (行末禁則). */
  noLineBreaksAfter?: DocKinsokuCustomTable[];
}

export interface DocSettings {
  /** Part4 §14.8.3.12: retain authored state; true currently keeps the
   * established layout, outside the observed legacy false-flag frame. */
  doNotSuppressIndentation?: boolean;
  /** Independent legacy name (Part1 AnnexL.1.16.2), not a mode default. */
  ww11IndentRules?: boolean;
  /** Part4 §14.8.3.16: ignore the implicit numbering-indent tab stop. */
  doNotUseIndentAsNumberingTabStop?: boolean;
  /** Part4 §14.8.3.31: suppress the implicit hanging-indent tab stop. */
  noTabHangInd?: boolean;
  /** ECMA-376 Part 4 §14.8.3.20: allow reference-free text following a
   * continuous section break on a page containing earlier footnotes. */
  footnoteLayoutLikeWW8?: boolean;
  /** @internal ECMA-376 Part 4 §14.8.3.38; the parser already applies this
   *  setting to terminal page breaks, so it is not a renderer model option. */
  splitPgBreakAndParaMark?: boolean;
  /** ECMA-376 Part 4 §14.8.3.15 fixed HTML automatic paragraph margins. */
  doNotUseHtmlParagraphAutoSpacing?: boolean;
  /** §17.15.1.58 `w:kinsoku` — East-Asian line-breaking toggle. `undefined`
   *  means the element is absent; the spec default is ON (treated as `true`). */
  kinsoku?: boolean;
  /** §17.15.1.59 `w:noLineBreaksBefore@w:val` — custom set of characters
   *  that cannot begin a line (行頭禁則); multiple per-`w:lang` elements are
   *  concatenated.
   *  @deprecated Use {@link kinsokuCustomTables}, which keeps each set with
   *  its `w:lang`. The layout reads this only when that field is absent, as
   *  the set of the document's East Asian language. */
  noLineBreaksBefore?: string;
  /** §17.15.1.58 `w:noLineBreaksAfter@w:val` — custom set of characters that
   *  cannot end a line (行末禁則), concatenated as {@link noLineBreaksBefore}.
   *  @deprecated Use {@link kinsokuCustomTables}; read as
   *  {@link noLineBreaksBefore} is. */
  noLineBreaksAfter?: string;
  /** §17.15.1.58/.59 custom kinsoku sets, one per `w:lang`. The set for the
   *  document's East Asian language REPLACES that language's default set. */
  kinsokuCustomTables?: DocKinsokuCustomTables;
  /** §17.7.2 `w:docDefaults/w:rPrDefault/w:rPr/w:lang@w:eastAsia` (from
   *  `word/styles.xml`, lowercased): the document's default East Asian
   *  language, which selects the kinsoku tables. */
  eastAsiaLanguage?: string;
  /** §22.1.2.30 `m:mathPr/m:defJc@m:val` — document-wide default math
   *  justification (ST_Jc math: left|right|center|centerGroup). `undefined`
   *  ⇒ the renderer uses the spec default `centerGroup`. */
  mathDefJc?: string;
  /** §17.15.1.25 `w:defaultTabStop@w:val` — interval (points) between automatic
   *  tab stops generated after all custom stops. `undefined` ⇒ the renderer
   *  uses the spec default of 720 twips (36pt). */
  defaultTabStop?: number;
  /** §17.15.1.18 `w:characterSpacingControl@w:val` — East Asian punctuation /
   *  character-spacing control. */
  characterSpacingControl?: string;
  /** §17.15.3.31 `w:compat/w:lineWrapLikeWord6` — fit at uncompressed width
   * even when character-level whitespace is compressed for display. */
  lineWrapLikeWord6?: boolean;
  /** See WORD_KERN_THRESHOLD_AUTHORITY for this compatibility flag. */
  enableOpenTypeFeatures?: boolean;
  /** ECMA-376 Part 4 §14.8.3.50 `w:compat/w:useFELayout` — Far East layout
   * compatibility. */
  useFeLayout?: boolean;
  /** §17.15.3.3 `w:compat/w:balanceSingleByteDoubleByteWidth` — balance
   *  single-byte and double-byte widths for East Asian layout. */
  balanceSingleByteDoubleByteWidth?: boolean;
  /** §17.15.3.1 `w:compat/w:adjustLineHeightInTable` — apply the section
   *  document-grid line pitch to text in table cells. */
  adjustLineHeightInTable?: boolean;
  /** §17.15.3.8 `w:compat/w:ulTrailSpace` — underline trailing spaces. */
  ulTrailSpace?: boolean;
  /** §17.15.3.5 `w:compat/w:doNotExpandShiftReturn` — leave a line that ends
   * with a manual line break unjustified. */
  doNotExpandShiftReturn?: boolean;
  /** `w:compat/w:compatSetting[@w:name="compatibilityMode"]` (Word URI) — the
   *  Word version whose layout rules the document uses (for example 14, 15). */
  compatibilityMode?: number;
}

export interface DocRevision {
  /** "insertion" | "deletion" | "moveFrom" | "moveTo" */
  kind: 'insertion' | 'deletion' | 'moveFrom' | 'moveTo' | string;
  /** Required ECMA-376 §17.13.5 revision identifier (`@w:id`), when valid. */
  id?: string;
  author?: string;
  /** ISO-8601 timestamp */
  date?: string;
  text: string;
}

export interface DocComment {
  id: string;
  author?: string;
  initials?: string;
  date?: string;
  text: string;
  /** `w15:commentEx@paraIdParent` (the commentsExtended extension part)
   *  resolved to the parent comment's `id` — present when this comment is a
   *  reply in a thread. Absent for top-level comments and for documents
   *  without `word/commentsExtended.xml`. */
  parentId?: string;
  /** `w15:commentEx@done` (the commentsExtended extension part) — `true` when
   *  the thread is marked resolved. Absent when the document ships no
   *  commentsExtended entry for this comment. */
  resolved?: boolean;
  /** Per-paragraph plain text of the comment body, in document order (one
   *  entry per `<w:p>`, empty string for an empty paragraph). {@link text} is
   *  the historical flattened join of the same content. */
  paragraphs?: string[];
}

/** One comment-anchor boundary inside a paragraph (ECMA-376 §17.13.4).
 *  `commentRangeStart` (§17.13.4.4) / `commentRangeEnd` (§17.13.4.3) delimit
 *  the annotated text; `commentReference` (§17.13.4.5) marks the anchor run.
 *  Marks are zero-width metadata — they produce no painted run and do not
 *  alter measured width, line breaking, or paint geometry. The parser may
 *  preserve a run boundary so the authored position remains addressable. */
export interface DocxCommentMark {
  /** `@w:id` linking the mark to its {@link DocComment}. */
  id: string;
  /** "rangeStart" | "rangeEnd" | "reference" */
  kind: 'rangeStart' | 'rangeEnd' | 'reference' | string;
  /** Boundary position: the mark sits immediately BEFORE
   *  `paragraph.runs[runIndex]` (equal to `runs.length` when the mark closes
   *  the paragraph). */
  runIndex: number;
}

export interface DocNote {
  id: string;
  /** ECMA-376 §17.11.2 / §17.11.10 — the note's block-level content
   *  (paragraphs / nested tables), parsed with the document's styles +
   *  numbering. The leading run is the `<w:footnoteRef/>` auto-number marker
   *  (carries a {@link DocxTextRun.noteRef}). Use {@link noteText} to extract
   *  the plain-text body without the marker. */
  content: BodyElement[];
}

/** Flatten a footnote/endnote's content to its plain-text body, excluding the
 *  auto-number reference marker. Convenience for data-only consumers
 *  (the renderer draws {@link DocNote.content} directly). */
export function noteText(note: DocNote): string {
  const parts: string[] = [];
  for (const el of note.content) {
    if (el.type !== 'paragraph') continue;
    let s = '';
    for (const run of (el as DocParagraph).runs) {
      if (run.type === 'text' && !(run as DocxTextRun).noteRef) {
        s += (run as DocxTextRun).text;
      }
    }
    s = s.trim();
    if (s) parts.push(s);
  }
  return parts.join(' ');
}

export interface HeadersFooters {
  default: HeaderFooter | null;
  first: HeaderFooter | null;
  even: HeaderFooter | null;
}

export interface HeaderFooter {
  body: BodyElement[];
}

/** ECMA-376 §17.6.12 `<w:pgNumType>` — a section's page-numbering settings.
 *  Mirrors the Rust `PageNumType`. Only the two attributes that change the
 *  DISPLAYED page number are carried:
 *  - `start` — the number shown on the FIRST page of the section (§17.6.12);
 *    absent ⇒ numbering continues from the previous section's highest number.
 *    Kept as a possibly-zero / possibly-negative integer; zero is valid source
 *    markup.
 *  - `fmt` — the ST_NumberFormat (§17.18.59) for the section's page numbers
 *    (decimal / upperRoman / lowerLetter / …); absent ⇒ decimal.
 *  `chapStyle`/`chapSep` (chapter-prefixed numbering) are out of scope for this
 *  pass and never surfaced. Field names match the Rust `PageNumType` serialization
 *  (`start`, `fmt`). */
export interface PageNumType {
  start?: number;
  fmt?: string;
}

/** ECMA-376 §17.6.10 `<w:pgBorders>` — page borders drawn around each page of a
 *  section. Mirrors the Rust `PageBorders`. Each edge is a CT_Border (§17.18.4);
 *  the container carries the placement globals. Absent on {@link SectionProps}
 *  (`pageBorders` undefined) ⇒ no page border (the common case). Art borders
 *  (§17.18.2 decorative-image styles) are unsupported — retained Canvas paint
 *  draws only the standard line styles (single/double/dashed/dotted/thick/…). */
export interface PageBorders {
  /** `@w:offsetFrom` (§17.18.63): "page" ⇒ each edge's `space` is from the PAGE
   *  edge; "text" (the default) ⇒ from the text margin. */
  offsetFrom: string;
  /** `@w:display` (§17.18.62): "allPages" (default) | "firstPage" |
   *  "notFirstPage" — which physical pages of the section show the border. */
  display: string;
  /** `@w:zOrder` (§17.18.64): "front" (default; over text) | "back" (under). */
  zOrder: string;
  top?: PageBorderEdge;
  bottom?: PageBorderEdge;
  left?: PageBorderEdge;
  right?: PageBorderEdge;
}

/** ECMA-376 §17.18.4 CT_Border for one edge of `<w:pgBorders>`. Mirrors the Rust
 *  `PageBorderEdge`. Same shape as a paragraph border edge. */
export interface PageBorderEdge {
  /** `@w:val` — ST_Border line style ("single" | "double" | "dashed" | …). */
  style: string;
  /** `@w:color` hex 6, or absent for "auto" (renderer defaults to black). */
  color?: string;
  /** `@w:sz` in pt (eighths of a point ÷ 8). */
  width: number;
  /** `@w:space` in pt — a POINT measure (§17.18.68, 0–31) for page borders, NOT
   *  twips — the inset from the `offsetFrom` reference. */
  space: number;
}

/** ECMA-376 §17.6.8 `<w:lnNumType>` — line numbering for a section. Mirrors the
 *  Rust `LineNumbering`. A number is drawn in the left margin of each body line
 *  whose count is a multiple of `countBy`. Absent on {@link SectionProps}
 *  (`lineNumbering` undefined) ⇒ line numbering off. */
export interface LineNumbering {
  /** `@w:countBy` — only lines whose number is a multiple of this display a
   *  number. Never 0 (absent or 0 ⇒ the whole struct is absent per §17.6.8). */
  countBy: number;
  /** `@w:start` — the starting number after each restart. Default 1. */
  start: number;
  /** `@w:distance` in pt (twips ÷ 20) — gap between the text margin and the
   *  number glyphs. Absent ⇒ implementation-defined (renderer uses a default). */
  distance?: number;
  /** `@w:restart` (§17.18.47): "newPage" (default) | "newSection" |
   *  "continuous" — when the counter resets to `start`. */
  restart: string;
}

/** ECMA-376 §17.6.13 `<w:pgSz>` + §17.6.11 `<w:pgMar>` — a section's page
 *  geometry: page size + margins + header/footer distances (pt). Mirrors the Rust
 *  `SectionGeom`. Carried on a {@link BodyElement} `sectionBreak` arm (`geom`) so a
 *  mid-body section keeps its own page size; the FINAL section's geometry lives on
 *  {@link DocxDocumentModel.section}. Canonical layout retains the resolved page
 *  box on each physical page. `orient` is omitted because the parsed landscape
 *  geometry already carries the resolved width and height.
 *
 *  ⚠ Spread over the body-level {@link SectionProps} in `renderDocumentToCanvas`
 *  (`{ ...doc.section, ...pageGeom }`): only add per-section PAGE-BOX fields that
 *  exist on `SectionProps` with the same name and semantics — an optional field
 *  colliding with a non-geometry `SectionProps` name would silently override the
 *  body-level value the renderer promises to preserve. */
export interface SectionGeom {
  pageWidth: number;   // pt
  pageHeight: number;  // pt
  /** §17.6.11 — top/bottom MAY be negative (ST_SignedTwipsMeasure); keep the sign. */
  marginTop: number;
  marginRight: number;
  marginBottom: number;
  marginLeft: number;
  headerDistance: number;
  footerDistance: number;
}

export interface SectionProps {
  pageWidth: number;   // pt
  pageHeight: number;  // pt
  // ECMA-376 §17.6.11 — top/bottom are ST_SignedTwipsMeasure (§17.18.81) and MAY be
  // negative (the body is then measured |margin| from the page edge and overlaps the
  // header/footer). Keep the SIGN here: header/footerOverflowPt need it to decide
  // overlap-vs-reserve. The renderer's bodyMarginInsetPt derives the body inset (|margin|).
  // Do NOT Math.abs at the parser or overflow sites. left/right are ST_TwipsMeasure (unsigned).
  marginTop: number;   // pt — signed (§17.6.11)
  marginRight: number;
  marginBottom: number; // pt — signed (§17.6.11)
  marginLeft: number;
  headerDistance: number;   // pt — top of page to header
  footerDistance: number;   // pt — bottom of page to footer
  titlePage: boolean;
  evenAndOddHeaders: boolean;
  /** ECMA-376 §17.6.22 ST_SectionMark — the body (final) section's `<w:type>`
   *  start type ("continuous" | "nextPage" | "oddPage" | "evenPage"). Governs
   *  how the last section begins relative to the previous one; consumed by the
   *  paginator at the boundary INTO the final section. Absent ⇒ "nextPage" (the
   *  spec default). Non-final sections carry their start type on their own
   *  SectionBreak marker. */
  sectionStart?: string | null;
  /** ECMA-376 §17.6.20 `<w:textDirection w:val>` — the section's flow direction,
   *  using the Transitional ST_TextDirection enum (Part 4 §14.11.7:
   *  `lrTb`|`tbRl`|`btLr`|`lrTbV`|`tbLrV`|`tbRlV`), NOT the Part 1 §17.18.93
   *  Strict set. Absent / `null` ⇒ "lrTb" (horizontal, left→right / top→bottom,
   *  the default). `"tbRl"` = vertical Japanese (glyphs stack top→bottom, lines
   *  advance right→left); the renderer (see `isVerticalSection`) lays the page out
   *  horizontally and rotates it +90° at paint for the vertical values
   *  (`tbRl`/`tbRlV`/`tbLrV`), keeping CJK glyphs upright and Latin sideways. Only
   *  a non-default value is emitted by the parser, so horizontal documents keep
   *  byte-identical rendering. */
  textDirection?: string | null;
  /** ECMA-376 §17.6.5 w:docGrid/@w:type — "default" | "lines" | "linesAndChars" | "snapToChars". */
  docGridType?: string | null;
  /** ECMA-376 §17.6.5 w:docGrid/@w:linePitch in pt. When docGridType is "lines" or
   *  "linesAndChars", auto line spacing multiplies against this pitch instead of
   *  the font's natural line height. */
  docGridLinePitch?: number | null;
  /** ECMA-376 §17.6.5 w:docGrid/@w:charSpace (ST_DecimalNumber, signed), in
   *  1/4096ths of a point (not twips). `linesAndChars` adds the resulting pitch
   *  to every character. Negative values tighten. */
  docGridCharSpace?: number | null;
  /** ECMA-376 §17.6.4 `<w:cols>` — newspaper-style multi-column layout. `null`
   *  (or absent) ⇒ single full-width column (unchanged behavior). When present,
   *  body text flows top-to-bottom through `count` columns (newspaper fill);
   *  see {@link computeColumns}. */
  columns?: ColumnsSpec | null;
  /** ECMA-376 §17.6.12 `<w:pgNumType>` — the body (final) section's page-numbering
   *  settings (start / fmt). `null`/absent ⇒ numbering continues; decimal. The
   *  renderer resolves the displayed page number per physical page from this plus
   *  the per-section `SectionBreak.pageNumType` markers. */
  pageNumType?: PageNumType | null;
  /** ECMA-376 §17.6.10 `<w:pgBorders>` — page borders for this section.
   *  `null`/absent ⇒ no page border (the common case). */
  pageBorders?: PageBorders | null;
  /** ECMA-376 §17.6.8 `<w:lnNumType>` — line numbering for this section.
   *  `null`/absent ⇒ line numbering off. */
  lineNumbering?: LineNumbering | null;
  /** ECMA-376 §17.6.23 `<w:vAlign w:val>` — body vertical alignment between the
   *  top/bottom margins ("top" | "center" | "both" | "bottom"). `null`/absent ⇒
   *  "top" (body flows from the top margin unchanged). "both" (vertical
   *  justification) is parsed but rendered as "top" until distribution is
   *  implemented (see renderer note). */
  vAlign?: string | null;
}

/** ECMA-376 §17.6.4 `<w:cols>` — the section's multi-column configuration. */
export interface ColumnsSpec {
  /** `@w:num` — number of columns (>= 2 when emitted). */
  count: number;
  /** `@w:space` in pt — inter-column gap for equal-width columns (default 36pt
   *  = 720 twips per the spec). */
  spacePt: number;
  /** `@w:equalWidth` (default true) — all columns share one width + `spacePt`.
   *  When false, `cols` carries explicit per-column geometry. */
  equalWidth: boolean;
  /** `@w:sep` — draw vertical separator rules between columns. */
  sep: boolean;
  /** Per-column `<w:col>` entries (width + trailing space, pt). Empty when
   *  `equalWidth` is true. */
  cols: ColSpec[];
}

/** ECMA-376 §17.6.3 `<w:col>` — one column's width and trailing space (pt). */
export interface ColSpec {
  widthPt: number;
  spacePt: number;
}

/** ECMA-376 §17.6.4 — a single newspaper column resolved to its page-absolute
 *  left edge (`xPt`) and text width (`wPt`), in pt. Produced by `computeColumns`
 *  (in the renderer) from a section's {@link ColumnsSpec} + the page geometry. */
export interface ColumnGeom {
  xPt: number;
  wPt: number;
}

export type BodyElement =
  | { type: 'paragraph' } & DocParagraph
  | { type: 'table' } & DocTable
  | {
      type: 'pageBreak';
      /** Parser provenance. Missing on older wire data; absence is not authored intent. */
      origin?: 'authored' | 'coverPageSynthetic';
      parity?: 'odd' | 'even';
      /** The hard break followed visible content in the same source paragraph. */
      sameParagraphAsPrevious?: boolean;
    }
  /** ECMA-376 §17.3.1.20 `<w:br w:type="column"/>` — force the following content
   *  into the next newspaper column (or the next page's first column when
   *  already in the last column). Hoisted to the body level by the parser. */
  | { type: 'columnBreak' }
  /** ECMA-376 §17.6.x — a section boundary in the body. A `<w:sectPr>` carried in
   *  a paragraph's `pPr` (or a loose mid-body one) defines the section that ENDS
   *  here; the FINAL section's settings live on {@link DocxDocumentModel.section}.
   *  `columns` is the ENDING section's `<w:cols>` (§17.6.4; absent ⇒ single
   *  full-width column — the spec default for `@w:num` 1). `kind` is the
   *  ST_SectionMark (§17.18.77) for the section ending here:
   *  "continuous" (same page), "nextPage" (default; page break), "oddPage" /
   *  "evenPage" (displayed parity). Facing pages may require an empty page
   *  before any of these page breaks. The paginator switches its active
   *  newspaper-column geometry per section at each marker — fixing the regression
   *  where every section inherited the body-level section's columns.
   *
   *  `headers`/`footers` carry the ENDING section's resolved (§17.10.1-inherited)
   *  header/footer set, and `titlePage` its own `<w:titlePg>` flag, so the renderer
   *  can pick the active section's header/footer per page (mirroring how `columns`
   *  drives per-section column geometry). The body-level (final) section's sets
   *  live on {@link DocxDocumentModel.section}/`.headers`/`.footers` instead. */
  | {
      type: 'sectionBreak';
      kind: 'continuous' | 'nextPage' | 'oddPage' | 'evenPage' | string;
      columns?: ColumnsSpec | null;
      headers?: HeadersFooters;
      footers?: HeadersFooters;
      titlePage?: boolean;
      /** ECMA-376 §17.6.13 / §17.6.11 — this ENDING section's page geometry
       *  (size + margins). Absent when the sectPr inherits both pgSz and pgMar
       *  (the renderer then falls back to the body-level section geometry). */
      geom?: SectionGeom;
      /** ECMA-376 §17.6.12 `<w:pgNumType>` — this ENDING section's page-numbering
       *  settings (start / fmt). Absent ⇒ numbering continues; decimal. Carried
       *  separately from `geom` because a section may inherit its geometry yet
       *  still restart / re-format its page numbers. */
      pageNumType?: PageNumType | null;
      /** ECMA-376 §17.6.20 `<w:textDirection w:val>` — this ENDING section's
       *  flow direction (TRANSITIONAL ST_TextDirection, same enum and semantics
       *  as {@link SectionProps.textDirection}), so a vertical (tbRl/btLr)
       *  non-final section can coexist with a horizontal final section (issue
       *  #1000). Absent ⇒ horizontal ("lrTb" is collapsed by the parser).
       *  Carried separately from `geom` (like `pageNumType`) because a section
       *  may inherit its page geometry yet still set its own flow direction. */
      textDirection?: string | null;
    };


export interface DocParagraph {
  /** ECMA-376 §17.3.1.20 `w:outlineLvl` (direct or style-inherited), 0-based;
   *  absent for paragraphs outside the document outline. */
  outlineLevel?: number;
  /**
   * Authored `w14:paraId` for the source paragraph, preserved verbatim and
   * absent when the source paragraph does not carry that identifier.
   */
  paragraphId?: string;
  /**
   * ECMA-376 §17.18.44 ST_Jc. Renderer honors left, start, center, right, end,
   * both, distribute. Other values (kashida variants, numTab, thaiDistribute)
   * are treated as start-aligned.
   */
  alignment:
    | 'left' | 'start'
    | 'center'
    | 'right' | 'end'
    | 'justify' | 'both'
    | 'distribute'
    // §17.18.44 Arabic kashida + Thai justification variants — mapped onto the
    // existing justify/distribute slack kernel (see bidi-line `resolveAlignEdge`).
    | 'lowKashida' | 'mediumKashida' | 'highKashida'
    | 'thaiDistribute'
    | string;
  indentLeft: number;   // pt
  indentRight: number;  // pt
  indentFirst: number;  // pt
  spaceBefore: number;  // pt
  spaceAfter: number;   // pt
  /** §17.3.1.33 automatic margin flags resolved through paragraph styles. */
  beforeAutospacing?: boolean;
  afterAutospacing?: boolean;
  lineSpacing: LineSpacing | null;
  numbering: NumberingInfo | null;
  tabStops: TabStop[];
  runs: DocRun[];
  /**
   * ECMA-376 §17.13.6.2 `<w:bookmarkStart w:name>` — names of the bookmarks that
   * start within (or at the head of) this paragraph, in document order. A
   * `<w:hyperlink w:anchor="X">` internal link (§17.16.23) targets the paragraph
   * whose `bookmarks` contains `"X"`; {@link buildBookmarkPageMap} turns these
   * into a `bookmarkName → pageIndex` map after pagination. Absent (`undefined`)
   * for the common paragraph that anchors nothing.
   */
  bookmarks?: string[];
  /**
   * ECMA-376 §17.13.4 comment-anchor boundaries inside this paragraph, in
   * document order. Absent (`undefined`) for the common paragraph that
   * anchors no comment.
   */
  commentMarks?: DocxCommentMark[];
  /** Paragraph background hex color (w:shd fill) */
  shading?: string | null;
  /** Force a page break before this paragraph (w:pageBreakBefore) */
  pageBreakBefore?: boolean;
  /** ECMA-376 §17.3.1.9 `<w:contextualSpacing>` — between adjacent same-style
   *  paragraphs, `word-contextual-spacing-per-side` drops the toggling
   *  paragraph's own contribution to the collapsed inter-paragraph gap. */
  contextualSpacing?: boolean;
  /** Keep paragraph on same page as the next paragraph (w:keepNext) */
  keepNext?: boolean;
  /** Keep all lines of this paragraph on the same page (w:keepLines) */
  keepLines?: boolean;
  /** ECMA-376 §17.3.1.29 + §17.3.2.41 — the paragraph MARK's resolved `w:vanish`
   *  (hidden text). An inkless paragraph whose mark is vanished collapses to zero
   *  height in the normal/print view (hidden-text off), the same way the parser
   *  strips hidden runs; the paginator drops it whole. Absent = mark is visible. */
  markVanish?: boolean;
  /** Widow/orphan control (w:widowControl). ECMA-376 default is true. */
  widowControl?: boolean;
  /** ECMA-376 §17.3.1.21 `<w:overflowPunct>` — permit one trailing
   *  punctuation character beyond paragraph indents/margins. Omission is true. */
  overflowPunct?: boolean;
  /** ECMA-376 §17.3.1.43 `<w:topLinePunct>` after the style cascade;
   *  present only when on. */
  topLinePunct?: boolean;
  /** ECMA-376 §17.3.1.45 `<w:wordWrap>` after the style cascade; present only
   *  when disabled (`false`). Omission means the default, on. */
  wordWrap?: boolean;
  /** ECMA-376 §17.3.1.16 after the style cascade; retained only when false.
   * Used to exclude off paragraphs from the observed ON hanging policy.
   * General paragraph-off line breaking remains unsupported (#2079). */
  kinsoku?: boolean;
  /** This paragraph piece ends at a page or column break of its source
   *  paragraph (§17.3.3.1), split off into a body-level break; present only
   *  when true. */
  endsAtHardBreak?: boolean;
  /** This paragraph piece continues the source paragraph of the previous
   *  paragraph piece: the parser split one authored paragraph at a page or
   *  column break (§17.3.3.1) and this is not its first piece; present only
   *  when true. */
  continuesParagraph?: boolean;
  /** ECMA-376 §17.3.1.2 `<w:autoSpaceDE>` after the style cascade; present
   *  only when disabled (`false`). Omission means the spec default, on. */
  autoSpaceDE?: boolean;
  /** ECMA-376 §17.3.1.3 `<w:autoSpaceDN>`, with the same encoding. */
  autoSpaceDN?: boolean;
  /** ECMA-376 §17.3.1.1 `<w:adjustRightInd>` — permit automatic right-indent
   *  adjustment when a document grid is active. Absent means true after the
   *  paragraph style hierarchy and specification default are resolved. */
  adjustRightInd?: boolean;
  /** Paragraph borders (w:pBdr) */
  borders?: ParagraphBorders | null;
  /** Style ID of the applied paragraph style */
  styleId?: string | null;
  /** Default font size (pt) inherited from style + direct pPr/rPr. Falls back to 10pt. */
  defaultFontSize?: number;
  /** Default font family resolved from the style chain. Used to size empty
   *  paragraphs (no runs) with the intended font's line metrics. */
  defaultFontFamily?: string | null;
  /** Default East Asian font family resolved from the style chain. Empty /
   *  anchor-only paragraph marks in East Asian documents use this axis for line
   *  metrics instead of the ASCII fallback. */
  defaultFontFamilyEastAsia?: string | null;
  /** ECMA-376 §17.3.1.29 — the paragraph mark run's resolved `w:color` (direct
   *  pPr/rPr → pStyle chain → docDefaults; hex 6 without `#`, lowercased; an
   *  explicit `auto` surfaces as absent, §17.3.2.6). Compatibility rule
   *  `word-numbering-marker-paragraph-mark-fallback` uses this when §17.9.24
   *  leaves {@link NumberingInfo.color} absent. */
  paragraphMarkColor?: string | null;
  /**
   * ECMA-376 §17.3.1.6 `<w:bidi>` — right-to-left paragraph. `true` = RTL,
   * `false` = explicitly LTR, absent = unspecified (inherit). The renderer uses
   * this as the paragraph base direction: it seeds the UAX#9 reordering pass
   * (`computeLineVisualOrder`), swaps the left/right indents, resolves the
   * `w:jc` start/end edges (`resolveAlignEdge`), and lays out lines from the
   * right.
   */
  bidi?: boolean;
  /**
   * ECMA-376 §17.3.1.32 `<w:snapToGrid>` — when `false`, this paragraph opts out
   * of the section's document grid (`w:docGrid`): its lines use natural font
   * metrics / the line-spacing multiplier directly instead of snapping to the
   * grid pitch. `undefined` = inherit (default on). Set on Word's "Footnote
   * Text" style, so footnote bodies use compact natural line height.
   */
  snapToGrid?: boolean;
  /**
   * ECMA-376 §17.3.1.11 `<w:framePr>` — text-frame / drop-cap properties.
   * Present ⇒ this paragraph is part of a text frame; the renderer positions it
   * as a frame (drop cap or generic frame) and registers a wrap exclusion so
   * following body text flows around it. Absent ⇒ ordinary in-flow paragraph.
   */
  framePr?: FramePr;
}

/**
 * ECMA-376 §17.3.1.11 `<w:framePr>` — text-frame / drop-cap properties.
 *
 * Lengths are pt (parser converts from twips). Per the spec, `x`/`y` are
 * ignored when `xAlign`/`yAlign` are set, and for a drop cap `y`/`yAlign` are
 * ignored entirely while `lines` drives the height. `w`/`h`/`x`/`y` are
 * `undefined` when the attribute was absent (distinct from an explicit 0).
 */
export interface FramePr {
  /** ST_DropCap (§17.18.20): 'none' | 'drop' | 'margin'. Default 'none'. */
  dropCap: 'none' | 'drop' | 'margin' | string;
  /** §17.3.1.11 `lines` — drop-cap vertical height in anchor lines. Default 1. */
  lines: number;
  /** ST_Wrap (§17.18.104): 'around'|'auto'|'none'|'notBeside'|'through'|'tight'. Default 'around'. */
  wrap: 'around' | 'auto' | 'none' | 'notBeside' | 'through' | 'tight' | string;
  /** ST_HAnchor (§17.18.35): 'text'(=column) | 'margin' | 'page'. Default 'page'. */
  hAnchor: 'text' | 'margin' | 'page' | string;
  /** ST_VAnchor (§17.18.100): 'text' | 'margin' | 'page'. Default 'page'. */
  vAnchor: 'text' | 'margin' | 'page' | string;
  /** ST_HeightRule (§17.18.37): 'auto' | 'atLeast' | 'exact'. Default 'auto'. */
  hRule: 'auto' | 'atLeast' | 'exact' | string;
  /** hSpace — min wrap padding L/R when wrap='around' (pt). Default 0. */
  hSpace: number;
  /** vSpace — min wrap padding top/bottom (pt). Default 0. */
  vSpace: number;
  /** w — exact frame width (pt). Absent ⇒ auto (max content line width). */
  w?: number;
  /** h — frame height (pt). Meaning gated by hRule. Absent ⇒ auto. */
  h?: number;
  /** x — absolute horizontal offset from hAnchor (pt). Ignored when xAlign set. */
  x?: number;
  /** y — absolute vertical offset from vAnchor (pt). Ignored when yAlign set / drop cap. */
  y?: number;
  /** ST_XAlign (§22.9.2.18): 'left'|'center'|'right'|'inside'|'outside'. Supersedes x. */
  xAlign?: 'left' | 'center' | 'right' | 'inside' | 'outside' | string;
  /** ST_YAlign (§22.9.2.20): 'inline'|'top'|'center'|'bottom'|'inside'|'outside'. Supersedes y. */
  yAlign?: 'inline' | 'top' | 'center' | 'bottom' | 'inside' | 'outside' | string;
}

/** Absent edges are omitted from the parser JSON. */
export interface ParagraphBorders {
  top?: ParaBorderEdge | null;
  bottom?: ParaBorderEdge | null;
  left?: ParaBorderEdge | null;
  right?: ParaBorderEdge | null;
  between?: ParaBorderEdge | null;
}

export interface ParaBorderEdge {
  style: string;
  color: string | null;
  /** pt (sz / 8) */
  width: number;
  /** pt spacing between border and text */
  space: number;
}

/** ECMA-376 §17.3.2.4 `<w:bdr>` — a run-level border drawn as a box around the
 *  run's text. Parallel to {@link ParaBorderEdge} but applies per run. */
export interface DocxRunBorder {
  /** "single" | "double" | "dashed" | ... (w:bdr/@w:val) */
  style: string;
  /** hex 6-char, or null for automatic (renderer falls back to text color) */
  color?: string | null;
  /** pt (sz / 8) */
  width: number;
  /** pt spacing between the border and the run text (w:space) */
  space: number;
}

export interface TabStop {
  /** tab stop position in pt (from the left of paragraph content area) */
  pos: number;
  /** ECMA-376 ST_TabJc. `num` is the list tab between a numbering marker and
   * paragraph contents; start/end are logical-direction aliases. */
  alignment: 'left' | 'start' | 'center' | 'right' | 'end' | 'decimal' | 'bar' | 'clear' | 'num';
  leader: 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
}

export interface LineSpacing {
  value: number;   // multiplier (auto) or pt (exact/atLeast)
  rule: 'auto' | 'exact' | 'atLeast';
  /** True when `w:spacing/@w:line` was set on the paragraph's own pPr or on a
   *  named style (not inherited solely from docDefault). Per ECMA-376 §17.6.5,
   *  an inherited-only paragraph in a docGrid section snaps to one grid pitch
   *  per line, ignoring the multiplier. Defaults to false on JSON parse. */
  explicit?: boolean;
}

export interface NumberingInfo {
  numId: number;
  /** @internal ECMA-376 §17.9.15 abstractNumId the numId references: numIds sharing
   *  one abstract definition form one list (shared counters). Absent when
   *  the numId has no abstract reference. */
  abstractNumId?: number;
  level: number;
  format: string;
  text: string;       // resolved bullet text, e.g. "1." or "•"
  indentLeft: number; // pt
  tab: number;        // pt
  /** ECMA-376 §17.9.28 `<w:suff>` — "tab" (default) | "space" | "nothing".
   *  Where body text starts after the marker on the first line. */
  suff: string;
  /** ECMA-376 §17.9.8 `<w:lvlJc>` — marker justification: "left" (default) |
   *  "right" (period-aligned numerals: marker RIGHT edge at the hanging-indent
   *  position) | "center". The renderer offsets the marker draw accordingly.
   *  Always emitted by the parser; optional here so hand-built fixtures may omit
   *  it (the renderer treats absent as "left"). */
  jc?: string;
  /** ECMA-376 §17.3.2.26 ascii axis for the marker glyph, resolved through the
   *  level's `rPr` (§17.9.24) plus compatibility rule
   *  `word-numbering-marker-paragraph-mark-fallback`. The
   *  renderer draws Latin marker chars (e.g. a decimal "1") with this family, so
   *  a heading whose ascii=Times renders its auto-number in Times (serif) even
   *  when eastAsia=Gothic. Absent ⇒ the renderer falls back to its default. */
  fontFamily?: string | null;
  /** ECMA-376 §17.3.2.26 eastAsia axis for the marker glyph (same resolution as
   *  {@link NumberingInfo.fontFamily}). The renderer draws CJK marker chars with
   *  this family. Absent ⇒ the renderer falls back to
   *  {@link NumberingInfo.fontFamily}. */
  fontFamilyEastAsia?: string | null;
  /** ECMA-376 §17.9.24 — the numbering level rPr's `w:color` (hex 6 without
   *  `#`, lowercased). Colors the marker glyph only, never the paragraph's
   *  runs. Absent ⇒ the renderer falls back to
   *  {@link DocParagraph.paragraphMarkColor} under compatibility rule
   *  `word-numbering-marker-paragraph-mark-fallback`, then to its default ink.
   *  §17.3.1.29 defines the
   *  mark properties but not that fallback. An explicit `w:val="auto"` is
   *  absent here + {@link colorAuto}. */
  color?: string | null;
  /** ECMA-376 §17.3.2.6 / ST_HexColorAuto (§17.18.39) — true when the level
   *  rPr carries an EXPLICIT `w:color w:val="auto"`. Auto names no concrete
   *  color but is not "unset": it breaks the paragraph-mark fallback, so the
   *  marker draws the automatic (default) ink instead of
   *  {@link DocParagraph.paragraphMarkColor}. */
  colorAuto?: boolean;
  /** ECMA-376 §17.9.9/§17.9.20 — when the level uses a `<w:lvlPicBulletId>`,
   *  the marker is this image (zip path, e.g. `word/media/image1.gif`), drawn in
   *  place of {@link NumberingInfo.text}. Absent ⇒ ordinary text/glyph marker. */
  picBulletImagePath?: string;
  /** MIME type of {@link NumberingInfo.picBulletImagePath} (e.g. `image/gif`). */
  picBulletMimeType?: string;
  /** Picture-bullet marker width in pt (from the `<v:shape style="width">`). */
  picBulletWidthPt?: number;
  /** Picture-bullet marker height in pt (from the `<v:shape style="height">`). */
  picBulletHeightPt?: number;
  /** Carrier transforms painted within the resolved marker box. They do not
   *  determine its size or the font governing native AUTO sizing. */
  picBulletTransform?: Pick<ImageRun, 'srcRect' | 'rotation' | 'flipH' | 'flipV'>;
}

/** ECMA-376 §17.18.3 ST_BrClear: where a text-wrapping break (§17.3.3.1)
 *  restarts on a line a floating object interrupts. Absent is `none`, the
 *  ordinary break. */
export type BreakClear = 'left' | 'right' | 'all';

/** Parser-private facts of a break run, carried on the wire beside the
 *  public `DocRun` break (not part of the public model): layout input only. */
export interface BreakRunLayoutFacts {
  /** §17.3.3.1 `w:br@w:clear`. */
  readonly clear?: BreakClear;
  /** The break's own run font and raise (WORD_TRAILING_BREAK_LINE_HEIGHT). The DOCX
   *  parser leaves it out where the text directly before the break has the
   *  same, and other readers may leave it out. */
  readonly fontFacts?: Partial<DocxTextRun>;
}

type DocRunContent =
  | { type: 'text' } & DocxTextRun
  | { type: 'anchorHost' } & AnchorHostMetrics
  | { type: 'image' } & ImageRun
  | { type: 'chart' } & ChartRun
  | { type: 'break'; breakType: 'line' | 'page' | 'column' }
  | { type: 'field' } & FieldRun
  | { type: 'shape' } & ShapeRun
  | { type: 'math'; nodes: MathNode[]; display: boolean; fontSize: number; jc?: string }
  | { type: 'ptab' } & PTabRun;

/** One authored inline occurrence. Revision provenance applies to every run
 * kind because §17.13.5 containers wrap CT_R content, not only text nodes. */
export type DocRun = DocRunContent & { revision?: RunRevision };

/** ECMA-376 §21.2 — a DrawingML chart embedded in the run flow via
 *  `<w:drawing><wp:inline|wp:anchor>…<a:graphicData uri=".../chart"><c:chart r:id>`.
 *  Mirrors the Rust `ChartRun`. `chart` is the shared {@link ChartModel} the
 *  core `renderChart` consumes (identical to what pptx/xlsx pass), so a docx
 *  chart draws at the same quality through the same code path. `widthPt`/
 *  `heightPt` are the `<wp:extent>` natural size. An inline chart flows as an
 *  inline box of that size; anchor acquisition retains an anchored chart
 *  (§20.4.2.3) at its resolved page box while contributing wrap exclusions
 *  when required — all paint paths use `renderChart`. */
export interface ChartRun {
  /** Authored ECMA-376 §20.4.2.6 `wp:effectExtent` of an inline chart,
   *  [left, top, right, bottom] in pt. Chart line-box reservation currently
   *  keeps wp:extent; effect-extent reservation is not implemented. */
  inlineEffectExtent?: [number, number, number, number];
  chart: ChartModel;
  widthPt: number;
  heightPt: number;
  /** true = `<wp:anchor>` (absolute page position, drawn by the anchor path);
   *  false = `<wp:inline>` (flows with text). */
  anchor: boolean;
  anchorXPt?: number;
  anchorYPt?: number;
  anchorXFromMargin?: boolean;
  anchorYFromPara?: boolean;
  /**
   * Wrap mode for anchored charts (ECMA-376 §20.4.2.16/.17):
   *   "square" | "topAndBottom" | "none" | "tight" | "through"
   * Inline charts and undetermined cases leave this undefined. The renderer
   * treats "tight" and "through" as "square", matching anchored images.
   */
  wrapMode?: string;
  /** Padding top (pt). Anchor-only (ECMA-376 §20.4.2.16/.17). */
  distTop?: number;
  /** Padding bottom (pt). Anchor-only (ECMA-376 §20.4.2.16/.17). */
  distBottom?: number;
  /** Padding left (pt). Anchor-only (ECMA-376 §20.4.2.16/.17). */
  distLeft?: number;
  /** Padding right (pt). Anchor-only (ECMA-376 §20.4.2.16/.17). */
  distRight?: number;
  /** wrapText attribute: "bothSides" | "left" | "right" | "largest". */
  wrapSide?: string;
  /**
   * ECMA-376 §20.4.2.3 `wp:anchor/@allowOverlap`. The parser omits this
   * field when true, so renderers must read it as `allowOverlap ?? true`.
   */
  allowOverlap?: boolean;
  /** ECMA-376 §20.4.3.1 wp:align horizontal: "left" | "center" | "right" |
   *  "inside" | "outside". */
  anchorXAlign?: string | null;
  /** Vertical equivalent of anchorXAlign: "top" | "center" | "bottom". */
  anchorYAlign?: string | null;
  /**
   * ECMA-376 §20.4.3.2 `<wp:positionH/@relativeFrom>` / §20.4.3.5
   * `<wp:positionV/@relativeFrom>` — the raw anchor placement containers.
   */
  anchorXRelativeFrom?: string | null;
  anchorYRelativeFrom?: string | null;
}

/** ECMA-376 §17.3.3.23 `<w:ptab>` — an absolute-position tab. Advances to a
 *  position derived from {@link PTabRun.alignment} and {@link PTabRun.relativeTo},
 *  independent of the paragraph's custom tab stops / default-tab interval. */
export interface PTabRun {
  /** ST_PTabAlignment (§17.18.71): where on the line the tab lands, and how the
   *  following text aligns to it. */
  alignment: 'left' | 'center' | 'right';
  /** ST_PTabRelativeTo (§17.18.73): the base the position is measured from —
   *  the text margins or the paragraph indents. */
  relativeTo: 'margin' | 'indent';
  /** ST_PTabLeader (§17.18.72): the character repeated to fill the tab gap. */
  leader: 'none' | 'dot' | 'hyphen' | 'underscore' | 'middleDot';
  /** Resolved run font size (pt) — matches the surrounding text's leader/gap. */
  fontSize: number;
}

export type PathCmd =
  | { cmd: 'moveTo'; x: number; y: number }
  | { cmd: 'lineTo'; x: number; y: number }
  | { cmd: 'cubicBezTo'; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { cmd: 'quadBezTo'; x1: number; y1: number; x: number; y: number }
  | { cmd: 'arcTo'; wr: number; hr: number; stAng: number; swAng: number }
  | { cmd: 'close' };

/** Resolved formatting of the WordprocessingML anchor character that hosts a
 * floating drawing. The drawing has zero inline advance, but these metrics still
 * participate in the containing line's height and document-grid allocation. */
export interface AnchorHostMetrics {
  /** Effective `<w:sz>` in points. */
  fontSize: number;
  /** Resolved ascii/hAnsi font face. */
  fontFamily?: string | null;
  /** Resolved East Asian font face, retained for Far East line metrics. */
  fontFamilyEastAsia?: string | null;
  bold?: boolean;
  italic?: boolean;
}

export interface ShapeRun {
  /** ECMA-376 §20.4.2.6 `wp:effectExtent` of an inline shape, [left, top,
   *  right, bottom] in pt: extent the line reserves around the shape. */
  inlineEffectExtent?: [number, number, number, number];
  /** ECMA-376 §20.4.2.8 — true when the shape is hosted by `<wp:inline>` and
   * therefore advances the paragraph pen like an inline drawing object. */
  inline?: boolean;
  /** Paint offset (pt) of an inline shape from its pen position — a VML
   * position:relative shape's left/top (ECMA-376 Part 4 §19.1.2.19). The line
   * advance is unchanged. */
  inlineOffsetXPt?: number;
  inlineOffsetYPt?: number;
  widthPt: number;
  heightPt: number;
  /** X offset in pt */
  anchorXPt: number;
  /** Y offset in pt */
  anchorYPt: number;
  anchorXFromMargin: boolean;
  anchorYFromPara: boolean;
  /** ECMA-376 §20.4.3.1 wp:align horizontal: "left" | "center" | "right" |
   *  "inside" | "outside". When set the renderer aligns the shape inside the
   *  container indicated by `anchorXFromMargin` and ignores `anchorXPt`. */
  anchorXAlign?: string | null;
  /** Vertical equivalent of anchorXAlign: "top" | "center" | "bottom". */
  anchorYAlign?: string | null;
  /** ECMA-376 §20.4.2.7 wp14:pctPosHOffset / pctPosVOffset normalised to a
   *  fraction in `[0, 1]`. When set the renderer multiplies it by the
   *  relativeFrom container's width / height and uses that as the
   *  shape's offset within the container, ignoring anchorXPt / anchorYPt. */
  pctPosH?: number | null;
  pctPosV?: number | null;
  /** Raw `relativeFrom` value from `<wp:positionH>` / `<wp:positionV>` —
   *  e.g. "page", "margin", "topMargin", "rightMargin",
   *  "insideMargin", "paragraph", "line". Drives container selection
   *  for both pctPos* and anchor*Align positioning. */
  anchorXRelativeFrom?: string | null;
  anchorYRelativeFrom?: string | null;
  /** ECMA-376 §20.4.2.18 wp14:sizeRelH/sizeRelV — width/height as a
   *  fraction of the relativeFrom container. When set, the renderer uses
   *  this in place of `widthPt` / `heightPt` for layout. `pct == 0` from
   *  the source is dropped at parse time (treated as "use extent"). */
  widthPct?: number | null;
  heightPct?: number | null;
  widthRelativeFrom?: string | null;
  heightRelativeFrom?: string | null;
  /** Parent wgp group dimensions (pt) — set only when this shape is a child
   *  of a `<wpg:wgp>`. Used by `resolveAnchor*` so align/pctPos resolve the
   *  GROUP's origin, then `anchor[XY]Pt` adds the within-group offset. */
  groupWidthPt?: number | null;
  groupHeightPt?: number | null;
  /** Draw behind text when true (wp:anchor behindDoc="1"). */
  behindDoc?: boolean;
  /** ECMA-376 §20.4.2.3 `wp:anchor/@relativeHeight`: lower values render first. */
  zOrder: number;
  /** ECMA-376 Part 4 §19.1.2.18; VML shadow facts resolved by layout. */
  vmlShadow?: {
    kind: 'single' | 'double' | 'emboss' | 'perspective';
    color: string;
    color2: string;
    offset: { xPt: number; yPt: number; xFraction: number; yFraction: number };
    offset2: { xPt: number; yPt: number; xFraction: number; yFraction: number };
    opacity: number;
    obscured: boolean;
    origin: [number, number];
    matrix: [number, number, number, number, number, number];
    absolutePerspective: boolean;
  };
  /** Normalized [0,1] custom-geometry sub-paths. Empty when `presetGeometry`
   *  is set; the renderer then uses core's preset geometry resolver. */
  subpaths: PathCmd[][];
  /** ECMA-376 §20.1.9.15 per-path `fill` mode and `stroke` flag, parallel to
   *  `subpaths`; absent when every path uses the defaults. */
  subpathPaint?: Array<{
    fillRule?: 'nonzero' | 'evenodd';
    fill?: 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess';
    stroke?: false;
  }>;
  /** OOXML <a:prstGeom prst> name (e.g. "rect", "ellipse", "rtTriangle").
   *  When set the renderer resolves it through core's ECMA-376 preset engine
   *  with `adjValues`. */
  presetGeometry?: string | null;
  /** <a:gd name="adj{n}"> values from prstGeom/avLst in adj1..adj8 order.
   *  `null` preserves omitted named guides so the preset engine can use the
   *  geometry's default for that index. */
  adjValues?: Array<number | null>;
  /** Part 4 §§19.1.2.10/.11: image above the backing fill, below the outline. */
  vmlPicture?: Pick<ImageRun, 'imagePath' | 'mimeType' | 'srcRect' | 'colorReplaceFrom' | 'duotone' | 'blipEffects'>;
  /** Absent when the shape has no fill. */
  fill?: ShapeFill | null;
  stroke: string | null;
  /** Outline width in pt; also set for an outline that is not painted
   *  (`stroke` null), which still moves the insets of a text box. */
  strokeWidth?: number;
  strokeFill?: ShapeStrokeFill | null;
  /** `<a:ln><a:prstDash val>` — ECMA-376 §20.1.8.48. Absent = solid. */
  strokeDash?: string | null;
  /** `<a:ln><a:custDash>` segments as line-width multipliers. */
  strokeCustomDash?: Array<{ dash: number; space: number }>;
  /** Normalized line cap: `butt` | `round` | `square`. */
  strokeCap?: 'butt' | 'round' | 'square' | null;
  strokeJoin?: 'round' | 'bevel' | 'miter' | null;
  strokeMiterLimit?: number | null;
  strokeAlignment?: 'ctr' | 'in' | null;
  strokeCompound?: string | null;
  /** `<a:ln><a:headEnd>` line-start decoration (ECMA-376 §20.1.8.3). */
  headEnd?: LineEnd | null;
  /** `<a:ln><a:tailEnd>` line-end decoration (ECMA-376 §20.1.8.3). */
  tailEnd?: LineEnd | null;
  rotation?: number;
  /** `<a:xfrm flipH>` (§20.1.7.6) — mirror about the vertical centre line. */
  flipH?: boolean;
  /** `<a:xfrm flipV>` (§20.1.7.6) — mirror about the horizontal centre line. */
  flipV?: boolean;
  wrapMode?: string | null;
  /** Padding top (pt). Anchor-only. Mirrors {@link ImageRun.distTop}; an anchored
   *  wrap-shape uses these to size its float-exclusion band (ECMA-376 §20.4.2.x). */
  distTop?: number;
  /** Padding bottom (pt). Anchor-only. */
  distBottom?: number;
  /** Padding left (pt). Anchor-only. */
  distLeft?: number;
  /** Padding right (pt). Anchor-only. */
  distRight?: number;
  /** wrapText attribute: "bothSides" | "left" | "right" | "largest". */
  wrapSide?: string | null;
  /** Text rendered INSIDE the shape's bounding box (`<wps:txbx><w:txbxContent>`). */
  textBlocks?: ShapeText[];
  /** ECMA-376 §20.1.4.1.17 `<wps:style><a:fontRef>` — the shape's DEFAULT text
   *  color (hex, no `#`). A text-box run ({@link ShapeTextRun}) with no explicit
   *  {@link ShapeTextRun.color} inherits this before falling back to the
   *  document/theme default (black); an explicit run color still wins. This is
   *  the color axis of the fontRef only — the `@idx` (major/minor/none) font-face
   *  selection is out of scope (fonts resolve via rFonts/docDefaults). Mirrors
   *  pptx's per-shape default text color from the placeholder fontRef. Absent ⇒
   *  no shape default (the run color or black applies). */
  defaultTextColor?: string | null;
  /** "t" | "ctr" | "b" — vertical anchor for the shape's text body (`<wps:bodyPr @anchor>`). */
  textAnchor?: string | null;
  /** ECMA-376 §21.1.2.1.1 auto-fit mode from `<wps:bodyPr>`, normalized to the
   *  shared core `autoFit` vocabulary (core `src/types/common.ts`): "none"
   *  (`<a:noAutofit/>`, fixed box; stacked WordArt retains Word's visible overflow),
   *  "sp" (`<a:spAutoFit/>`, box grows to text), or "norm" (`<a:normAutofit/>`,
   *  text shrinks). Absent ⇒ overflow visible. */
  textAutofit?: string | null;
  /** ECMA-376 §21.1.2.1.1 bodyPr@wrap (square default, none permits overflow). */
  textWrap?: string | null;
  textInsetL?: number;  // pt
  textInsetT?: number;  // pt
  textInsetR?: number;  // pt
  textInsetB?: number;  // pt
  /** ECMA-376 §20.1.10.83 ST_TextVerticalType — the text-body flow direction from
   *  `<wps:bodyPr vert>` / `<a:bodyPr vert>`. Recognised vertical values:
   *  "vert" (all glyphs 90° CW, chars T→B, lines R→L), "vert270" (all glyphs 270°
   *  CW = 90° CCW, chars B→T, lines L→R), and "eaVert" (East-Asian upright: CJK
   *  stands upright, non-EA rotated 90°, chars T→B, lines R→L). "horz"/absent ⇒
   *  horizontal (unchanged). WordArt modes use Word's mixed-orientation,
   *  left-to-right column layout (both wordArtVert and wordArtVertRtl).
   *  Other unrecognised values fall back to horizontal. */
  textVert?: string | null;
  /** DrawingML bodyPr@upright: keep text independent of the shape rotation. */
  textUpright?: boolean | null;
  /** ECMA-376 Part 4 §19.1.2.23 `<v:textpath>` — WordArt text laid on the
   *  shape path (a text watermark). When set the renderer draws this string,
   *  scaled to fill the box (`fitshape`), rotated by {@link ShapeRun.rotation},
   *  filled with {@link ShapeRun.fill} at {@link ShapeRun.fillOpacity} alpha —
   *  INSTEAD of a fill/stroke panel + body text. */
  textPath?: TextPath | null;
  /** ECMA-376 Part 4 §19.1.2.5 `<v:fill opacity>` — fill alpha in `[0, 1]`
   *  (default 1 = opaque). Used with {@link ShapeRun.textPath} to draw the
   *  watermark semi-transparently. Absent ⇒ opaque. */
  fillOpacity?: number | null;
}

/** ECMA-376 Part 4 §19.1.2.23 `<v:textpath>` — a WordArt vector text path,
 *  emitted by Word for text watermarks (the `PowerPlusWaterMarkObject` shape).
 *  The text is stretched to fit the shape box (`fitshape`, the WordArt
 *  `#_x0000_t136` shapetype default), so its drawn size derives from the shape
 *  geometry rather than the nominal `font-size` in the textpath style. */
export interface TextPath {
  /** The `string` attribute — the watermark text (e.g. "DRAFT"). */
  string: string;
  /** `font-family` from the textpath style (quotes stripped). */
  fontFamily?: string | null;
  bold?: boolean;
  italic?: boolean;
}

/** DrawingML line-end (arrow head). ECMA-376 §20.1.8.3 CT_LineEndProperties.
 *  Maps 1:1 to core's `ArrowEnd`. */
export interface LineEnd {
  /** "triangle" | "stealth" | "diamond" | "oval" | "arrow" (never "none"). */
  type: string;
  /** Width step: "sm" | "med" | "lg". */
  w: string;
  /** Length step: "sm" | "med" | "lg". */
  len: string;
}

/** One formatting run (`<w:r>`) inside a shape-text paragraph. Mirrors the
 *  character-formatting fields of {@link ShapeText}; the renderer lays a
 *  paragraph's {@link ShapeText.runs} out as rich text so mixed bold/non-bold
 *  runs each keep their own font. */
export interface ShapeTextRun {
  text: string;
  fontSizePt: number;
  color?: string | null;
  /** ECMA-376 §17.3.2.26 ascii axis (`<w:rFonts w:ascii>`), resolved through
   *  docDefaults. Latin letters/digits in this run render with this family. */
  fontFamily?: string | null;
  /** ECMA-376 §17.3.2.26 eastAsia axis (`<w:rFonts w:eastAsia>`), resolved
   *  through docDefaults. CJK characters in this run render with this family;
   *  the renderer falls back to {@link ShapeTextRun.fontFamily} when absent. */
  fontFamilyEastAsia?: string | null;
  bold?: boolean;
  italic?: boolean;
  /** ECMA-376 §17.3.2.30 `<w:rtl>` — right-to-left run characteristics. */
  rtl?: boolean;
  /** ECMA-376 §17.3.2.7 `<w:cs>` — use complex-script formatting. */
  cs?: boolean;
  /** ECMA-376 §17.3.2.26 `<w:rFonts w:cs>` — resolved complex-script family.
   * For hand-built rtl/cs runs, omission falls back to this run's fontFamily. */
  fontFamilyCs?: string | null;
  /** ECMA-376 §17.3.2.39 `<w:szCs>` — complex-script size in points.
   * For hand-built rtl/cs runs, omission falls back to this run's fontSizePt. */
  fontSizeCsPt?: number;
  /** ECMA-376 §17.3.2.2 `<w:bCs>` — complex-script bold.
   * For hand-built rtl/cs runs, omission falls back to this run's bold; false stays off. */
  boldCs?: boolean;
  /** ECMA-376 §17.3.2.17 `<w:iCs>` — complex-script italic.
   * For hand-built rtl/cs runs, omission falls back to this run's italic; false stays off. */
  italicCs?: boolean;
  /** ECMA-376 §17.3.3.25 ruby annotation (furigana) for text-box runs. */
  ruby?: RubyAnnotation | null;
}

export interface ShapeText {
  text: string;
  fontSizePt: number;
  /** Paragraph base/mark size; fontSizePt remains the first-run compatibility field. */
  defaultFontSize?: number;
  color?: string | null;
  /** Resolved paragraph-mark run color used by compatibility rule
   *  `word-numbering-marker-paragraph-mark-fallback` when the numbering level
   *  has no explicit color; kept separate from the first content run's
   *  compatibility-level {@link ShapeText.color}. `null` means the parser
   *  resolved automatic/default ink; `undefined` preserves the legacy contract
   *  for hand-built values that did not provide paragraph-mark facts. */
  paragraphMarkColor?: string | null;
  fontFamily?: string | null;
  bold?: boolean;
  italic?: boolean;
  /** Per-run formatting for this paragraph (one entry per `<w:r>` with text).
   *  When non-empty the renderer draws the block as rich text (each run's
   *  font); otherwise it uses the single block-level format fields above
   *  (image blocks / legacy single-format paragraphs). Absent for image-only
   *  paragraphs. */
  runs?: ShapeTextRun[];
  /** ECMA-376 §17.9 paragraph numbering for text-box paragraphs. */
  numbering?: NumberingInfo | null;
  alignment: string;
  /** ECMA-376 §17.3.1.33 `<w:spacing w:before>` of this text-box paragraph, in
   *  pt — reserved ABOVE the paragraph inside the box. Absent/0 ⇒ no offset. */
  spaceBefore?: number;
  /** ECMA-376 §17.3.1.33 `<w:spacing w:after>` of this text-box paragraph, in
   *  pt — reserved BELOW the paragraph. Absent/0 ⇒ no offset. */
  spaceAfter?: number;
  /** §17.3.1.33 automatic margins; the compatibility text-box adapter resolves them. */
  beforeAutospacing?: boolean;
  afterAutospacing?: boolean;
  /** ECMA-376 §17.3.1.33 line spacing value (style-chain resolved). Encoded per
   *  {@link lineSpacingRule}: "auto" ⇒ a MULTIPLIER on the natural line box
   *  (1.15 = 276/240), "exact"/"atLeast" ⇒ pt. Absent ⇒ single (natural). */
  lineSpacingVal?: number;
  /** "auto" | "exact" | "atLeast" — see {@link lineSpacingVal}. */
  lineSpacingRule?: string;
  /** ECMA-376 §17.3.1.12 `<w:ind w:left/@start>` — paragraph left indent (pt).
   *  Absent/0 ⇒ flush to the box's inner left edge. */
  indentLeft?: number;
  /** ECMA-376 §17.3.1.12 `<w:ind w:right/@end>` — paragraph right indent (pt).
   *  Absent/0 ⇒ flush to the box's inner right edge. */
  indentRight?: number;
  /** `<w:ind>` first-line indent (pt, SIGNED: `w:firstLine` positive,
   *  `w:hanging` negative). A negative value hangs the first line further LEFT
   *  than the continuation lines (the body renderer honors the sign too — Word
   *  applies a signed hanging first-line list-independently). Absent/0 ⇒ the
   *  first line aligns with the continuation lines. */
  indentFirst?: number;
  /** ECMA-376 §17.3.1.37 `<w:tabs>` — explicit tab stops of this text-box
   *  paragraph, resolved through the style chain like {@link DocParagraph.tabStops}.
   *  Absent/empty ⇒ only the automatic default-tab grid applies. The renderer
   *  feeds these to the SAME line engine the body uses so a `\t` inside a text box
   *  advances to its stop (the old shape wrapper dropped tabs entirely). */
  tabStops?: TabStop[];
  /** ECMA-376 §17.3.1.6 `<w:bidi>` — right-to-left text-box paragraph, resolved
   *  through the style chain like {@link DocParagraph.bidi}. `true` = RTL,
   *  `false` = explicitly LTR, absent = unspecified. Consumed as the paragraph
   *  base direction for the UAX#9 reordering pass (the body renderer reads the
   *  identical field). */
  bidi?: boolean;
  /** ECMA-376 §17.3.1.9 `<w:contextualSpacing>` — resolved through the style
   *  chain in the parser. When set,
   *  `word-contextual-spacing-per-side` drops this text-box paragraph's own
   *  contribution against an adjacent paragraph with the same
   *  {@link ShapeText.styleId}. Absent ⇒ no suppression. */
  contextualSpacing?: boolean;
  /** Resolved paragraph style id of this text-box paragraph — the explicit
   *  `<w:pStyle>`, else the document default paragraph style, else "Normal" (the
   *  same stable id {@link DocParagraph.styleId} carries). Paired with
   *  {@link ShapeText.contextualSpacing} to group adjacent same-style paragraphs
   *  for §17.3.1.9. */
  styleId?: string | null;
  /** Zip path of an inline image inside this text-box paragraph
   *  (`<w:drawing><wp:inline><a:blip r:embed>`), e.g. `word/media/image1.emf`.
   *  Absent for a text-only paragraph. */
  imagePath?: string;
  /** MIME type of the blip at {@link ShapeText.imagePath}. */
  mimeType?: string;
  /** Zip path of the vector original (`asvg:svgBlip` extension), preferred over
   *  `imagePath` when present. */
  svgImagePath?: string;
  /** Inline image natural width in pt (from `<wp:extent cx>`). */
  imageWidthPt?: number;
  /** Inline image natural height in pt (from `<wp:extent cy>`). */
  imageHeightPt?: number;
}

export type ShapeFill =
  | { fillType: 'solid'; color: string }
  | {
      fillType: 'gradient'; stops: GradientStop[]; angle: number; gradType: string;
      scaled?: boolean; path?: string; fillToRect?: FillRect; tileRect?: FillRect;
      flip?: string; rotWithShape?: boolean;
    }
  | { fillType: 'pattern'; fg: string; bg: string; preset: string }
  | {
      /** ECMA-376 §20.1.8.14 picture fill on a DrawingML shape. */
      fillType: 'image';
      /** Part 4 §19.1.2.5 VML brush placement, resolved with lazy image metadata. */
      vml?: {
        repeat: boolean;
        size: [{ value: number; fraction: boolean }, { value: number; fraction: boolean }] | null;
        origin: [number, number]; position: [number, number];
        aspect: string; alignShape: boolean;
      };
      imagePath: string;
      mimeType: string;
      /** Microsoft 2016 SVG original retained beside the raster fallback. */
      svgImagePath?: string;
      /** ECMA-376 §20.1.8.55 source-image crop. */
      srcRect?: { l: number; t: number; r: number; b: number };
      fillRect?: FillRect;
      tile?: TileInfo;
      alpha?: number;
      duotone?: Duotone;
      /** Ordered CT_Blip effects (§20.1.8.13) of a DrawingML blipFill; parsed
       *  fills carry alphaModFix here rather than in {@link alpha}. */
      blipEffects?: BlipEffect[];
    };

export type ShapeStrokeFill =
  | {
      fillType: 'gradient'; stops: GradientStop[]; angle: number; gradType: string;
      scaled?: boolean; path?: string; fillToRect?: FillRect; tileRect?: FillRect;
      flip?: string; rotWithShape?: boolean;
    }
  | { fillType: 'pattern'; fg: string; bg: string; preset: string };

export interface GradientStop {
  /** 0.0–1.0 */
  position: number;
  /** hex 6-char */
  color: string;
}

export interface FieldRun {
  /** "page" | "numPages" | "other" */
  fieldType: string;
  instruction: string;
  fallbackText: string;
  isLink?: boolean;
  hyperlink?: string | null;
  hyperlinkAnchor?: string | null;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  fontSize: number;  // pt
  color: string | null;
  fontFamily: string | null;
  background: string | null;
  vertAlign: 'super' | 'sub' | null;
  allCaps?: boolean;
  smallCaps?: boolean;
  doubleStrikethrough?: boolean;
  /** Run effects (§17.3.2.13/.18/.23/.31); absent when none is on. */
  effects?: DocxRunEffects;
  highlight?: string | null;
  /** ECMA-376 §17.3.2.12 `<w:em w:val>` — emphasis (boten / 圏点) mark, mirrors
   *  {@link DocxTextRun.emphasisMark} (§17.18.24 ST_Em). Absent (or the
   *  authored `val="none"`) ⇒ no mark. */
  emphasisMark?: EmphasisMark;
}

export interface DocxTextRun {
  text: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  /** ECMA-376 §17.3.2.40 `<w:u w:val>` — the raw ST_Underline (§17.18.99) style
   *  value (`double` / `thick` / `dotted` / `wave` / `dashLong` / …). Absent for
   *  the plain single rule (or no underline). Layout resolves this
   *  WordprocessingML vocabulary into retained decoration geometry. */
  underlineStyle?: string;
  /** ECMA-376 §17.3.2.40 `<w:u w:color>` — underline-only colour (hex 6, or the
   *  literal `auto`). Absent ⇒ the underline follows the glyph colour. */
  underlineColor?: string;
  strikethrough: boolean;
  fontSize: number;  // pt
  color: string | null;
  fontFamily: string | null;
  /** ECMA-376 §17.3.2.26 eastAsia axis (`<w:rFonts w:eastAsia>`), resolved
   *  through the style chain + docDefaults. CJK code points in this run render
   *  with this family; {@link DocxTextRun.fontFamily} keeps the conflated single-
   *  font fallback (ascii → eastAsia) for paths that do not split per character.
   *  The renderer routes consecutive CJK code points to this axis (the same per-
   *  script rule {@link ShapeTextRun.fontFamilyEastAsia} uses), so a Gothic
   *  eastAsia title sits beside a serif ascii number with no name heuristics.
   *  Absent ⇒ the renderer falls back to {@link DocxTextRun.fontFamily}. */
  fontFamilyEastAsia?: string | null;
  isLink: boolean;
  background: string | null;
  /** ECMA-376 §17.3.2.6 — `<w:color w:val="auto"/>` was set on this run. When
   *  true and {@link DocxTextRun.color} is absent, the renderer resolves the
   *  glyph color from the effective background (an implementation-defined
   *  black/white contrast pick; ECMA-376 gives no normative algorithm) instead
   *  of the default text color. */
  colorAuto?: boolean | null;
  /** ECMA-376 §17.3.2.4 `<w:bdr>` — a run-level border (box) drawn around the
   *  run text. Absent when the run has no border. */
  border?: DocxRunBorder | null;
  vertAlign: 'super' | 'sub' | null;
  /** Target URL for hyperlinks (resolved from relationships.xml) */
  hyperlink: string | null;
  /** ECMA-376 §17.16.23 `<w:hyperlink w:anchor>` — internal bookmark name this
   *  link jumps to (a `<w:bookmarkStart w:name>` in the same document). Set for an
   *  internal cross-reference / TOC entry. When a link carries both `r:id` and
   *  `w:anchor`, {@link DocxTextRun.hyperlink} (external) wins and this still
   *  records the anchor. Absent when the link has no anchor. */
  hyperlinkAnchor?: string | null;
  allCaps?: boolean;
  smallCaps?: boolean;
  doubleStrikethrough?: boolean;
  /** Run effects (§17.3.2.13/.18/.23/.31); absent when none is on. */
  effects?: DocxRunEffects;
  highlight?: string | null;
  /** ECMA-376 §17.3.2.12 `<w:em w:val>` — emphasis (boten / 圏点) mark drawn on
   *  every non-space character of the run (§17.18.24 ST_Em). `'dot'` = filled
   *  dot above, `'comma'` = sesame/comma above, `'circle'` = hollow circle
   *  above, `'underDot'` = filled dot below (horizontal writing). Absent (or the
   *  authored `val="none"`) ⇒ no mark. The renderer stamps the mark per glyph
   *  after the text and does NOT change the glyph advance. */
  emphasisMark?: EmphasisMark;
  /** ECMA-376 §17.3.3.25 ruby annotation (furigana). Renders above the
   *  base text in a smaller font; line height is expanded to fit it. */
  ruby?: RubyAnnotation;
  /** ECMA-376 §17.13.5 — set when this run sits inside `<w:ins>`, `<w:del>`,
   *  `<w:moveFrom>`, or `<w:moveTo>`. Rendering projects the accepted final
   *  state; consumers can use this metadata to build their own review UI. */
  revision?: RunRevision;
  /** ECMA-376 §17.3.2.30 `<w:rtl>` — complex-script / right-to-left run.
   *  `true` = RTL, `false` = explicitly LTR, absent = unspecified. The renderer
   *  treats a `true` run as RTL for the UAX#9 pass (it forces complex-script
   *  shaping and marks the segment so `computeLineVisualOrder` reorders it), and
   *  draws the slice with `ctx.direction = 'rtl'` so Canvas mirrors the glyphs. */
  rtl?: boolean;
  /** ECMA-376 §17.3.2.7 `<w:cs/>` — complex-script run toggle: cs formatting
   *  applies to ALL characters of the run (§17.3.2.26). Distinct from
   *  `rFonts@cs` (`fontFamilyCs`), which is only a font slot. */
  cs?: boolean;
  /** ECMA-376 §17.3.2.26 `<w:rFonts w:cs>` — complex-script typeface
   *  (theme references resolved to a literal family). */
  fontFamilyCs?: string;
  /** ECMA-376 §17.3.2.39 `<w:szCs>` — complex-script font size in pt
   *  (same units as `fontSize`). */
  fontSizeCs?: number;
  /** ECMA-376 §17.3.2.3 `<w:bCs>` — complex-script bold toggle. */
  boldCs?: boolean;
  /** ECMA-376 §17.3.2.17 `<w:iCs>` — complex-script italic toggle. */
  italicCs?: boolean;
  /** ECMA-376 §17.3.2.20 `<w:lang w:bidi>` — complex-script (RTL) language tag,
   *  lower-cased (e.g. "ar-sa", "ae-ar"). Drives Word's AN digit ordering. */
  langBidi?: string;
  /** ECMA-376 §17.3.2.34 `<w:snapToGrid>` — false opts this run out of the
   *  section character grid; absent inherits participation. */
  snapToGrid?: boolean;
  /** ECMA-376 §17.3.2.35 `<w:spacing w:val>` — character-spacing adjustment in
   *  POINTS (signed): the extra pitch added after each character before the next
   *  is rendered. The renderer feeds it to `ctx.letterSpacing` on BOTH the
   *  measure and paint passes so line breaking / pagination stay consistent.
   *  Absent ⇒ no extra pitch. */
  charSpacing?: number;
  /** ECMA-376 §17.3.2.14 `<w:fitText>` — manual run-width target in TWIPS
   *  (`w:val`, 1/20 pt) plus the optional `w:id` that links consecutive runs
   *  into one region. The arbitrary-precision XSD integer id is serialized as a
   *  string; numeric synthetic inputs remain supported for layout tests and
   *  direct model construction. An id-less run has id 0
   *  (WORD_FIT_TEXT_OMITTED_ID_LINKING). */
  fitTextVal?: number;
  fitTextId?: string | number;
  /** ECMA-376 §17.3.2.43 `<w:w w:val>` — horizontal text scale as a FRACTION of
   *  normal character width (0.67 = 67%, 2.0 = 200%). Stretches each glyph's
   *  width, not the gap between glyphs. Absent ⇒ 100%. */
  charScale?: number;
  /** ECMA-376 §17.3.2.24 `<w:position w:val>` — baseline raise (positive) /
   *  lower (negative) in POINTS, without changing the font size. The shifted
   *  ink still participates in the surrounding line's visible extent.
   *  Absent ⇒ no shift. */
  position?: number;
  /** ECMA-376 §17.3.2.19 `<w:kern w:val>` — font-kerning threshold in POINTS
   *  (the smallest font size that is kerned). A positive resolved threshold
   *  enables kerning at or above that size; absence disables it. Zero disables
   *  content-run kerning in every compatibility mode
   *  (WORD_KERN_THRESHOLD_AUTHORITY); numbering glyphs and paragraph marks
   *  retain the previous zero size comparison. */
  kerning?: number;
  /** ECMA-376 §17.3.2.10 `<w:eastAsianLayout w:vert>` — horizontal-in-vertical
   *  (縦中横 / tate-chū-yoko). `true` means that in a VERTICAL (tbRl) page this
   *  run's characters are laid out horizontally side by side within ONE cell of
   *  the vertical line (rotated 90° relative to the vertical flow). Absent ⇒
   *  normal vertical stacking. Inert in a horizontal page. */
  eastAsianVert?: boolean;
  /** ECMA-376 §17.3.2.10 `<w:eastAsianLayout w:vertCompress>` — compress the
   *  縦中横 run to fit the existing line height without growing the line. Ignored
   *  unless {@link eastAsianVert} is set. Absent ⇒ not compressed. */
  eastAsianVertCompress?: boolean;
  /** ECMA-376 §17.3.2.10 `<w:eastAsianLayout w:combine>` — two-lines-in-one.
   *  PARSED for completeness; not yet rendered (no fixture). */
  eastAsianCombine?: boolean;
  /** ECMA-376 §17.3.2.10 `<w:eastAsianLayout w:combineBrackets>` (§17.18.8) —
   *  bracket style around two-lines-in-one text. PARSED for completeness; the
   *  two-lines-in-one draw is a follow-up. */
  eastAsianCombineBrackets?: string;
  /** ECMA-376 §17.11.6/.7/.16/.17 — set when this run is a footnote/endnote
   *  reference marker (`<w:footnoteReference>` in the body, `<w:footnoteRef>` at
   *  the start of the note's content, and the endnote equivalents). `text` holds
   *  the raw `@w:id`; the renderer overrides the displayed glyph with the note's
   *  sequential number. */
  noteRef?: NoteRef;
}

/** A footnote / endnote reference marker (ECMA-376 §17.11). */
export interface NoteRef {
  /** "footnote" | "endnote" */
  kind: 'footnote' | 'endnote' | string;
  /** `@w:id` linking the marker to its note. Empty for the in-note
   *  `<w:footnoteRef/>` placeholder (the renderer uses the enclosing note). */
  id: string;
  /** CT_FtnEdnRef/@customMarkFollows: suppress the automatic reference mark
   * and leave this note out of sequential numbering. Following run text owns
   * the authored mark; the reference still owns its note's placement. */
  customMarkFollows?: boolean;
}

export interface RunRevision {
  /** "insertion" | "deletion" | "moveFrom" | "moveTo" (ECMA-376 §17.13.5.18 /
   *  §17.13.5.14 / §17.13.5.22 / §17.13.5.25). */
  kind: 'insertion' | 'deletion' | 'moveFrom' | 'moveTo' | string;
  /** Required ECMA-376 §17.13.5 revision identifier (`@w:id`), when valid. */
  id?: string;
  /** Authored revision owner (`@w:author`). */
  author?: string;
  /** ISO-8601 timestamp. */
  date?: string;
}

export interface RubyAnnotation {
  text: string;
  /** Annotation font size in pt; `<w:hps>` stores half-points. */
  fontSizePt: number;
  /** Distance “between the phonetic guide base text and the phonetic guide
   *  text” in pt; `<w:hpsRaise>` stores half-points
   *  (ECMA-376 §17.3.3.12). */
  hpsRaisePt?: number;
}

/** ECMA-376 §17.18.24 ST_Em — the emphasis-mark styles a run may carry via
 *  `<w:em w:val>` (§17.3.2.12). `'none'` is filtered out by the parser, so the
 *  model only ever carries one of these four positive marks (or `undefined`). */
export type EmphasisMark = 'dot' | 'comma' | 'circle' | 'underDot';

/** ECMA-376 §17.3.2.23 `w:outline`, §17.3.2.31 `w:shadow`, §17.3.2.13
 *  `w:emboss` and §17.3.2.18 `w:imprint` after the §17.7.3 toggle
 *  combination. Only the effects that are on are present. */
export interface DocxRunEffects {
  outline?: boolean;
  shadow?: boolean;
  emboss?: boolean;
  imprint?: boolean;
}

export interface ImageRun {
  /** ECMA-376 §20.4.2.6 `wp:effectExtent` of an inline picture, [left, top,
   *  right, bottom] in pt: extent the line reserves around the picture. */
  inlineEffectExtent?: [number, number, number, number];
  /**
   * Embedded zip path of the raster blip (e.g. `word/media/image1.png`) — the
   * raster fallback (PNG/JPEG), or the SVG part itself when no raster blip is
   * embedded. The renderer fetches the bytes lazily by path (see {@link
   * DocxDocument.getImage}) instead of inlining base64.
   */
  imagePath: string;
  /** MIME type of the blip at {@link ImageRun.imagePath} (e.g. `image/png`, or
   *  `image/svg+xml` for an svg-only picture). */
  mimeType: string;
  /**
   * Vector original from the Microsoft `asvg:svgBlip` extension (MS-ODRAWXML) —
   * the zip path of the `.svg` part. When present the renderer prefers it over
   * {@link ImageRun.imagePath} (the raster fallback). Absent for a plain raster
   * image. Its MIME is always `image/svg+xml` and is owned by the SVG decoder.
   */
  svgImagePath?: string;
  /**
   * ECMA-376 §20.1.8.55 `<a:srcRect>` — the source-rectangle crop applied to
   * the decoded bitmap before it is drawn into the display box. The four values
   * are signed fractions of the source bitmap measured from each edge
   * (`l`/`t` from left/top, `r`/`b` from right/bottom); the visible source
   * region is `[l, t, 1−r, 1−b]`. The parser converts the raw ST_Percentage
   * (1000ths of a percent) to fractions, so the renderer crops in bitmap pixels
   * (`sx = l*w`, `sy = t*h`, `sw = (1−l−r)*w`, `sh = (1−t−b)*h`) without unit
   * knowledge. Absent / null when there is no crop (the full bitmap is drawn).
   */
  srcRect?: { l: number; t: number; r: number; b: number } | null;
  widthPt: number;
  heightPt: number;
  /** Effective DrawingML transform for grouped pictures. */
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** true = wp:anchor (absolute positioned), false/undefined = wp:inline (flows with text) */
  anchor?: boolean;
  /** X offset in pt (anchor only) */
  anchorXPt?: number;
  /** Y offset in pt (anchor only) */
  anchorYPt?: number;
  /**
   * If true, anchorXPt is relative to the left margin — add section.marginLeft to get page X.
   * If false/absent, anchorXPt is already page-absolute.
   */
  anchorXFromMargin?: boolean;
  /**
   * If true, anchorYPt is relative to the paragraph's top Y in the renderer.
   * If false/absent, anchorYPt is already page-absolute.
   */
  anchorYFromPara?: boolean;
  /**
   * When set, the renderer replaces all pixels of this hex color (e.g. "FFFFFF") with full
   * transparency. Implements a:clrChange (make-background-transparent).
   */
  colorReplaceFrom?: string | null;
  /**
   * ECMA-376 §20.1.8.23 `<a:duotone>` recolour, resolved to its two endpoint
   * colours (through the document theme). Absent ⇒ no duotone. When present the
   * renderer decodes the raster once, remaps it along the `clr1`→`clr2`
   * luminance ramp, and caches the recoloured bitmap under a colour-suffixed key.
   */
  duotone?: Duotone;
  /** Ordered CT_Blip pixel effects, including §20.1.8.42 picture corrections. */
  blipEffects?: BlipEffect[];
  /**
   * Legacy model-source opacity. Parsed alphaModFix is baked once by
   * blipEffects, so parsed pictures leave this absent.
   */
  alpha?: number;
  /**
   * Wrap mode for anchor images:
   *   "square" | "topAndBottom" | "none" | "tight" | "through"
   * Inline images and undetermined cases leave this undefined.
   * MVP renders "tight" and "through" as "square".
   */
  wrapMode?: string;
  /** Padding top (pt). Anchor-only. */
  distTop?: number;
  /** Padding bottom (pt). Anchor-only. */
  distBottom?: number;
  /** Padding left (pt). Anchor-only. */
  distLeft?: number;
  /** Padding right (pt). Anchor-only. */
  distRight?: number;
  /** wrapText attribute: "bothSides" | "left" | "right" | "largest". */
  wrapSide?: string;
  /**
   * ECMA-376 §20.4.2.3 `wp:anchor/@allowOverlap` — whether this floating object
   * may overlap other floats. Spec default is true (the attribute is optional);
   * absent/undefined is treated as true. `false` mandates the renderer
   * reposition the object to prevent any overlap.
   */
  allowOverlap?: boolean;
  /** ECMA-376 §20.4.3.1 wp:align horizontal: "left" | "center" | "right" |
   *  "inside" | "outside". When set the renderer aligns the image inside the
   *  container indicated by `anchorXFromMargin` and ignores `anchorXPt`.
   *  Mirrors {@link ShapeRun.anchorXAlign}. Absent for inline images and
   *  offset-based anchors. */
  anchorXAlign?: string | null;
  /** Vertical equivalent of anchorXAlign: "top" | "center" | "bottom". */
  anchorYAlign?: string | null;
  /**
   * ECMA-376 §20.4.3.2 `<wp:positionH/@relativeFrom>` / §20.4.3.5
   * `<wp:positionV/@relativeFrom>` — names the container the offset / align /
   * pctPos is measured against. Raw spec string: `"page"`, `"margin"`,
   * `"paragraph"`, `"line"`, `"leftMargin"`, `"rightMargin"`, `"topMargin"`,
   * `"bottomMargin"`, `"insideMargin"`, `"outsideMargin"`, `"column"`,
   * `"character"`. Mirrors {@link ShapeRun.anchorXRelativeFrom} /
   * {@link ShapeRun.anchorYRelativeFrom}. When present, supersedes the legacy
   * coarse boolean hints (`anchorXFromMargin` / `anchorYFromPara`) for the
   * align and pctPos paths so e.g. `relativeFrom="margin"` + `align="top"`
   * pins the image to the top content margin rather than the page top. Absent
   * for inline images and for anchors that omitted `<wp:positionH/V>`.
   */
  anchorXRelativeFrom?: string | null;
  anchorYRelativeFrom?: string | null;
}

// ===== Table =====

/**
 * ECMA-376 §17.4.57 `<w:tblpPr>` — authored floating-table positioning.
 * Under `word-effective-floating-table-positioning`, lexical presence alone
 * does not determine whether the table leaves ordinary flow.
 * All fields are optional in the source.
 */
export interface TblpPr {
  /** §17.4.57 minimum distance to wrapping text (dist padding), pt. Default 0. */
  leftFromText: number;
  rightFromText: number;
  topFromText: number;
  bottomFromText: number;
  /** §17.4.57 ST_HAnchor {text,margin,page}. Default 'page'. */
  horzAnchor: 'text' | 'margin' | 'page' | string;
  /** True iff the source `<w:tblpPr>` carried ANY horizontal positioning hint
   *  (horzAnchor, tblpX, or tblpXSpec). When false, no horizontal position was
   *  given. The retained floating-table resolver uses the text/column frame for
   *  this compatibility default rather than claiming an application-specific
   *  normative placement. */
  horzSpecified: boolean;
  /** §17.4.57 ST_VAnchor {text,margin,page}. Default 'page'. */
  vertAnchor: 'text' | 'margin' | 'page' | string;
  /** §17.4.57 absolute signed offset from the horz/vert anchor edge, pt.
   *  Default 0. Ignored when the matching `*Spec` is present. */
  tblpX: number;
  tblpY: number;
  /** §17.4.57 ST_XAlign {left,center,right,inside,outside}. Supersedes tblpX. */
  tblpXSpec?: 'left' | 'center' | 'right' | 'inside' | 'outside' | string;
  /** §17.4.57 ST_YAlign {inline,top,center,bottom,inside,outside}. Supersedes
   *  tblpY, UNLESS vertAnchor='text' (relative vertical positioning is not
   *  allowed there ⇒ tblpYSpec is ignored, fall back to tblpY). */
  tblpYSpec?: 'inline' | 'top' | 'center' | 'bottom' | 'inside' | 'outside' | string;
}

export interface DocTable {
  colWidths: number[];  // pt
  rows: DocTableRow[];
  borders: TableBorders;
  cellMarginTop: number;
  cellMarginBottom: number;
  cellMarginLeft: number;
  cellMarginRight: number;
  /** table horizontal alignment on the page: 'left' | 'center' | 'right'. */
  jc: string;
  /** ECMA-376 §17.4.50 `<w:tblInd>` — indentation added before the table's
   *  LEADING edge (left in an LTR table, right in an RTL/`bidiVisual` table), in
   *  pt. SIGNED: a negative value pulls the table outward past the leading margin
   *  toward the page edge. `type="dxa"` only; `pct`/`auto` are dropped by the
   *  parser per §17.4.50. Resolved through the table style hierarchy (§17.7.6);
   *  absent ⇒ no indent anywhere in that hierarchy. The renderer applies it only
   *  when the resolved `jc` is left/leading (§17.4.50). */
  tblInd?: number;
  /** True when `tblInd` was inherited from the table style hierarchy rather
   *  than authored on the table; layout ignores it for a row whose resulting
   *  jc is not leading (§17.4.50). */
  tblIndInherited?: boolean;
  /** ECMA-376 §17.4.52 `<w:tblLayout w:type>` — 'fixed' | 'autofit'. Absent
   *  (undefined) means the specification default, 'autofit'. The table grid is
   *  the initial shared grid for §17.18.87; preferred table/cell widths remain
   *  constraints on both layout modes. */
  layout?: string;
  /** ECMA-376 §17.4.63 `<w:tblW>` preferred table width (type="dxa"), pt. */
  widthPt?: number;
  /** `<w:tblW>` type="pct": 50ths of a percent of available content width. */
  widthPct?: number;
  /**
   * ECMA-376 §17.4.1 `<w:bidiVisual>` — render columns in right-to-left
   * (visual) order. `true` = RTL columns, `false` = explicitly LTR, absent =
   * unspecified. When `true` the renderer mirrors the grid so logical column 0
   * is placed rightmost, and flips per-cell left/right borders accordingly.
   */
  bidiVisual?: boolean;
  /** ECMA-376 §17.4.57 `<w:tblpPr>` authored positioning payload. The lexical
   *  payload remains available under `word-effective-floating-table-positioning`;
   *  presence alone is not an effective-floating test. */
  tblpPr?: TblpPr;
  /** ECMA-376 §17.4.56 `<w:tblOverlap w:val>` — 'never' | 'overlap'. 'never' ⇒
   *  the floating table must be repositioned to avoid overlapping other floats.
   *  Default 'overlap' (omitted ⇒ overlap allowed). Ignored when not floating. */
  overlap?: string;
}

export interface TableBorders {
  top: BorderSpec | null;
  bottom: BorderSpec | null;
  left: BorderSpec | null;
  right: BorderSpec | null;
  insideH: BorderSpec | null;
  insideV: BorderSpec | null;
}

export interface BorderSpec {
  width: number;   // pt
  color: string | null;
  style: string;
}

export interface DocTableRow {
  cells: DocTableCell[];
  /** ECMA-376 §17.4.15 `<w:gridBefore>` — shared table-grid columns skipped
   *  before placing this row's first real cell. Omitted/zero means none. */
  gridBefore?: number;
  /** ECMA-376 §17.4.14 `<w:gridAfter>` — shared table-grid columns skipped
   *  after this row's last real cell. Omitted/zero means none. */
  gridAfter?: number;
  rowHeight: number | null;  // pt
  /** ECMA-376 §17.4.80 hRule, "auto" when omitted. Without the parser's
   *  acquisition facts an "auto" row with a height is taken as an omitted
   *  hRule, a lower bound (word-omitted-row-height-rule-at-least); "atLeast" =
   *  lower bound; "exact" = fixed clip. */
  rowHeightRule: 'auto' | 'atLeast' | 'exact' | string;
  isHeader: boolean;
  /** ECMA-376 §17.4.6 `<w:cantSplit>` — when true, the row must not be split
   *  across page boundaries. Omitted/false rows may split at page boundaries. */
  cantSplit?: boolean;
}

/** ECMA-376 §17.4.7: a table cell may contain paragraphs AND nested tables. */
export type CellElement =
  | { type: 'paragraph' } & DocParagraph
  | { type: 'table' } & DocTable;

export interface DocTableCell {
  content: CellElement[];
  colSpan: number;
  vMerge: boolean | null;  // null=no merge, true=start, false=continuation
  borders: CellBorders;
  background: string | null;
  vAlign: 'top' | 'center' | 'bottom';
  /** ECMA-376 §17.4.71 `<w:tcW>` preferred cell width (type="dxa"), pt. This is
   *  a preferred constraint, not an exact cell box width. */
  widthPt: number | null;
  /** `<w:tcW>` type="pct": 50ths of a percent of the final table width. */
  widthPct?: number;
  /** ECMA-376 §17.4.29 `<w:noWrap>`: in AutoFit, auto/pct cell content
   *  contributes its unbroken width as the minimum content constraint. */
  noWrap?: boolean;
  /** Per-cell margins (pt) from `<w:tcPr><w:tcMar>` (ECMA-376 §17.4.42). Each
   *  edge overrides the table-level `cellMargin*` default when set; null/absent
   *  = inherit the table default. */
  marginTop?: number | null;
  marginBottom?: number | null;
  marginLeft?: number | null;
  marginRight?: number | null;
  /** ECMA-376 §17.4.72 `<w:textDirection>` as a transitional §17.18.93 value
   *  (`tbRl`, `btLr`, `lrTbV`, `tbRlV`, `tbLrV`); absent for the default `lrTb`. */
  textDirection?: string;
  /** ECMA-376 §17.4.21 `<w:hideMark>`: the end-of-cell mark does not count
   *  toward the row height. Absent when false. */
  hideMark?: boolean;
}

export interface CellBorders {
  top: BorderSpec | null;
  bottom: BorderSpec | null;
  left: BorderSpec | null;
  right: BorderSpec | null;
  /** ECMA-376 §17.4.34 (tcBorders w:insideH/w:insideV): the interior
   *  horizontal/vertical border this cell contributes. Folded from the cell's
   *  inline tcBorders OVER the resolved conditional table-style borders (§17.7.6)
   *  at parse time. `null` = unset (the renderer falls back to the table-level
   *  insideH/insideV); a spec with style "nil"/"none" = an explicit "no interior
   *  border" (e.g. banded data rows in Medium List 2 / Medium Shading 2). */
  insideH: BorderSpec | null;
  insideV: BorderSpec | null;
  /** ECMA-376 §17.4.73 tl2br / §17.4.79 tr2bl: diagonal borders drawn from
   *  the cell's physical top-left to bottom-right corner and from its
   *  top-right to bottom-left corner. Absent = no diagonal. */
  tl2br?: BorderSpec;
  tr2bl?: BorderSpec;
}

// ===== Worker message protocol =====

export type WorkerRequest =
  | { type: 'init'; wasmUrl: string }
  | {
      type: 'parse';
      regionalFormat: string;
      id: number;
      data: ArrayBuffer;
      resourcePolicy: NormalizedOoxmlResourcePolicy;
      /** Application-selected model source (LoadOptions.legacyDoc or odt). */
      source?: import('@silurus/ooxml-core').ModelSourceModuleDescriptor;
      sourceTransfer?: readonly Transferable[];
      sourceOwnerUrl?: string;
    }
  | { type: 'extractImage'; id: number; path: string }
  | { type: 'resourceUsage'; id: number }
  // Project the retained archive to GitHub-flavoured markdown (`DocxArchive.to_markdown`,
  // the handle already opened at `parse` — no re-copy of the file). Twin of
  // `extractImage`: the archive stays in the worker, only the string crosses back.
  | { type: 'toMarkdown'; id: number };

export type WorkerResponse =
  | ({
      type: 'documentSessionOpened';
      id: number;
      /** The model source's own view preferences, validated in the worker. */
      viewDefaults?: { showTrackedChanges?: boolean };
    } & PullSessionIdentity<number>)
  | { type: 'imageExtracted'; id: number; bytes: ArrayBuffer }
  // `usage` is absent when the loaded model source has no ZIP accounting.
  | { type: 'resourceUsage'; id: number; usage?: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot }
  | { type: 'markdownRendered'; id: number; markdown: string }
  | ({
      type: 'error';
      id: number;
    } & WorkerErrorPayload & {
      errorName?: string;
      reason?: string;
      outgoingColumnIndex?: number;
      outgoingColumnCount?: number;
      incomingColumnCount?: number;
    });

// ===== Public API types =====

/** Canonical structural identity shared by parsed anchors and rendered text runs.
 * It names the document as written ({@link DocxDocument.document}) in both
 * tracked-change views, also where the view without markup joins paragraphs
 * or leaves some out. */
export interface DocxStorySource {
  story: 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'textbox';
  storyInstance: string;
  path: readonly number[];
}

/**
 * A paragraph, or a part of its text, as an application keeps it.
 *
 * `paragraphId` is the `w14:paraId` of the paragraph, in any story or only in
 * `story`; where several paragraphs have it, the quote has to fit in exactly
 * one. `source` is a place in this very file. A paragraph is one text across all
 * the pages it covers, and a header, footer or repeated table row is marked each
 * time it is shown; a header or footer without a `w14:paraId` only in the section
 * that `source` names.
 */
export type DocxPlace = (
  | { paragraphId: string; story?: Pick<DocxStorySource, 'story' | 'storyInstance'>; source?: never }
  | { source: DocxStorySource; paragraphId?: never; story?: never }
) & {
  /** A part of the paragraph's text; without it, all of it. The text is that
   *  of {@link DocxTextRunInfo.text} in reading order, without list labels and
   *  note numbers, in the view of tracked changes that is shown. */
  quote?: TextQuote;
};

/** One heading of the document outline returned by
 * {@link DocxDocument.getOutline}: a body paragraph whose resolved ECMA-376
 * §17.3.1.20 `w:outlineLvl` (direct or through its style chain, as the
 * built-in Heading 1–9 styles set it) is 0–8 and whose text is not empty. */
export interface DocxOutlineEntry {
  /** Outline level, 1–9 (`w:outlineLvl` + 1, so Heading 1 is level 1). */
  readonly level: number;
  /** The heading's final-state plain text (deleted and moved-away runs are
   *  left out), whitespace collapsed. List numbering is not included. */
  readonly text: string;
  /** Authored `w14:paraId`, the same id {@link DocxTextRunInfo.paragraphId}
   *  reports, when the paragraph carries one. */
  readonly paragraphId?: string;
  /** Structural source of the paragraph, the same value
   *  {@link DocxTextRunInfo.source} reports. Always the `body` story. */
  readonly source: Readonly<DocxStorySource>;
  /** 0-based page the heading begins on, in the active layout view. Absent
   *  while that page is not yet laid out (progressive loading), and for a
   *  heading the view lays out with no text of its own (for example one
   *  whose paragraph mark is deleted, merged into the next paragraph). */
  readonly pageIndex?: number;
}

/** Information about a rendered text segment for overlays and read-only integrations. */
/** A clip region in canvas CSS px; see {@link DocxTextRunInfo.clips}. */
export interface DocxClipRegion {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly transform?: string;
  readonly rects?: readonly Readonly<{ x: number; y: number; width: number; height: number }>[];
}

export interface DocxTextRunInfo {
  /** Canonical structural source of the owning paragraph. */
  source?: Readonly<DocxStorySource>;
  /** Authored `w14:paraId`, when present. */
  paragraphId?: string;
  /** Index of the originating run within the owning paragraph's normalized
   *  runs. With {@link source}, this joins a rendered fragment back to its
   *  model run — e.g. to place ECMA-376 §17.13.4 comment-anchor overlays. */
  sourceRunIndex?: number;
  /** Resolved direction of this rendered text segment. */
  direction?: 'ltr' | 'rtl';
  /** Selected authored discretionary ink keeps its original empty logical
   * text owner. Its painted '-' is retained by the Canvas layout, not copied
   * into the selection or the find index. Literal hyphens omit this flag. */
  optionalHyphenGlyph?: true;
  text: string;
  /** Left edge in canvas CSS px. */
  x: number;
  /** Top of line box in canvas CSS px. */
  y: number;
  /** Measured text width in CSS px. */
  w: number;
  /** Final U+0020 reduction already included in `w`; limits the transparent
   * selection/hyperlink hit box to the retained Canvas layout width. */
  trailingSpaceCompressionPx?: number;
  /** Line height in CSS px. */
  h: number;
  /** Exact font-box rectangle used for Word-style highlighting. Falls back to
   * x/y/w/h only when retained font metrics are unavailable. */
  /** Character-height rectangle for authored or application-owned highlighting.
   * Unlike x/y/w/h, this excludes additional paragraph line advance. */
  highlightBounds?: Readonly<{ x: number; y: number; width: number; height: number }>;
  /** Font size in CSS px. */
  fontSize: number;
  /** CSS `font` shorthand used for canvas drawing. */
  font: string;
  /** Present when the host grid-fits this run's face at its size (Chromium on
   * Windows rounds faces with embedded bitmaps to whole pixels): the run was
   * laid out and drawn from the size-proportional advances of {@link font} at
   * a reference em, so measuring or laying out {@link font} directly would
   * disagree with the drawn glyphs. `font` is that reference-em shorthand and
   * `scale` maps its measurements onto this run's CSS px; overlays measure and
   * lay out the run's text with it. */
  referenceFont?: Readonly<{ font: string; scale: number }>;
  /** Canvas `lang` (BCP 47) the run was laid out and drawn in, when its
   * §17.3.2.20 language was applied: language-specific glyph forms can change
   * advances, so overlays measure the run's text in it too. */
  lang?: string;
  /** Native Canvas tracking pitch in CSS px for horizontal text. */
  letterSpacingPx?: number;
  /** Where each glyph cluster of `text` lies, from the layout's retained
   * geometry: UTF-16 offsets `[start, end)` in `text` and whether the cluster
   * reads right to left. Each cluster has two intervals along the run, in
   * CSS px from `x`: its advance box `x`/`width`, from its pen to the next
   * pen (tracking included), for the caret, hit testing and selection; and
   * its glyph box `glyphX`/`glyphWidth`, where its paint operation draws its
   * glyph (its drawn advance, a floored condensed glyph and a centred
   * vertical-text cell included), for find highlights, comment highlights
   * and clip visibility. The glyph box is listed only where it differs from
   * the advance box. The run's final cluster carries `trackingExcluded` when
   * its box already leaves out the tracking after it (a fitted run). Across
   * the run a glyph is painted in the run's font box
   * ({@link highlightBounds}) unless the cluster carries
   * `glyphY`/`glyphHeight`, its own interval across the run from the run's
   * top, in CSS px: a vertical-text cell drawn centred on its column, or a
   * tate-chu-yoko character. A tate-chu-yoko character stands upright across
   * the run: both boxes span the run's cell along it, and `y`/`height` place
   * its advance box across the run. Overlays use these instead of measuring
   * text. */
  clusterBoxes?: readonly Readonly<{
    start: number; end: number; x: number; width: number; rtl: boolean; trackingExcluded?: true;
    glyphX?: number; glyphWidth?: number;
    y?: number; height?: number;
    glyphY?: number; glyphHeight?: number;
  }>[];
  /** CSS transform used by the overlay for vertical-page text. */
  transform?: string;
  /** Resolved external or internal hyperlink target. */
  hyperlink?: HyperlinkTarget;
  /** True for an ECMA-376 §17.3.2.10 tate-chu-yoko run. */
  eastAsianVert?: boolean;
  /** Set on an entry that stands for inline content without text: a tab
   *  (`'tab'`) or an inline picture, chart, equation or drawing
   *  (`'object'`). `text` is empty, `x`/`y`/`w`/`h` are the box it occupies
   *  on its line, and `sourceRunIndex` its source run, so a reader that marks
   *  a range of source runs (a comment) covers it with the text around it.
   *  `font` and `fontSize` carry no meaning. */
  inlineContent?: 'tab' | 'object';
  /** Every clip the run is painted under (a table cell, an exact-height
   *  row, a text box), outermost first, turned clips included; the run is
   *  visible only where all of them overlap. Each is placed like
   *  {@link highlightBounds}: `x`/`y` is the canvas CSS px position of its
   *  top-left corner, `width`/`height` lie along its own axes, and
   *  `transform` (about that corner) orients it. A clip with `rects` is
   *  their union instead of its whole box (a VML text box's text
   *  rectangles); each is given as offsets along the clip's axes from its
   *  corner. These are the logical clips; the Canvas widens a cell's clip
   *  to whole device pixels. An overlay that nests one `overflow:hidden`
   *  container per clip (cut to `rects` where present), as the viewer's
   *  text, find and comment layers do, has the browser clip the run exactly
   *  for any transform or responsive resize. Positions and lengths are
   *  written in percentages of the page, so an overlay must be resized with
   *  the page's aspect ratio, as the page itself is: scale the canvas and its
   *  overlay layer uniformly (for example a CSS width with `height:auto`);
   *  scaling one axis alone distorts a turned clip. Absent for an unclipped
   *  run. */
  clips?: readonly Readonly<DocxClipRegion>[];
}

export interface RenderPageOptions {
  /** Canvas CSS width in px; height is auto-computed from page aspect ratio.
   *  Applies per CALL — pages of different physical widths (per-section pgSz,
   *  §17.6.13) rendered at the same `width` get different px-per-pt scales.
   *  For a uniform document scale, derive a per-page width from
   *  `DocxDocument.pageSize(i)` instead of passing a constant. */
  width?: number;
  dpr?: number;
  defaultTextColor?: string;
  /** Decoded-raster budget. Adaptive mode lowers only image resolution rather
   *  than rejecting the whole page when its image working set is too large. */
  imageResources?: import('@silurus/ooxml-core').ImageResourceOptions;
  /** Called for each rendered text segment. Used to build a transparent text
   *  selection overlay. On a vertical (§17.6.20 tbRl) page `x`/`y` are the
   *  PHYSICAL top-left and `transform` is the CSS rotation the overlay span
   *  applies about its top-left; absent for horizontal pages. */
  onTextRun?: (run: DocxTextRunInfo) => void;
  /** ECMA-376 §17.16.5.16 DATE / §17.16.5.72 TIME — the "current" instant a
   *  DATE/TIME field formats through its `\@` date picture (§17.16.4.1). A `Date`
   *  or epoch-ms number. Default = the real current time at render. Set a fixed
   *  value for deterministic / reproducible DATE/TIME field output. */
  currentDate?: Date | number;
  /** ECMA-376 §17.13.5 tracked-change view. `false`/absent (the default)
   *  renders the document's FINAL state: deleted (`w:del`) and moved-away
   *  (`w:moveFrom`) content is hidden, insertions and moved-in (`w:moveTo`)
   *  content renders as plain text. `true` renders the MARKUP view:
   *  insertions are underlined and deletions struck through, their text and
   *  line in a stable per-author colour; a move is drawn with double lines in
   *  one fixed colour when named move ranges pair its source and destination,
   *  and otherwise as a deletion and an insertion. A vertical change bar stands
   *  in the margin next to changed lines. Selects layout geometry (hiding deletions changes line
   *  breaking), so each value is a separate cached layout variant. */
  showTrackedChanges?: boolean;
  /** Replacement text for the "This document could not be displayed"
   *  placeholder page shown when the document's main part failed to parse
   *  (see {@link DocxDocument.partFailures}). Static text, or a function of the
   *  failure evaluated on the main thread. Ignored for a healthy document. */
  errorPlaceholder?: import('@silurus/ooxml-core').ErrorPlaceholderOption<import('./part-failures').DocxPartFailure>;
}
