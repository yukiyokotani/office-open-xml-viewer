/**
 * XLSX font-source demand (`LoadOptions.fonts`): which families and Unicode
 * scalars one workbook asks the configured sources for. Library resource
 * policy, not OOXML behaviour: SpreadsheetML names faces (ECMA-376 §18.8.22
 * `font/name`, §18.4.7 `rPr/rFont`, DrawingML §21.1.2.3.7 `latin`) and leaves
 * their provision to the host.
 *
 * The main thread imports this module lazily, only when sources are
 * configured, so the default offline path never loads the session, the CSS
 * adapters or the inert-scalar tables. Main and the render worker build the
 * same demand from the same parsed model with this one class, so both realms
 * demand, register and load identical faces.
 *
 * Demand is incremental, like the workbook itself: the workbook delta (style
 * fonts, shared strings, number formats) is ensured at load, and each
 * worksheet contributes a delta (its cells, inline and formula strings, shape
 * text, charts, slicers, theme cell fonts) before any of its rows is measured
 * or painted. Each delta names only families and scalars not demanded before.
 */
import { resolveRegionalFormat } from '@silurus/ooxml-core';
import {
  cjkLangFromCharset,
  isSymbolFontFamily,
  substituteEntryCoversText,
  type CjkLang,
  type FontSubstituteScript,
} from '@silurus/ooxml-core';
import {
  FontDemandScalarCollector,
  VERTICAL_PRESENTATION_FORMS,
  listNumberScalars,
  chartPaintTexts,
} from '@silurus/ooxml-core/internal/font-scalar-demand';
import { ScriptPreloadAccumulator, cjkPaintFaceNames } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import {
  chartFontFamilies,
  fontFamilyKey,
  type FontSessionDemand,
  type FontSourceDescriptor,
  type FontSubstitution,
} from '@silurus/ooxml-core/internal/font-sources';
import { usesJapaneseCellFonts } from './internal/cell-font-language.js';
import { numberFormatPaintTexts } from './number-format.js';
import type { Cell, CellFont, ParsedWorkbook, Row, ShapeInfo, Worksheet } from './types.js';
import { cellXfAt, effectiveCellStyleIndex } from './internal/cell-style.js';

export {
  FontSourceSession,
  InstalledFamilyExclusion,
  inRealmResolverFaceAcquirer,
} from '@silurus/ooxml-core/internal/font-sources';

/** The substitutions every configured source declares, in option order. */
export function declaredFontSubstitutions(sources: readonly FontSourceDescriptor[]): readonly FontSubstitution[] {
  return Object.freeze(sources.flatMap((source) => source.substitutions ?? []));
}

/**
 * Text the renderer paints that no model text spells, measured or painted
 * with the faces of every cell and shape: printable ASCII (row and column
 * headers, General and built-in number output, booleans and error values,
 * `#` fill, `E`/`%`/sign characters, the space that `?` and `_` pad with)
 * and the horizontal ellipsis of clipped slicer text. The host locale's
 * decimal and group separators come with the number-format texts
 * (`numberFormatPaintTexts`).
 */
const RENDERER_SENTINEL_TEXT = `${String.fromCharCode(...Array.from({ length: 0x7f - 0x20 }, (_, i) => 0x20 + i))}…`;

/** §20.1.10.83 ST_TextVerticalType. `vert` / `vert270` rotate the
 * horizontal layout; {@link VERTICAL_FORM_SHAPE_TEXT} may also substitute
 * vertical forms. */
const SHAPE_TEXT_VERTS: ReadonlySet<string> = new Set(['horz', 'vert', 'vert270', 'mongolianVert', 'eaVert', 'wordArtVert', 'wordArtVertRtl']);
/** Vertical-type values whose painter may substitute vertical presentation
 * forms (eaVert and mongolianVert, stacked WordArt). */
const VERTICAL_FORM_SHAPE_TEXT: ReadonlySet<string> = new Set(['eaVert', 'mongolianVert', 'wordArtVert', 'wordArtVertRtl']);

/** Text of printable ASCII only. {@link RENDERER_SENTINEL_TEXT} demands each
 * of these scalars for every style font (a symbol-encoded one's conversions
 * included), and none is script evidence: collecting such a text again in a
 * style font, or in no named face, adds nothing. */
const SENTINEL_COVERED_TEXT = /^[\x20-\x7e]*$/;
const CJK_SCRIPT_RE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/gu;

/** Stacked text (`textRotation="255"`, §18.8.1) substitutes vertical forms
 * (vertical-text.ts). RTL reading order (`readingOrder="2"`) mirrors neutral
 * text (UAX #9), whose partners the core collector demands for every text. */
function stylesStackText(workbook: ParsedWorkbook): boolean {
  return (workbook.styles?.cellXfs ?? []).some((xf) => xf.textRotation === 255);
}

/** The theme face a scheme font paints with in a Japanese session. */
function japaneseThemeFace(font: CellFont | undefined, worksheet: Worksheet | undefined): string | undefined {
  if (!font?.scheme || !worksheet || !usesJapaneseCellFonts(worksheet)) return undefined;
  return font.scheme === 'major' ? worksheet.themeJapaneseMajorFont : worksheet.themeJapaneseMinorFont;
}

/**
 * One workbook's font demand in one realm. {@link take} returns the delta
 * accumulated since the previous call (the workbook delta first), or null when
 * nothing new was demanded.
 */
export class XlsxFontDemand {
  private readonly cjkLang: CjkLang | null;
  private readonly scopedScripts = new Map<string, Set<FontSubstituteScript>>();
  private readonly scripts: ScriptPreloadAccumulator;
  /** Normalised family key → first spelling, every family demanded so far. */
  private readonly families = new Map<string, string>();
  private readonly fallbacks = new Set<string>();
  /** CJK faces painted by a style font whose own charset leads its stack's
   *  CJK chain (renderer cssTailFor), whatever the workbook's language. */
  private readonly paintFaces = new Set<string>();
  private readonly proven = new Map<string, Set<FontSubstituteScript>>();
  private readonly committed = new Set<number>();
  private all = false;
  private collector: FontDemandScalarCollector;
  private freshFamilies = new Map<string, string>();
  private readonly scannedRows = new WeakMap<Row[], number>();
  private readonly scannedParts = new WeakSet<Worksheet>();
  /** The symbol-encoded style fonts (Symbol, Wingdings 1-3, Webdings): text
   *  whose cell face is not known here may paint in any of them. */
  private readonly symbolStyleFamilies: readonly string[];

  constructor(
    private readonly workbook: ParsedWorkbook,
    cjkFallback: CjkLang,
    substitutions: readonly FontSubstitution[],
    private readonly regionalFormat = resolveRegionalFormat(),
  ) {
    for (const substitution of substitutions) {
      if (!substitution.script) continue;
      const key = fontFamilyKey(substitution.for);
      this.scopedScripts.set(key, (this.scopedScripts.get(key) ?? new Set()).add(substitution.script));
    }
    // The workbook's CJK language for shared Han: the first style font whose
    // recorded charset is a CJK one, else the resolved workbook fallback (as
    // the renderer). Never read from a face name.
    let cjkLang: CjkLang | null = null;
    for (const font of workbook.styles?.fonts ?? []) cjkLang ??= cjkLangFromCharset(font.charset);
    this.cjkLang = cjkLang ?? cjkFallback;
    this.scripts = new ScriptPreloadAccumulator(this.cjkLang);
    this.collector = this.newCollector();
    this.symbolStyleFamilies = [...new Set((workbook.styles?.fonts ?? [])
      .map((font) => font.name?.trim() ?? '').filter(isSymbolFontFamily))];
    if (stylesStackText(workbook)) this.collector.add(VERTICAL_PRESENTATION_FORMS);
    // The sentinel text paints in every style font, a symbol-encoded one
    // included (core addSymbolText demands each code's conversions).
    this.collector.addSymbolText(RENDERER_SENTINEL_TEXT, this.symbolStyleFamilies);
    // §18.8.22: every style font, including ones no cell uses yet (a later
    // sheet may), and the shared-string table's rich-run fonts.
    for (const font of workbook.styles?.fonts ?? []) this.addCellFont(font);
    for (const shared of workbook.sharedStrings ?? []) {
      // Its cell face is charged when the rows are scanned; a symbol code
      // (F0-shifted) is collected for the symbol style faces here, so it is
      // not declined before then. A rich string is collected through its
      // runs, each with the face that paints it.
      if (!shared.runs?.length) {
        this.addText(shared.text, undefined, /[\uF020-\uF0FF]/u.test(shared.text) ? this.symbolStyleFamilies : undefined);
      }
      // A run's own face paints it wherever the string is used; plain shared
      // text is charged to its cell's face when the sheet's rows are scanned.
      for (const run of shared.runs ?? []) {
        if (run.font?.name) this.addFamily(run.font.name);
        this.addText(run.text, run.font?.name,
          /[\uF020-\uF0FF]/u.test(run.text) ? this.symbolStyleFamilies : undefined,
          false, run.font?.name?.trim() ? run.font : undefined);
      }
      for (const phonetic of shared.phoneticRuns ?? []) {
        this.addText(phonetic.text, this.phoneticFamily(shared.phoneticPr), [], false, this.phoneticFont(shared.phoneticPr));
      }
    }
    // Number-format output is painted text like any cell text, in the font of
    // the style that formats it: its scalars, its script fallback evidence (a
    // CJK date literal demands the CJK fallback) and its family's scoped
    // scripts. A conditional format's numFmt can format a cell of any style,
    // so it proves for every style font. A locale/calendar-dependent output
    // the formatter cannot enumerate demands 'all' scalars, while its sampled
    // texts still prove their scripts.
    const formats = numberFormatPaintTexts(workbook.styles, this.regionalFormat);
    if (!formats.complete) this.collector.decline();
    // A style font naming no face paints with the workbook default font
    // (renderer cachedThemeCellFont), whose records describe that face.
    const styleFont = (fontId: number | undefined) => this.paintingFont(workbook.styles?.fonts?.[fontId ?? 0]);
    const styleFamily = (fontId: number | undefined) => styleFont(fontId)?.name?.trim() || undefined;
    // Styles share formats and fonts: charge each (family, format) pair once.
    const charged = new Map<string, Set<readonly string[]>>();
    (workbook.styles?.cellXfs ?? []).forEach((xf, index) => {
      const texts = formats.cellXfs[index];
      if (!texts?.length) return;
      const family = styleFamily(xf.fontId);
      if (!family) {
        for (const text of texts) this.addText(text);
        return;
      }
      const font = styleFont(xf.fontId);
      const key = `${family}\0${font?.charset ?? ''}`;
      const done = charged.get(key) ?? new Set();
      if (done.has(texts)) return;
      done.add(texts);
      charged.set(key, done);
      for (const text of texts) this.addText(text, family, [], false, font);
    });
    const families = [...new Set((workbook.styles?.fonts ?? [])
      .map((font) => font.name?.trim()).filter((name): name is string => !!name))];
    for (const text of formats.dxfs) {
      this.addText(text, undefined, this.symbolStyleFamilies);
      for (const family of families) this.prove(family, text);
    }
  }

  private newCollector(): FontDemandScalarCollector {
    // Computed in the realm that loads the faces: nothing is serialized, so
    // the only bound is the scalar-count ceiling inside the collector.
    return new FontDemandScalarCollector({ budget: Number.POSITIVE_INFINITY, committed: this.committed });
  }

  /** A painted text: its scalars and its script fallback evidence. Text in a
   *  symbol-encoded face (`family` or one of `symbolFamilies`) demands every
   *  scalar its conversion may paint (core addSymbolText; the renderer's
   *  symbol-paint.ts converts the codes its face does not draw).
   *  `styleFont`: `family` is one of the workbook's style fonts (or the
   *  default face) and no other face may paint the text. */
  private addText(
    text: string | null | undefined,
    family?: string | null,
    symbolFamilies: readonly (string | null | undefined)[] = [],
    styleFont = false,
    font?: Pick<CellFont, 'charset'>,
  ): void {
    if (!text) return;
    const covered = (styleFont || !family) && symbolFamilies.length === 0 && SENTINEL_COVERED_TEXT.test(text);
    if (!covered) {
      this.collector.addSymbolText(text, [family, ...symbolFamilies]);
      // `font`: the font whose records describe the painting face. Its CJK
      // route (charset) is resolved first and paints the text's CJK; only
      // text without a route takes the generic script demand.
      const routed = family && font ? cjkPaintFaceNames(cjkLangFromCharset(font.charset), text) : [];
      for (const face of routed) this.paintFaces.add(face);
      this.scripts.addText([routed.length ? text.replace(CJK_SCRIPT_RE, '') : text]);
    }
    if (family) this.prove(family, text);
  }

  /** Record the scoped-substitute scripts `text` proves for `family`. */
  private prove(family: string, text: string): void {
    const key = fontFamilyKey(family);
    const scoped = this.scopedScripts.get(key);
    if (!scoped) return;
    for (const script of scoped) {
      if (this.proven.get(key)?.has(script) || !substituteEntryCoversText({ script }, text, 'any')) continue;
      this.proven.set(key, (this.proven.get(key) ?? new Set()).add(script));
      // A widened scope re-demands the family so the session may consult the
      // newly admissible substitute.
      const name = this.families.get(key);
      if (name) this.freshFamilies.set(key, name);
    }
  }

  private addFamily(family: string | null | undefined): void {
    const name = family?.trim();
    if (!name || name.startsWith('+')) return;
    const key = fontFamilyKey(name);
    if (!key) return;
    if (!this.families.has(key)) {
      this.families.set(key, name);
      this.freshFamilies.set(key, name);
    }
  }

  /** A style or run font: an omitted name paints the generic chain and
   * demands no family (as the renderer). A full regular name (`"Lato
   * Regular"`) also demands its CSS base family, which the renderer offers as
   * a loaded alias (`LoadedFontSources.regularAliases`). */
  private addCellFont(font: Pick<CellFont, 'name' | 'bold' | 'italic'>): void {
    const name = font.name?.trim();
    if (!name) return;
    this.addFamily(name);
    const regular = /^(.*?)\s+Regular$/i.exec(name);
    if (regular?.[1]?.trim()) this.addFamily(regular[1].trim());
  }

  /** The face the phonetic band paints readings with, as the renderer
   *  (drawPhoneticBand): `phoneticPr@fontId`, else (or out of range) font 0
   *  (§18.4.3). */
  private phoneticFamily(pr: { fontId?: number } | undefined): string | undefined {
    return this.phoneticFont(pr)?.name?.trim() || undefined;
  }

  private phoneticFont(pr: { fontId?: number } | undefined): CellFont | undefined {
    const fonts = this.workbook.styles?.fonts ?? [];
    return this.paintingFont(fonts[pr?.fontId ?? 0] ?? fonts[0]);
  }

  /** The font whose face paints for a style font: the font itself, or for
   *  one naming no face the workbook default font `<fonts>[0]`, if named. */
  private paintingFont(font: CellFont | undefined): CellFont | undefined {
    if (!font || font.name?.trim()) return font;
    const fallback = this.workbook.styles?.fonts?.[0];
    return fallback?.name?.trim() ? { ...font, name: fallback.name, family: fallback.family,
      charset: fallback.charset, scheme: font.scheme ?? fallback.scheme } : font;
  }

  /** The font a cell paints with, through the renderer's effective-style rule
   * (internal/cell-style.ts: cell style, else its column's style, else Normal). */
  private fontOfCell(worksheet: Worksheet | undefined, cell: Cell): CellFont | undefined {
    const index = worksheet ? effectiveCellStyleIndex(worksheet, cell, cell.col) : cell.styleIndex ?? 0;
    const xf = this.workbook.styles ? cellXfAt(this.workbook.styles, index) : undefined;
    return xf ? this.paintingFont(this.workbook.styles.fonts?.[xf.fontId]) : undefined;
  }

  /** Cells of `rows`: text, rich runs and phonetic runs with the faces that
   * paint them, and error values. Numbers paint only number-format text
   * (workbook delta) and ASCII. */
  rows(rows: readonly Row[], worksheet?: Worksheet): void {
    const japanese = worksheet ? usesJapaneseCellFonts(worksheet) : false;
    for (const row of rows) for (const cell of row.cells) {
      const value = cell.value;
      if (value.type !== 'text' && value.type !== 'error') continue;
      const font = this.fontOfCell(worksheet, cell);
      const family = font?.name?.trim() || undefined;
      // A scheme font in a Japanese workbook paints with the theme's Japanese
      // face (renderer cachedThemeCellFont), which the style font's records
      // do not describe.
      const ownRecords = japanese && font?.scheme ? undefined : font;
      // An error value paints in the cell face like any value.
      if (value.type === 'error') { this.collector.addSymbolText(value.error, family ? [family] : []); continue; }
      if (value.runs?.length) {
        for (const run of value.runs) {
          if (run.font?.name) this.addFamily(run.font.name);
          // A run naming its own face paints with that face's records; one
          // without `<rFont>` keeps the cell face (renderer applyRunFont).
          const named = run.font?.name?.trim();
          this.addText(run.text, named || family, [], false, named ? run.font : ownRecords);
        }
      } else {
        this.addText(value.text, family, [], true, ownRecords);
      }
      const theme = japaneseThemeFace(font, worksheet);
      if (theme) this.prove(theme, value.text);
      for (const phonetic of value.phoneticRuns ?? []) {
        this.addText(phonetic.text, this.phoneticFamily(value.phoneticPr), [], false, this.phoneticFont(value.phoneticPr));
      }
    }
  }

  /** Rows of `worksheet` not scanned before (its rows array may still be
   * growing while a provisional sheet streams in). */
  newRowsOf(worksheet: Worksheet): void {
    const rows = worksheet.rows ?? [];
    const scanned = this.scannedRows.get(rows) ?? 0;
    if (rows.length > scanned) this.rows(rows.slice(scanned), worksheet);
    this.scannedRows.set(rows, rows.length);
  }

  /** The worksheet's non-cell paint, once per worksheet model: theme cell
   * fonts, shapes, charts, slicers and pictures. */
  worksheetParts(worksheet: Worksheet): void {
    if (this.scannedParts.has(worksheet)) return;
    this.scannedParts.add(worksheet);
    if (usesJapaneseCellFonts(worksheet)) {
      // Scheme cells paint with the workbook theme's Japanese faces.
      this.addFamily(worksheet.themeJapaneseMajorFont);
      this.addFamily(worksheet.themeJapaneseMinorFont);
    }
    // Charts paint their own text and number formatting (axis labels, data
    // labels, legends): every scalar their labels can contain (core
    // chartPaintTexts), or 'all' when that set is not provable. Chart sheets
    // carry their chart in `charts` as well.
    for (const anchor of worksheet.charts ?? []) {
      for (const family of chartFontFamilies(anchor.chart)) this.addFamily(family);
      const texts = chartPaintTexts(anchor.chart, this.regionalFormat);
      if (texts === 'all') this.collector.decline();
      else for (const text of texts) this.collector.add(text);
    }
    // Pictures (raster, SVG, WMF/EMF) need no load-time demand: a metafile's
    // text records demand their own scalars when it plays (core
    // `bindMetafileFontDemand`).
    for (const anchor of worksheet.shapeGroups ?? []) for (const shape of anchor.shapes) this.shape(shape);
    for (const slicer of worksheet.slicers ?? []) {
      // The caption paints with the header face, items with the item-state
      // faces (renderer drawSlicerFrame); an element without a face paints
      // with the workbook default font, as a cell font naming none does.
      // In a Japanese session that is the theme's Japanese face if the default
      // font has a scheme, an East Asian face whatever that font's records say
      // (renderer resolvedThemeCellFont).
      const font0 = this.paintingFont(this.workbook.styles?.fonts?.[0]);
      const theme = japaneseThemeFace(font0, worksheet);
      const defaultFont = theme ? { charset: 0x80 } : font0;
      const defaultFace = theme || font0?.name?.trim() || undefined;
      if (defaultFace) this.addFamily(defaultFace);
      const header = slicer.style?.header;
      const itemStyles = [slicer.style?.selectedItemWithData, slicer.style?.unselectedItemWithData];
      for (const style of [header, ...itemStyles, slicer.style?.whole]) {
        if (style?.fontFamily) this.addFamily(style.fontFamily);
      }
      const face = (style: { readonly fontFamily?: string } | undefined) => style?.fontFamily ?? defaultFace;
      this.addText(slicer.caption, face(header), [], false, header?.fontFamily ? undefined : defaultFont);
      const unstyledItems = itemStyles.some((style) => !style?.fontFamily);
      for (const item of slicer.items) {
        this.addText(item.name, undefined, itemStyles.map(face));
        // An item state without a face paints with the default font's records
        // (its charset routes the item's CJK), as the caption does.
        if (unstyledItems && defaultFace) this.addText(item.name, defaultFace, [], false, defaultFont);
        for (const style of itemStyles) {
          const family = face(style);
          if (family) this.prove(family, item.name);
        }
      }
    }
  }

  private shape(shape: ShapeInfo): void {
    const text = shape.text;
    if (!text) return;
    // Vertical and WordArt-vertical text rotate or substitute vertical forms;
    // RTL paragraphs mirror neutral text (UAX #9; core demands the partners).
    if (text.vert !== undefined && !SHAPE_TEXT_VERTS.has(text.vert)) this.collector.decline();
    if (text.vert !== undefined && VERTICAL_FORM_SHAPE_TEXT.has(text.vert)) this.collector.add(VERTICAL_PRESENTATION_FORMS);
    for (const paragraph of text.paragraphs) {
      for (const run of paragraph.runs) {
        // An OMML equation paints a converted raster, whose glyphs reach no
        // document font, or nothing (renderer drawShapeText).
        if (run.type === 'math') continue;
        if (run.type !== 'text') continue;
        // Every slot the shape painter can select: the Latin face, and the
        // East Asian face that stacked (WordArt-vertical) text paints CJK
        // characters with (renderer drawShapeStackedText). The complex-script
        // slot is not painted by the XLSX shape renderer.
        // §21.1.2.3.10 `a:sym` paints the run's F0-shifted symbol codes.
        const family = run.fontFace?.trim() || undefined;
        const eastAsian = run.fontFaceEa?.trim();
        const symbol = run.fontFaceSym?.trim();
        if (family) this.addFamily(family);
        if (eastAsian) this.addFamily(eastAsian);
        if (symbol) this.addFamily(symbol);
        this.addText(run.text, family, [symbol], false, { charset: run.fontCharset });
        // Stacked text paints it without the charset, a record of `a:latin`.
        if (eastAsian && eastAsian !== family && text.vert?.startsWith('wordArtVert')) this.addText(run.text, eastAsian);
        else if (eastAsian) this.prove(eastAsian, run.text);
      }
      // The list marker's own face (`a:buFont`); without one it takes the
      // text's.
      const { bullet } = paragraph;
      if (bullet?.type === 'char' || bullet?.type === 'autoNum') {
        const first = paragraph.runs.find((run) => run.type === 'text' && run.text !== '') as
          Extract<(typeof paragraph.runs)[number], { type: 'text' }> | undefined;
        const own = bullet.fontFamily?.trim();
        const family = own || first?.fontFace?.trim() || undefined;
        if (family) this.addFamily(family);
        this.addText(bullet.type === 'char' ? bullet.char : listNumberScalars(bullet.numType), family,
          [], false, own ? undefined : { charset: first?.fontCharset });
      }
    }
  }

  /** The demand accumulated since the previous call, or null when it adds
   * no family, no scalar and no scope. */
  take(): FontSessionDemand | null {
    const scalars = this.collector.result();
    const becameAll = scalars === 'all' && !this.all;
    const newScalars = scalars === 'all' ? [] : scalars;
    // Script fallback families follow the text seen so far (cumulative).
    // Routed faces precede the generic script demand.
    const fallbackFamilies = [...new Set([...this.paintFaces, ...this.scripts.names()])]
      .filter((family) => !this.fallbacks.has(family));
    const families = [...this.freshFamilies.values()];
    if (!becameAll && newScalars.length === 0 && families.length === 0 && fallbackFamilies.length === 0) return null;
    const substituteScripts = Object.create(null) as Record<string, readonly FontSubstituteScript[]>;
    for (const key of this.freshFamilies.keys()) {
      substituteScripts[key] = Object.freeze([...(this.proven.get(key) ?? [])].sort());
    }
    const demand: FontSessionDemand = Object.freeze({
      families: Object.freeze(families),
      fallbackFamilies: Object.freeze(fallbackFamilies),
      scalars: this.all || becameAll ? 'all' : Object.freeze(newScalars),
      substituteScripts: Object.freeze(substituteScripts),
    });
    for (const family of fallbackFamilies) this.fallbacks.add(family);
    if (scalars === 'all') this.all = true;
    else for (const scalar of newScalars) this.committed.add(scalar);
    this.freshFamilies = new Map();
    if (!this.all) this.collector = this.newCollector();
    return demand;
  }
}

/** Metafile pictures demand their text's scalars when they play (core
 * `bindMetafileFontDemand`). */
export { metafileFontDemand } from '@silurus/ooxml-core/internal/metafile-font-demand';
