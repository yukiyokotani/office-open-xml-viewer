/**
 * Cell font resolution: the faces bound to a worksheet and canvas, font stacks, theme faces and
 * the maximum digit width.
 */
import { inheritCellFontLanguage, usesJapaneseCellFonts } from '../internal/cell-font-language.js';
import {
  type CjkLang, activeFontSet, isHTMLCanvas, substituteEntryCoversText, type FontSubstituteScript,
  PT_TO_PX, cjkLangFromCharset, genericClassFromSpreadsheetFamily, cjkFallbackChain,
  NON_CJK_SANS_FALLBACKS, createSymbolFaceOracle, type SymbolFaceOracle,
  type SymbolFaceOracleCache, canvasFontFaceBox, fontDrawsText,
} from '@silurus/ooxml-core';
import {
  quoteCssFontFamily, scopeServedFontFamilies,
} from '@silurus/ooxml-core/internal/css-font-family';
import {
  arabicFallbackGroup, containsArabicFallbackText,
} from '@silurus/ooxml-core/internal/font-stack';
import {
  containsCjkScript, fallbackFamilyList, fallbackScriptsOf, LATIN_GENERIC_FACES, nonCjkFallbackGroups,
  type ScriptFallbackGroup,
} from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { fontFamilyKey } from '@silurus/ooxml-core/internal/font-sources';
import type { Worksheet, CellFont, CellXf, XlsxLoadedFontSources } from '../types.js';
import type { FormattedCell } from '../number-format.js';
import { GridGeometry } from '../internal/grid-geometry.js';
import { MDW_FALLBACK } from '../internal/grid-metrics.js';

// A cell font naming no face paints the generic sans chain; no named face is
// chosen in its place. The generic class of a named face comes from its
// `<font><family>` record (§18.8.18), its CJK language from `<charset>`.
// A family that an application font source (`LoadOptions.fonts`) actually
// loaded for the authored face (Calibri → Carlito, …) follows it; that
// optional route is threaded per worksheet/canvas below. No named face
// inherits a substitute merely because its authored font is unavailable.
// Arabic fallbacks enter a run's stack only when its text contains Arabic;
// Noto Naskh Arabic also carries Latin glyphs, so putting it in every sans
// stack would change the fallback class of ordinary Latin text.
// The trailing non-CJK Noto faces (Hebrew / Thai / Devanagari, plus "Noto Sans"
// for Cyrillic) extend the same per-glyph fallback idea to the other
// non-Latin, non-CJK scripts: any such codepoint resolves to a real web font
// (loaded opt-in from a font source) instead of an OS face or tofu. CJK is NOT
// appended here — shared Han glyphs differ in shape per language, so the
// correct Noto CJK is chosen per cell from the cell's font name; see
// fontStackFor() / cssTailFor().
// Viewer labels and standalone Unicode symbols keep their own sans stack.
// They do not use the workbook's column metrics.
const NON_CJK_SANS_TAIL = `"${NON_CJK_SANS_FALLBACKS[0]}", "${LATIN_GENERIC_FACES.sans}", sans-serif, ${
  NON_CJK_SANS_FALLBACKS.slice(1).map((n) => `"${n}"`).join(', ')}`;
export const DEFAULT_FONT_FAMILY = NON_CJK_SANS_TAIL;
/** Shape-text families proven present in a canvas's realm
 * (RenderViewportOptions.installedFontFamilies). */
export const installedFamiliesByContext = new WeakMap<object, ReadonlySet<string>>();
type NormalFontBinding = {
  family: string | null;
  hasDeclaredFace: boolean;
  canvasMdw?: number;
  /** {@link normalFontSpaceWidth}, measured at the first indented cell. */
  spaceWidth?: number;
};
const normalFontBindingByWorksheet = new WeakMap<Worksheet, NormalFontBinding>();
type LoadedSubstitutions = XlsxLoadedFontSources['substitutions'];
const NO_ALIASES: ReadonlyMap<string, string> = new Map();
export const fontSourcesByContext = new WeakMap<object, XlsxLoadedFontSources>();
const fontSourcesByWorksheet = new WeakMap<Worksheet, XlsxLoadedFontSources>();
const fontSourceFingerprints = new WeakMap<XlsxLoadedFontSources, string>();
const fontSourceKeyByWorksheet = new WeakMap<Worksheet, string>();

/** Content identity of a loaded snapshot: every ensure publishes a new
 *  snapshot object, so geometry invalidates only when the substitutions or
 *  aliases that stacks read actually changed. */
function fontSourceFingerprint(sources: XlsxLoadedFontSources | undefined): string {
  if (!sources) return '';
  let key = fontSourceFingerprints.get(sources);
  if (key === undefined) {
    key = JSON.stringify([
      [...sources.substitutions].map(([family, sub]) => [family, sub.family, sub.script ?? '']).sort(),
      [...sources.regularAliases].sort(),
      [...sources.families].sort(),
    ]);
    fontSourceFingerprints.set(sources, key);
  }
  return key;
}

function bindFontSources(worksheet: Worksheet, sources: XlsxLoadedFontSources | undefined): boolean {
  const key = fontSourceFingerprint(sources);
  const changed = (fontSourceKeyByWorksheet.get(worksheet) ?? '') !== key;
  fontSourceKeyByWorksheet.set(worksheet, key);
  if (sources) fontSourcesByWorksheet.set(worksheet, sources);
  else fontSourcesByWorksheet.delete(worksheet);
  return changed;
}

function regularAliasOf(sources: XlsxLoadedFontSources | undefined, name: string | null | undefined): string | undefined {
  return name ? (sources?.regularAliases ?? NO_ALIASES).get(name.trim().toLocaleLowerCase('en-US')) : undefined;
}
type ResolvedThemeCellFont = {
  family: string | null; weight: number;
  /** The records of `family` when it is not the cell font's own name. */
  fontData?: XlsxFontData;
};
/** The face the workbook's default font paints with ({@link defaultCellFont}):
 *  a cell font naming no face paints with it, so its records travel along. */
type WorkbookDefaultFace = { readonly name: string; readonly data: XlsxFontData };
type ThemeCellFontState = Pick<Worksheet, 'themeJapaneseMajorFont' | 'themeJapaneseMinorFont'> & {
  japanese: boolean;
  defaultFace?: WorkbookDefaultFace;
  cache: Map<string, ResolvedThemeCellFont>;
};
// A live caller-owned canvas must not retain a worksheet's cell/resource graph
// after workbook destruction or cache eviction. Bind only two theme names, the
// session language snapshot, and at most eight resolved style combinations.
export const themeCellFontByContext = new WeakMap<object, ThemeCellFontState>();
const themeCellFontByWorksheet = new WeakMap<Worksheet, ThemeCellFontState>();

function bindThemeCellFontState(ctx: CanvasRenderingContext2D, worksheet: Worksheet): void {
  const japanese = usesJapaneseCellFonts(worksheet);
  let state = themeCellFontByWorksheet.get(worksheet);
  const defaultFont = defaultCellFont(worksheet);
  const defaultName = defaultFont.family?.trim() || undefined;
  if (!state || state.japanese !== japanese
      || state.themeJapaneseMajorFont !== worksheet.themeJapaneseMajorFont
      || state.themeJapaneseMinorFont !== worksheet.themeJapaneseMinorFont
      || state.defaultFace?.name !== defaultName
      || (defaultName && state.defaultFace?.data.family !== defaultFont.fontData.family)
      || (defaultName && state.defaultFace?.data.charset !== defaultFont.fontData.charset)) {
    state = { themeJapaneseMajorFont: worksheet.themeJapaneseMajorFont,
      themeJapaneseMinorFont: worksheet.themeJapaneseMinorFont, japanese, cache: new Map(),
      ...(defaultName ? { defaultFace: { name: defaultName, data: defaultFont.fontData } } : {}) };
    inheritCellFontLanguage(worksheet, state);
    themeCellFontByWorksheet.set(worksheet, state);
  }
  themeCellFontByContext.set(ctx, state);
}

function bindNormalFontState(
  worksheet: Worksheet,
  fontSet: FontFaceSet | null, sources: XlsxLoadedFontSources | undefined,
  measureCtx?: CanvasRenderingContext2D,
): void {
  const face = defaultCellFont(worksheet).family;
  const family = face
    ? `${face.trim().toLocaleLowerCase('en-US')}:${
      worksheet.defaultFontBold ? 700 : 400}:${worksheet.defaultFontItalic ? 'italic' : 'normal'}`
    : null;
  const hasDeclaredFace = face ? hasDeclaredFamilyFace(face, fontSet) : false;
  // A default font naming no face (a stylesheet that names none) still
  // paints cells with its stack: MDW measures that stack too.
  const canvasMdw = measureCtx && worksheet.defaultFontSize
    ? wholeDigitWidth(defaultFontAdvance(DIGITS, worksheet, sources, measureCtx))
    : undefined;
  const next = { family, hasDeclaredFace, canvasMdw };
  const old = normalFontBindingByWorksheet.get(worksheet);
  // A popup can use another FontFaceSet for the same worksheet, and loaded
  // faces can change. Either change can alter MDW while the worksheet's
  // cached grid geometry still has the previous column widths.
  if (!old || old.family !== next.family || old.hasDeclaredFace !== next.hasDeclaredFace
      || old.canvasMdw !== next.canvasMdw) GridGeometry.invalidate(worksheet);
  normalFontBindingByWorksheet.set(worksheet, next);
}

/** What the cells painted under one bind share: the family list per face and
 *  script coverage ({@link cellFontFamilies}) and the widest digit of the
 *  workbook's default font ({@link exactDigitAdvance}). They follow from the
 *  bound font sources and the faces loaded at the bind, so each bind starts anew. */
interface CellFontMemo {
  readonly families: Map<string, string>;
  defaultDigit?: { readonly css: string; readonly advance: number };
  /** {@link cellFontBoxEm} by CSS font. */
  readonly boxes: Map<string, number | undefined>;
  /** {@link padWidth} by canvas font and pad. */
  readonly pads: Map<string, number>;
}
const cellFontMemoByContext = new WeakMap<object, CellFontMemo>();

/** Bind a canvas's font state for a worksheet: its realm's font sources,
 * symbol oracle and shape-face presence are scoped to the canvas, not the
 * process: popups and workers have distinct FontFaceSets. */
export function bindXlsxCanvasFonts(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  installedFamilies?: ReadonlySet<string>,
  fontSources?: XlsxLoadedFontSources,
  symbolFaces?: SymbolFaceOracleCache,
): void {
  cellFontMemoByContext.set(ctx, { families: new Map(), boxes: new Map(), pads: new Map() });
  bindThemeCellFontState(ctx, worksheet);
  // Symbol-font codes are judged in this context's realm: by the workbook's
  // oracle, kept while the realm's faces are unchanged, or by one of this
  // bind alone (core symbol-face.ts, symbol-face-cache.ts).
  symbolFacesByContext.set(ctx, symbolFaces ? symbolFaces.oracleFor(ctx) : createSymbolFaceOracle(ctx));
  if (bindFontSources(worksheet, fontSources)) GridGeometry.invalidate(worksheet);
  if (fontSources) fontSourcesByContext.set(ctx, fontSources);
  else fontSourcesByContext.delete(ctx);
  const fontSet = (isHTMLCanvas(ctx.canvas) ? ctx.canvas.ownerDocument?.fonts : undefined)
    ?? activeFontSet();
  bindNormalFontState(worksheet, fontSet, fontSources, ctx);
  if (installedFamilies) installedFamiliesByContext.set(ctx, installedFamilies);
  else installedFamiliesByContext.delete(ctx);
}

const symbolFacesByContext = new WeakMap<object, SymbolFaceOracle>();

/** The symbol oracle bound to `ctx` (bindXlsxCanvasFonts), or one of
 *  this context alone when it was never bound. */
export function symbolOracle(ctx: CanvasRenderingContext2D): SymbolFaceOracle {
  let oracle = symbolFacesByContext.get(ctx);
  if (!oracle) {
    oracle = createSymbolFaceOracle(ctx);
    symbolFacesByContext.set(ctx, oracle);
  }
  return oracle;
}

export function contextRegularAlias(ctx: CanvasRenderingContext2D, name: string | null | undefined): string | undefined {
  return regularAliasOf(fontSourcesByContext.get(ctx), name);
}

export function contextSubstitutions(ctx: CanvasRenderingContext2D): LoadedSubstitutions | undefined {
  return fontSourcesByContext.get(ctx)?.substitutions;
}

/** A font-family list bound to `ctx` with this realm's served families
 *  scoped: font sources register their faces under the workbook session's
 *  private families (core source-session.ts), never under the real names,
 *  so another open document's faces are never selected for this one. */
export function contextScoped(ctx: CanvasRenderingContext2D, families: string): string {
  return scopeServedFontFamilies(families, fontSourcesByContext.get(ctx)?.families);
}

/** Bind a worksheet's font sources without a canvas (main-realm geometry). */
export function bindXlsxWorksheetFonts(
  worksheet: Worksheet, fontSources?: XlsxLoadedFontSources,
): void {
  if (bindFontSources(worksheet, fontSources)) GridGeometry.invalidate(worksheet);
  bindNormalFontState(worksheet, activeFontSet(), fontSources);
}

/** Keep a viewer-owned column metric after local font binding. The main realm
 * owns hit testing; a worker may have a different FontFaceSet and must not
 * silently replace the scalar while rendering the same worksheet. */
export function pinXlsxGridGeometry(worksheet: Worksheet, mdw?: number): void {
  if (mdw === undefined) return;
  if (!Number.isFinite(mdw) || mdw <= 0) {
    throw new Error('XLSX maximum digit width must be a finite positive number');
  }
  GridGeometry.forWorksheet(worksheet, mdw);
}

/** The font data a SpreadsheetML `<font>` records for its face: `<family>`
 * (§18.8.18, ST_FontFamily §18.18.94) and `<charset>`. The stack is chosen
 * from these, never from the face name; a font without them takes the sans
 * class and the workbook's CJK fallback. */
export interface XlsxFontData {
  readonly family?: number;
  readonly charset?: number;
}

const LATIN_TEXT = /^[\0-\u024F]*$/;
/** Every character that can prove a text for the one scoped substitute script
 *  (core substitute-script.ts). */
const ARABIC_SCRIPT_EXTENSIONS = /\p{Script_Extensions=Arabic}/u;

/**
 * The script coverage of a text that chooses its font stack: which fallback
 * scripts it holds and whether a script-scoped substitute may paint it. It
 * does not depend on the face, so one text resolved under several faces (the
 * base context of a cluster continued by runs in other faces) is scanned once.
 * Each answer is computed on first use.
 */
export class XlsxTextCoverage {
  /** The answers below as a key: texts of one key take the same stack under
   *  one face. Text up to Latin Extended-B, the common cell, has none of the
   *  scripts and is told by one test. Undefined for text holding Arabic, whose
   *  scoped substitute is judged by the text itself. */
  get key(): string | undefined {
    if (LATIN_TEXT.test(this.text)) return '';
    if (this.arabic || ARABIC_SCRIPT_EXTENSIONS.test(this.text)) return undefined;
    return `${this.greekCyrillic ? 'greek-cyrillic ' : ''}${this.scripts.join(' ')}`;
  }
  #cjk?: boolean;
  #arabic?: boolean;
  #greekCyrillic?: boolean;
  #scripts?: ReturnType<typeof fallbackScriptsOf>;
  readonly #substitute = new Map<FontSubstituteScript, boolean>();
  constructor(readonly text: string) {}
  get cjk(): boolean { return this.#cjk ??= containsCjkScript(this.text); }
  get arabic(): boolean { return this.#arabic ??= containsArabicFallbackText(this.text); }
  get greekCyrillic(): boolean {
    return this.#greekCyrillic ??= /[\p{Script=Greek}\p{Script=Cyrillic}]/u.test(this.text);
  }
  get scripts(): ReturnType<typeof fallbackScriptsOf> { return this.#scripts ??= fallbackScriptsOf(this.text); }
  /** Whether a loaded substitute (script-scoped or not) may paint this text. */
  substituteCovers(entry: Readonly<{ script?: FontSubstituteScript }>): boolean {
    if (!entry.script) return true;
    let covers = this.#substitute.get(entry.script);
    if (covers === undefined) {
      covers = substituteEntryCoversText(entry, this.text, 'any');
      this.#substitute.set(entry.script, covers);
    }
    return covers;
  }
}

/**
 * CSS font-family TAIL (everything after the cell's named face) for an xlsx
 * cell. A cell font naming no face paints with the workbook's default font
 * (cachedThemeCellFont); with none here, it takes the generic sans chain. A
 * family that a font source loaded for the authored face
 * (`substitutions`, keyed per authored family; a script-scoped substitute only
 * for text of its script) leads the generic fallback of the face's class; no
 * other named face is substituted. For a CJK face the matching Noto CJK
 * leads so shared Han glyphs take the document language's shapes; see
 * core/fonts/scripts.ts. Exported for unit testing.
 */
export function cssTailFor(
  name: string | null | undefined,
  fallback?: CjkLang,
  substitutions?: LoadedSubstitutions,
  text: string | XlsxTextCoverage = '',
  fontData?: XlsxFontData,
): string {
  const coverage = typeof text === 'string' ? new XlsxTextCoverage(text) : text;
  const authored = name?.trim() || null;
  const cjk = authored ? cjkLangFromCharset(fontData?.charset) : null;
  const generic = authored ? genericClassFromSpreadsheetFamily(fontData?.family) : null;
  // The stack is assembled from tokens, never by splicing a joined string.
  // The authored face's loaded substitute (design §3.6: data from loaded
  // faces, no vendor table). A cell font naming no face has none.
  const loaded = authored ? substitutions?.get(fontFamilyKey(authored)) : undefined;
  const substitute = loaded && coverage.substituteCovers(loaded) ? loaded.family : undefined;
  const serif = generic === 'serif';
  const families: string[] = [];
  if (cjk) {
    // CJK Noto leads for the authored region (a native Noto CJK name a source
    // serves under its distribution name leads it); Latin glyphs a CJK face
    // lacks fall back by the matching generic class, never to an unrelated
    // Office substitute.
    if (substitute) families.push(substitute);
    families.push(...cjkFallbackChain(cjk, serif ? 'serif' : 'sans').filter((family) => family !== substitute));
  } else {
    if (substitute) families.push(substitute);
  }
  // A CJK face's own region chain already precedes; the workbook's Han
  // fallback joins only a non-CJK face.
  const regional = !cjk && fallback ? cjkFallbackChain(fallback, serif ? 'serif' : 'sans') : [];
  const classGroups = generic === 'mono' && !cjk ? [] : nonCjkFallbackGroups(serif ? 'serif' : 'sans');
  const arabic: ScriptFallbackGroup[] = coverage.arabic ? [arabicFallbackGroup(serif)] : [];
  const keyword = generic === 'mono' && !cjk ? 'monospace' : serif ? 'serif' : 'sans-serif';
  // Use the host generic for the recorded class (for a non-CJK face, its
  // Latin face first: core LATIN_GENERIC_FACES) after the authored face
  // and any loaded substitute. A script fallback installed for coverage
  // can have wider digits, changing both the default font’s maximum digit width and
  // which values fit in fixed columns. Promote only scripts in this cell.
  const regionalGroup: ScriptFallbackGroup[] = regional.length ? [{ script: 'cjk', families: regional }] : [];
  // The first group is also the Greek and Cyrillic coverage requested
  // by ScriptPreloadAccumulator. Retain it ahead of the generic there.
  const promote = !cjk && classGroups.length > 0 && coverage.greekCyrillic;
  if (promote) families.push(...classGroups[0]!.families);
  const rest = [...(promote ? classGroups.slice(1) : classGroups), ...regionalGroup, ...arabic];
  // Each family appears once, at its first place.
  const seen = new Set<string>();
  const once = (names: readonly string[]) => names.filter((name) => !seen.has(name) && !!seen.add(name));
  return fallbackFamilyList({
    lead: once(families),
    ...(cjk || authored === LATIN_GENERIC_FACES[generic ?? 'sans'] ? {} : { latin: generic ?? 'sans' }),
    generic: keyword,
    after: rest.map((group) => ({ script: group.script, families: once(group.families) })),
  }, coverage.scripts);
}

/** Full CSS font-family list for a cell font name (named face first). The
 * consumer-selected region is relevant only to Han glyphs; authored CJK font
 * names remain authoritative for every string. */
export function fontStackFor(
  name: string | null | undefined,
  cjkFallback?: CjkLang,
  text: string | XlsxTextCoverage = '',
  substitutions?: LoadedSubstitutions,
  regularAlias?: string,
  fontData?: XlsxFontData,
): string {
  const normalized = name?.trim();
  const coverage = typeof text === 'string' ? new XlsxTextCoverage(text) : text;
  const fallback = coverage.cjk ? cjkFallback : undefined;
  const regularPart = regularAlias && regularAlias.toLocaleLowerCase('en-US') !== normalized?.toLocaleLowerCase('en-US')
    ? `${quoteCssFontFamily(regularAlias)}, ` : '';
  return normalized
    ? `${quoteCssFontFamily(normalized)}, ${regularPart}${cssTailFor(normalized, fallback, substitutions, coverage, fontData)}`
    : cssTailFor(null, fallback, substitutions, coverage);
}

export const DEFAULT_FONT_SIZE = 11;

/** Measure the Max Digit Width (ECMA-376 §18.3.1.13) for an arbitrary font
 *  using Canvas2D. The maximum of `measureText('0'..'9').width` is taken.
 *  Round to integer CSS pixels, using Windows Excel as the layout reference
 *  independently of the viewer OS.
 *
 *  A bound worksheet caches the measured scalar for its current owner; each
 *  rebind refreshes it after font preflight, without retaining that Canvas.
 *  Direct calls measure afresh in the current realm. */
export function computeMdw(
  family: string, sizePt: number,
  substitutions?: LoadedSubstitutions,
  weight: 400 | 700 = 400,
  style: 'normal' | 'italic' = 'normal',
  ownerCtx?: CanvasRenderingContext2D,
  regularAlias?: string,
  servedFamilies?: ReadonlyMap<string, string>,
  fontData?: XlsxFontData,
): number {
  return wholeDigitWidth(maxFontAdvance(DIGITS, family, sizePt, substitutions, weight, style,
    ownerCtx, regularAlias, servedFamilies, fontData));
}

const wholeDigitWidth = (advance: number | undefined): number => Math.round(advance ?? 0) || MDW_FALLBACK;

const DIGITS = '0123456789';

/** The widest advance of the characters of `chars` in the context's font. */
function widestAdvance(ctx: Pick<CanvasRenderingContext2D, 'measureText'>, chars: string): number {
  let widest = 0;
  for (const char of chars) widest = Math.max(widest, ctx.measureText(char).width);
  return widest;
}

/** The widest digit advance in the context's font. */
export const maxDigitAdvance = (ctx: CanvasRenderingContext2D): number => widestAdvance(ctx, DIGITS);

/** The widest digit advance of `font` at its exact size, the size the column
 *  grid measures the default font at. `painted` is that of the context's font,
 *  which is `font` at the size it paints and stays set. */
export function exactDigitAdvance(
  ctx: CanvasRenderingContext2D, font: CellFont, cjkFallback: CjkLang | undefined, painted: number,
): number {
  const css = buildFont(ctx, font, 1, cjkFallback, '0', font.size * PT_TO_PX);
  const bound = cellFontMemoByContext.get(ctx)?.defaultDigit;
  if (bound?.css === css) return bound.advance;
  const previous = ctx.font;
  ctx.font = css;
  // Often the painted size is the exact one.
  const advance = ctx.font === previous ? painted : maxDigitAdvance(ctx);
  ctx.font = previous;
  return advance;
}

/** The widest advance of `chars` in a font, in CSS px at its exact size;
 *  undefined without a measuring context. */
function maxFontAdvance(
  chars: string,
  family: string, sizePt: number,
  substitutions: LoadedSubstitutions | undefined,
  weight: 400 | 700,
  style: 'normal' | 'italic',
  ownerCtx: CanvasRenderingContext2D | undefined,
  regularAlias: string | undefined,
  servedFamilies: ReadonlyMap<string, string> | undefined,
  fontData: XlsxFontData | undefined,
): number | undefined {
  const sizePx = sizePt * PT_TO_PX;
  // A viewer-owned context resolves CSS faces in its own Document (which may
  // be a popup). Direct calls without an owner use an off-DOM canvas.
  const canvas = ownerCtx ? null : (typeof OffscreenCanvas !== 'undefined')
    ? new OffscreenCanvas(1, 1)
    : (typeof document !== 'undefined' ? document.createElement('canvas') : null);
  const ctx = ownerCtx ?? canvas?.getContext('2d');
  if (!ctx) return undefined;
  // Quote the family so multi-word names like "Meiryo UI" parse as one face.
  const stylePrefix = weight !== 400 || style !== 'normal' ? `${style} ${weight} ` : '';
  if (ownerCtx) ctx.save();
  try {
    const css = `${stylePrefix}${sizePx}px ${scopeServedFontFamilies(
      fontStackFor(family, undefined, '', substitutions, regularAlias, fontData),
      servedFamilies)}`;
    ctx.font = css;
    const advance = widestAdvance(ctx, chars);
    const memo = ownerCtx && chars === DIGITS ? cellFontMemoByContext.get(ownerCtx) : undefined;
    if (memo) memo.defaultDigit = { css, advance };
    return advance;
  } finally {
    // The caller may continue measuring or painting with this same context.
    if (ownerCtx) ctx.restore();
  }
}

function hasDeclaredFamilyFace(family: string, fontSet: FontFaceSet | null): boolean {
  if (!fontSet || typeof fontSet[Symbol.iterator] !== 'function') return false;
  const requested = family.trim().toLocaleLowerCase('en-US');
  for (const face of fontSet) {
    if (face.family.trim().replace(/^(['"])(.*)\1$/u, '$2').toLocaleLowerCase('en-US') === requested) return true;
  }
  return false;
}

type DefaultFontFacts = Pick<Worksheet,
  'defaultFontFamily' | 'defaultFontSize' | 'defaultFontBold' | 'defaultFontItalic'
  | 'defaultFontFamilyClass' | 'defaultFontCharset'
  | 'themeJapaneseMajorFont' | 'themeJapaneseMinorFont'>;

/** The face the workbook's default font (`<fonts>[0]`, §18.8.23) paints a cell
 *  with, and its records: the same theme step as every scheme-marked cell
 *  ({@link resolvedThemeCellFont}), so the units measured in this font (column
 *  digit width, indent space) and the text of its cells use one face. */
function defaultCellFont(ws: DefaultFontFacts): ResolvedThemeCellFont & { fontData: XlsxFontData } {
  // The scheme of the font is an internal wire field, outside the public model.
  const { __defaultFontScheme: scheme } = ws as { __defaultFontScheme?: CellFont['scheme'] };
  const selected = resolvedThemeCellFont({
    name: ws.defaultFontFamily ?? null, scheme,
    bold: ws.defaultFontBold === true, italic: ws.defaultFontItalic === true,
  }, ws);
  return { ...selected, fontData: selected.fontData
    ?? { family: ws.defaultFontFamilyClass, charset: ws.defaultFontCharset } };
}

/** {@link maxFontAdvance} in the workbook's default font. */
function defaultFontAdvance(
  chars: string, ws: DefaultFontFacts, sources: XlsxLoadedFontSources | undefined,
  ownerCtx?: CanvasRenderingContext2D,
): number | undefined {
  const { family, fontData } = defaultCellFont(ws);
  return maxFontAdvance(chars, family ?? '', ws.defaultFontSize ?? DEFAULT_FONT_SIZE,
    sources?.substitutions, ws.defaultFontBold ? 700 : 400, ws.defaultFontItalic ? 'italic' : 'normal',
    ownerCtx, regularAliasOf(sources, family), sources?.families, fontData);
}

/** Resolve the Max Digit Width from the workbook's default font face
 *  (`<fonts>[0]`, as Excel sizes columns). ECMA-376 §18.3.1.13 defines the
 *  source digit metric, measured on the face Canvas paints the cells with
 *  (the installed face, or an application font source's face), so column
 *  widths and painted text never disagree. A default font naming no face measures the stack its cells paint with; without a default
 *  font size (or a measuring context), use the conventional 8 px fallback. */
export function getMdwForWorksheet(ws: DefaultFontFacts): number {
  if (!ws.defaultFontSize) return MDW_FALLBACK;
  return normalFontBindingByWorksheet.get(ws as Worksheet)?.canvasMdw
    ?? wholeDigitWidth(defaultFontAdvance(DIGITS, ws, fontSourcesByWorksheet.get(ws as Worksheet)));
}

/** The advance of a space in the workbook's default font, in whole CSS px at
 *  100 %, rounded as the column grid rounds the digit width of that font. */
function normalFontSpaceWidth(ctx: CanvasRenderingContext2D, ws: Worksheet): number {
  const binding = normalFontBindingByWorksheet.get(ws);
  if (binding?.spaceWidth !== undefined) return binding.spaceWidth;
  const width = Math.round(defaultFontAdvance(' ', ws, fontSourcesByWorksheet.get(ws), ctx) ?? 0);
  if (binding) binding.spaceWidth = width;
  return width;
}

/**
 * The indent of a cell in canvas px. ECMA-376 §18.8.1 `alignment@indent`: one
 * level is three spaces "of the normal style font", whose width "is defined by
 * the font". Windows Excel under Calibri 11 paints a left- or right-aligned
 * value three space advances further in per level, and takes the same width
 * from the text area of a number (control workbook of issue #2592). The font
 * measured is the first one, `<fonts>[0]`, as for the column width, not the one
 * the Normal style names: with Calibri 11 first and Arial 20 in the Normal style
 * Windows Excel indents a level by 7.6 pt, with the two exchanged by 16.6 pt.
 * Three spaces are 7.5 pt in Calibri 11 and 16.7 pt in Arial 20.
 */
export function cellIndentPx(ctx: CanvasRenderingContext2D, ws: Worksheet, xf: CellXf, cs: number): number {
  return xf.indent ? xf.indent * 3 * normalFontSpaceWidth(ctx, ws) * cs : 0;
}

/** The side an indent is taken from: the edge the text is aligned to. A
 *  General number is right-aligned, so its indent is on the right (Excel, the
 *  same control workbook). Any other General value keeps it on the left. */
function indentSides(xf: CellXf, alignH: string, indentPx: number): { left: number; right: number } {
  if (alignH === 'right') return { left: 0, right: indentPx };
  return { left: alignH === 'left' || !xf.alignH ? indentPx : 0, right: 0 };
}

/** The advance of a number format's pad (or of the space standing for it) in
 *  the canvas's font. The cells of a column share both, so one measurement
 *  serves them all. */
function padWidth(ctx: CanvasRenderingContext2D, pad: string): number {
  const memo = cellFontMemoByContext.get(ctx)?.pads;
  const key = `${pad}|${ctx.font}`;
  let width = memo?.get(key);
  if (width === undefined) memo?.set(key, width = ctx.measureText(pad).width);
  return width ?? ctx.measureText(pad).width;
}

/** What a cell keeps free beside its text: the indent (`authored`) and, on the
 *  aligned edge, the width that the number format's `_x` pad has beyond the
 *  space standing for it in a number's text. `ctx.font` is the cell's font. */
export function cellInsets(
  ctx: CanvasRenderingContext2D, xf: CellXf, alignH: string, indentPx: number, formatted: FormattedCell,
): { left: number; right: number; authored: number } {
  let { left, right } = indentSides(xf, alignH, indentPx);
  const authored = left + right;
  const pad = alignH === 'right' ? formatted.pads?.end
    : alignH === 'center' || alignH === 'centerContinuous' ? undefined : formatted.pads?.start;
  if (pad) {
    const width = padWidth(ctx, pad) - (formatted.pads?.inText ? padWidth(ctx, ' ') : 0);
    if (alignH === 'right') right += width;
    else left += width;
  }
  return { left, right, authored };
}

/** Worksheet-lifetime geometry snapshot. Font loading completes before a
 * worksheet reaches paint; explicit model mutations invalidate this snapshot. */
export function getGridGeometryForWorksheet(ws: Worksheet): GridGeometry {
  return GridGeometry.forWorksheetMeasured(ws, () => getMdwForWorksheet(ws));
}

/** Excel for Mac 16.113.2 and Windows Excel 16.0.20430 (Japanese UI,
 * with Japanese editing enabled on Windows) select the theme's Jpan face for
 * the whole scheme-marked cell, including Latin glyphs. Controlled Excel PDFs
 * covered minor/major, Calibri/Arial authored names, Latin/Japanese/mixed text,
 * regular/bold/italic, Gothic/Mincho themes, absent Jpan, and absent scheme.
 * Missing scheme or Jpan retained the authored name; major Light/Demibold
 * retained their named weight even with bold. Italic retained the theme family.
 *
 * SpreadsheetML name/scheme (§18.8.29/§18.8.35) and DrawingML's supplemental
 * font (CT_SupplementalFont) encode the choices, not Excel's UI/editing language.
 * This is observed Office behavior, not a normative rule for every locale.
 * Snapshot navigator.language starting with 'ja' when opening the workbook as
 * the declared proxy on every OS. Layout and paint keep that choice until the
 * workbook is re-opened, including sheets loaded later and worker projections.
 * Non-Japanese Windows UI remains unverified. Keeping the authored name for
 * non-ja viewers is library policy: default Office themes commonly include
 * Jpan. The proxy cannot recover a producer's different UI/editing language
 * from the workbook. */
export function resolvedThemeCellFont(
  font: Pick<CellFont, 'name' | 'scheme' | 'bold' | 'italic'>,
  worksheet?: Pick<Worksheet, 'themeJapaneseMajorFont' | 'themeJapaneseMinorFont'>,
): ResolvedThemeCellFont {
  const fallback = { family: font.name, weight: font.bold ? 700 : 400 };
  if (!usesJapaneseCellFonts(worksheet)) return fallback;
  const themeFace = themeFaceForCellFont(font, worksheet);
  if (!themeFace) return fallback;

  // Library policy: the theme face takes the cell's requested weight, and
  // CSS font matching picks the installed face of that weight or synthesizes
  // it, the same for every face. Excel keeps a theme face's own Light or
  // Regular weight for a bold cell and strokes it (Windows Excel 16.0.20430
  // PDF controls: 2 Tr, em / 35); which weights a face has is not knowable
  // from the document, so that rule is not reproduced.
  // The theme lists the face for the script Jpan, so it is an East Asian face
  // (charset 0x80) whatever the cell font's own records say.
  return { family: themeFace, weight: fallback.weight, fontData: { charset: 0x80 } };
}

function themeFaceForCellFont(
  font: Pick<CellFont, 'scheme'>,
  worksheet?: Pick<Worksheet, 'themeJapaneseMajorFont' | 'themeJapaneseMinorFont'>,
): string | undefined {
  return font.scheme === 'major' ? worksheet?.themeJapaneseMajorFont
    : font.scheme === 'minor' ? worksheet?.themeJapaneseMinorFont : undefined;
}

export function cachedThemeCellFont(font: CellFont, state?: ThemeCellFontState): ResolvedThemeCellFont {
  const themeFace = state?.japanese && themeFaceForCellFont(font, state);
  if (!state || !themeFace) {
    // A font naming no face paints with the workbook's default font (CSV and
    // a workbook whose font 0 names none keep the generic chain).
    const unnamed = !font.name?.trim() ? state?.defaultFace : undefined;
    return unnamed
      ? { family: unnamed.name, weight: font.bold ? 700 : 400, fontData: unnamed.data }
      : { family: font.name, weight: font.bold ? 700 : 400 };
  }
  // Two theme faces × four requested bold/italic combinations. Neither the
  // cached values nor the state contain a reference back to the worksheet.
  const key = `${font.scheme}:${font.bold ? 1 : 0}:${font.italic ? 1 : 0}`;
  let selected = state.cache.get(key);
  if (!selected) {
    selected = resolvedThemeCellFont(font, state);
    if (state.cache.size < 8) state.cache.set(key, selected);
  }
  return selected;
}

/** The fonts of a canvas that prints (internal/print). */
interface PrintFonts {
  readonly exact: boolean;
  readonly cjkFallback?: CjkLang;
  /** Height of a line in em, by font and by the face that it selects. */
  readonly lines: WeakMap<CellFont, number>;
  readonly faces: Map<string, number>;
}
const printFontsByContext = new WeakMap<object, PrintFonts>();
/** Size at which a face is measured; its line box scales with it. */
const MEASURED_PX = 1000;

/** From here on, lines of cell text in `ctx` are as high as the face that it draws
 *  says, not {@link cellLinePx}'s estimate for the screen. With `exact`, text has
 *  its stated size too: only on the screen is a size a whole number of pixels
 *  (11 pt is 14.67 px and not 15). Each bindXlsxCanvasFonts needs its own call. */
export function bindPrintFonts(ctx: CanvasRenderingContext2D, exact: boolean, cjkFallback?: CjkLang): void {
  printFontsByContext.set(ctx, { exact, cjkFallback, lines: new WeakMap(), faces: new Map() });
}

export const printsText = (ctx: CanvasRenderingContext2D): boolean => printFontsByContext.has(ctx);

/** The size in px at which `ctx` paints a font of `sizePt`. Without `exact`, a canvas
 *  that prints measures for the page, so its text is not smaller than there. */
export function cellFontPx(ctx: CanvasRenderingContext2D, sizePt: number, cs: number): number {
  const px = sizePt * PT_TO_PX * cs;
  const print = printFontsByContext.get(ctx);
  return print?.exact ? px : Math.max(1, Math.round(px), print ? px : 0);
}

/** Height in px of a line of cell text. */
export function cellLinePx(ctx: CanvasRenderingContext2D, font: CellFont, cs: number): number {
  const px = font.size * PT_TO_PX * cs;
  const print = printFontsByContext.get(ctx);
  return print ? fontLineEm(ctx, font) * (print.exact ? px : Math.round(px)) : Math.round(font.size * PT_TO_PX * 1.2 * cs);
}

/** Height in em of the line box that the canvas takes from the `hhea` or `OS/2`
 *  table of the face in which it draws the digits of `font`. */
export function fontLineEm(ctx: CanvasRenderingContext2D, font: CellFont): number {
  const print = printFontsByContext.get(ctx);
  let em = print?.lines.get(font);
  if (em !== undefined) return em;
  const css = buildFont(ctx, font, 1, print?.cjkFallback, '0', MEASURED_PX);
  em = print?.faces.get(css);
  if (em === undefined) {
    const previous = ctx.font;
    ctx.font = css;
    const { fontBoundingBoxAscent, fontBoundingBoxDescent } = ctx.measureText('0');
    ctx.font = previous;
    em = (fontBoundingBoxAscent + fontBoundingBoxDescent) / MEASURED_PX;
    print?.faces.set(css, em);
  }
  print?.lines.set(font, em);
  return em;
}

export function buildFont(
  ctx: CanvasRenderingContext2D, font: CellFont, cs = 1, cjkFallback?: CjkLang, text = '',
  /** The font size in px: the painted one unless a measurement needs another. */
  sizePx = cellFontPx(ctx, font.size, cs),
): string {
  const style = font.italic ? 'italic ' : '';
  const selected = cachedThemeCellFont(font, themeCellFontByContext.get(ctx));
  const weight = selected.weight === 400 ? '' : `${selected.weight} `;
  if ((font as SymbolCellFont).symbolUnicode) return `${style}${weight}${sizePx}px ${contextScoped(ctx, SYMBOL_UNICODE_FAMILIES)}`;
  return `${style}${weight}${sizePx}px ${cellFontFamilies(ctx, font, cjkFallback, text)}`;
}

/** The CSS family list `font` paints `text` with in `ctx`: its face, or for a
 *  font naming no face the workbook default font (cachedThemeCellFont). */
export function cellFontFamilies(ctx: CanvasRenderingContext2D, font: CellFont, cjkFallback?: CjkLang, text = ''): string {
  const selected = cachedThemeCellFont(font, themeCellFontByContext.get(ctx));
  // The style font's records describe its own face only.
  const fontData = selected.fontData
    ?? (selected.family?.trim() === font.name?.trim() ? { family: font.family, charset: font.charset } : undefined);
  // A page of cells asks for the same few lists over and over.
  const coverage = new XlsxTextCoverage(text);
  const memo = cellFontMemoByContext.get(ctx)?.families;
  const coverageKey = memo && coverage.key;
  const key = coverageKey === undefined ? undefined
    : `${coverageKey}|${cjkFallback}|${fontData?.family}|${fontData?.charset}|${selected.family ?? ''}`;
  let families = key === undefined ? undefined : memo!.get(key);
  if (families === undefined) {
    families = contextScoped(ctx, fontStackFor(
      selected.family, cjkFallback, coverage,
      contextSubstitutions(ctx),
      contextRegularAlias(ctx, selected.family),
      fontData,
    ));
    if (key !== undefined) memo!.set(key, families);
  }
  return families;
}

/** A cell or run font whose text converted from a symbol encoding
 *  (symbol-paint.ts): it keeps the authored face's size and line metrics but
 *  paints in {@link SYMBOL_UNICODE_FAMILIES}. Renderer-internal. */
export type SymbolCellFont = CellFont & { readonly symbolUnicode?: true };

/** Ascent and descent together, in em, of the authored face of `font`, converted
 *  symbol text included; undefined where that face does not paint. The route
 *  sentinels (core `fontDrawsText`) tell whether it does, being installed, a
 *  loaded web font or served by a font source under its own name, and
 *  `canvasFontFaceBox` measures it. The sentinels are loaded with the workbook's
 *  fonts; without them (or a reported box) the answer is undefined too.
 *
 *  A fallback face says nothing about the authored one: Noto Sans JP, a usual
 *  fallback for MS PGothic, has a box 1.45 times as high. Nor does a substitute
 *  a font source loads for it: substitutes are chosen by advance widths or by
 *  looks, and their vertical metrics need not match (core substitutions.ts). */
export function cellFontBoxEm(ctx: CanvasRenderingContext2D, font: CellFont): number | undefined {
  const { family, weight } = cachedThemeCellFont(font, themeCellFontByContext.get(ctx));
  const name = family?.trim();
  if (!name) return undefined;
  const alias = contextRegularAlias(ctx, name);
  const list = contextScoped(ctx, (alias ? [name, alias] : [name]).map(quoteCssFontFamily).join(', '));
  const css = `${font.italic ? 'italic ' : ''}${weight} 1px ${list}`;
  const boxes = cellFontMemoByContext.get(ctx)?.boxes;
  if (boxes?.has(css)) return boxes.get(css);
  const box = fontDrawsText(ctx, css, ' ') ? canvasFontFaceBox(ctx, css, ' ') : undefined;
  const em = box && box.ascent + box.descent;
  boxes?.set(css, em);
  return em;
}

/** The Unicode fallback face of converted symbol text: the sans class tail
 *  without the authored symbol family or its substitute (a symbol cmap would
 *  re-read a converted U+0020..U+00FF target as its own code). */
export const SYMBOL_UNICODE_FAMILIES = DEFAULT_FONT_FAMILY;
