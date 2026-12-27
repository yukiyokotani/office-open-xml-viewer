import type { CanvasFontRoute, ResolvedFontMetric } from '@silurus/ooxml-core';
import { localFontMetricShare, normalizeFontMetricFamily } from '@silurus/ooxml-core';
import { officeFarEastMeasuredBox } from '@silurus/ooxml-core/internal/office-auto-line';
import type { FontResolution } from '../layout/font-service.js';
import { EAST_ASIAN_RE, type TextLayoutService } from '../layout/text.js';
import { libreOfficeLineBox, LIBRARY_ABSENT_FAR_EAST_FACE_LINE, WORD_FAR_EAST_SINGLE_LINE_FACTOR, WORD_MISSING_GLYPH_LINE, WORD_NO_LEADING_LINE, type LibreOfficeLineBoxOptions } from '../layout/line-compatibility.js';

/** How a face's tables become a line box: Word's projection (OOXML), the same
 * without the face's line gap (WORD_NO_LEADING_LINE), the
 * plain hhea box of a producer's grid-snapped lines (`plainLineBoxes`), or
 * LIBREOFFICE_FONT_LINE_BOX for a producer's horizontal lines, snapped or not
 * (`libreOfficeLineBoxes`). */
export type FontLineBoxProjection = 'word' | 'word-no-leading' | 'plain' | 'libreoffice' | 'libreoffice-no-leading'
  | 'libreoffice-ms-word-grid' | 'libreoffice-ms-word-grid-no-leading';

/** The LIBREOFFICE_FONT_LINE_BOX options a projection names, or undefined
 * for Word's and the plain projection. */
export function libreOfficeProjectionOptions(projection: FontLineBoxProjection): LibreOfficeLineBoxOptions | undefined {
  if (!projection.startsWith('libreoffice')) return undefined;
  return {
    externalLeading: !projection.endsWith('-no-leading'),
    msWordGridMetrics: projection.startsWith('libreoffice-ms-word-grid'),
  };
}

/** Word's line boxes: OOXML text, not another producer's
 * (`libreOfficeLineBoxes`, `plainLineBoxes`). */
export function wordLineBoxes(
  text: Readonly<{ libreOfficeLineBoxes?: boolean; plainLineBoxes?: boolean }> | undefined,
): boolean {
  return text?.libreOfficeLineBoxes !== true && text?.plainLineBoxes !== true;
}

/** The projection of a producer's line boxes: horizontal lines of a
 * `libreOfficeLineBoxes` producer take LIBREOFFICE_FONT_LINE_BOX, other
 * grid-snapped lines of a `plainLineBoxes` producer the plain box; OOXML keeps
 * Word's projection, without the line gap under WORD_NO_LEADING_LINE. */
export function fontLineBoxProjection(
  service: Pick<TextLayoutService, 'plainLineBoxes' | 'libreOfficeLineBoxes' | 'libreOfficeMsWordGridMetrics'
    | 'noExternalLeading'> | undefined,
  lineGridActive: boolean,
  /** Vertical text keeps Word's projection: LIBREOFFICE_FONT_LINE_BOX was
   * measured on horizontal lines only. */
  vertical = false,
): FontLineBoxProjection {
  if (service?.noExternalLeading === true && wordLineBoxes(service)) return 'word-no-leading';
  const ownLines = service?.libreOfficeLineBoxes === true && !vertical;
  if (lineGridActive && !ownLines) return service?.plainLineBoxes === true ? 'plain' : 'word';
  if (!ownLines) return 'word';
  const leading = service.noExternalLeading === true ? '-no-leading' : '';
  // LIBREOFFICE_GRID_LINE_CELLS: a snapped line has the same box, without the
  // share that MsWordCompGridMetrics adds off the grid.
  return !lineGridActive && service.libreOfficeMsWordGridMetrics === true
    ? `libreoffice-ms-word-grid${leading}` : `libreoffice${leading}`;
}

const libreOfficeResourceMetrics = new Map<FontLineBoxProjection, WeakMap<ResolvedFontMetric, ResolvedFontMetric>>();
const wordFarEastResourceMetrics = new WeakMap<ResolvedFontMetric, ResolvedFontMetric>();

/** A LibreOffice producer's Far East face in Word's projection (vertical
 * text): Word's box when the resource kept it; any other resource is
 * unchanged. */
function wordFarEastResourceMetric(metric: ResolvedFontMetric): ResolvedFontMetric {
  if (metric.wordLineHeightRatio === undefined || metric.wordAscentRatio === undefined
    || metric.wordDescentRatio === undefined) return metric;
  let projected = wordFarEastResourceMetrics.get(metric);
  if (!projected) {
    projected = Object.freeze({
      ...metric,
      lineHeightRatio: metric.wordLineHeightRatio,
      designAscentRatio: metric.wordAscentRatio,
      designDescentRatio: metric.wordDescentRatio,
      ...(metric.eastAsianLineHeightRatio === undefined ? {} : { eastAsianLineHeightRatio: metric.wordLineHeightRatio }),
    });
    wordFarEastResourceMetrics.set(metric, projected);
  }
  return projected;
}

const noLeadingMetrics = new WeakMap<ResolvedFontMetric, ResolvedFontMetric>();

/** WORD_NO_LEADING_LINE: a face's line without the line gap that its ascent
 * holds. A Far East face's line (1.3 x its usWin box) holds none. */
function noLeadingMetric(metric: ResolvedFontMetric): ResolvedFontMetric {
  void WORD_NO_LEADING_LINE;
  const gap = metric.lineGapRatio ?? 0;
  if (metric.farEastCodePage === true || !(gap > 0) || metric.designAscentRatio === undefined
    || metric.lineHeightRatio === undefined) return metric;
  let projected = noLeadingMetrics.get(metric);
  if (!projected) {
    const lineHeightRatio = metric.lineHeightRatio - gap;
    projected = Object.freeze({
      ...metric,
      lineHeightRatio,
      designAscentRatio: metric.designAscentRatio - gap,
      ...(metric.eastAsianLineHeightRatio === undefined ? {} : { eastAsianLineHeightRatio: lineHeightRatio }),
    });
    noLeadingMetrics.set(metric, projected);
  }
  return projected;
}

const plainMeasuredMetrics = new WeakMap<ResolvedFontMetric, ResolvedFontMetric>();

/** A line projected into the Far East class by
 * {@link measuredMetricForAuthoredClass}, as its own normal line again. */
function plainMeasuredMetric(metric: ResolvedFontMetric): ResolvedFontMetric {
  if (metric.nativeRoutePrimaryFamily === undefined || metric.farEastCodePage !== true
    || metric.normalAscentRatio === undefined || metric.normalDescentRatio === undefined
    || metric.normalLineGapRatio === undefined) return metric;
  let projected = plainMeasuredMetrics.get(metric);
  if (!projected) {
    const ascent = metric.normalAscentRatio + metric.normalLineGapRatio;
    const descent = metric.normalDescentRatio;
    projected = Object.freeze({
      ...metric,
      lineHeightRatio: ascent + descent,
      designAscentRatio: ascent,
      designDescentRatio: descent,
    });
    plainMeasuredMetrics.set(metric, projected);
  }
  return projected;
}

/** A selected resource's geometry in `projection`. LIBREOFFICE_FONT_LINE_BOX
 * re-projects the face's own normal line, when the resource carries it, in
 * place of the sides of the Word projection. A resource without it is
 * unchanged. */
export function projectedResourceMetric(
  metric: ResolvedFontMetric | undefined,
  projection: FontLineBoxProjection,
): ResolvedFontMetric | undefined {
  // Word's projection: a LibreOffice producer's Far East resource keeps its
  // Word box apart from its plain base (OOXML resources carry none).
  if (projection === 'word') return metric && wordFarEastResourceMetric(metric);
  if (projection === 'word-no-leading') return metric && noLeadingMetric(metric);
  // A producer whose layout uses every face's own box (plain) never takes
  // Word's Far East 1.3 × projection of a measured line.
  if (projection === 'plain') return metric && plainMeasuredMetric(metric);
  const options = libreOfficeProjectionOptions(projection);
  if (!options || !metric || metric.normalLineGapRatio === undefined
    || metric.normalAscentRatio === undefined || metric.normalDescentRatio === undefined) return metric;
  let cache = libreOfficeResourceMetrics.get(projection);
  if (!cache) libreOfficeResourceMetrics.set(projection, cache = new WeakMap());
  let projected = cache.get(metric);
  if (!projected) {
    const box = libreOfficeLineBox({
      normalAscentRatio: metric.normalAscentRatio,
      normalDescentRatio: metric.normalDescentRatio,
      normalLineGapRatio: metric.normalLineGapRatio,
    }, options, metric.farEastCodePage === true);
    projected = Object.freeze({
      ...metric,
      ...box,
      ...(metric.eastAsianLineHeightRatio === undefined ? {} : { eastAsianLineHeightRatio: box.lineHeightRatio }),
    });
    cache.set(metric, projected);
  }
  return projected;
}

type FaceTuple = Readonly<{ weight: number; style: 'normal' | 'italic' }>;

/** CSS Fonts Level 4 §5.2 step 4 over the family's loaded faces: style
 * narrows first (italic, then normal; no oblique faces are loaded), then
 * weight: above 500 heavier ascending then lighter descending; below 400
 * lighter descending then heavier ascending; 400–500 heavier up to 500, then
 * lighter descending, then above 500 ascending. */
export function cssMatchedFace<T extends FaceTuple>(faces: readonly T[], weight: number, style: 'normal' | 'italic'): T | undefined {
  for (const candidateStyle of style === 'italic' ? ['italic', 'normal'] as const : ['normal', 'italic'] as const) {
    const sameStyle = faces.filter((face) => face.style === candidateStyle);
    if (sameStyle.length === 0) continue;
    const lighter = sameStyle.filter((face) => face.weight < weight).sort((a, b) => b.weight - a.weight);
    const heavier = sameStyle.filter((face) => face.weight > weight).sort((a, b) => a.weight - b.weight);
    const exact = sameStyle.filter((face) => face.weight === weight);
    const order = weight > 500 ? [...exact, ...heavier, ...lighter]
      : weight < 400 ? [...exact, ...lighter, ...heavier]
      : [...exact, ...heavier.filter((face) => face.weight <= 500), ...lighter,
        ...heavier.filter((face) => face.weight > 500)];
    return order[0];
  }
  return undefined;
}

const authoredClassMetrics = [new WeakMap<object, object>(), new WeakMap<object, object>()];

/**
 * A measured normal line (a native route's first available face, or a served
 * or application face without readable tables: `nativeRoutePrimaryFamily`
 * marks both) in its document line class. A CSS normal line
 * shows neither OS/2 code pages nor usWin, so the class comes from the
 * document's record of the selected family (FontResolution.authoredFarEast,
 * core far-east-class.ts) for a located face. Word gives a Far East face
 * 1.3 × its box with the added leading split evenly (core
 * officeFarEastMeasuredBox, over the measured Canvas font box), any other
 * face its normal line. A metric that carries its own class (parsed tables)
 * is unchanged.
 */
export function measuredMetricForAuthoredClass<T extends Readonly<Pick<ResolvedFontMetric,
  'nativeRoutePrimaryFamily' | 'farEastCodePage' | 'normalAscentRatio' | 'normalDescentRatio'
  | 'lineHeightRatio' | 'designAscentRatio' | 'designDescentRatio'>>>(metric: T, farEast: boolean): T {
  if (metric.nativeRoutePrimaryFamily === undefined || metric.farEastCodePage !== undefined) return metric;
  const cache = authoredClassMetrics[farEast ? 1 : 0]!;
  const retained = cache.get(metric) as T | undefined;
  if (retained) return retained;
  const box = farEast && metric.normalAscentRatio !== undefined && metric.normalDescentRatio !== undefined
    ? officeFarEastMeasuredBox(metric.normalAscentRatio, metric.normalDescentRatio) : null;
  const projected = Object.freeze(box ? {
    ...metric,
    farEastCodePage: true,
    lineHeightRatio: box.ascent + box.descent,
    designAscentRatio: box.ascent,
    designDescentRatio: box.descent,
  } : { ...metric, farEastCodePage: false }) as T;
  if (Object.isFrozen(metric)) cache.set(metric, projected);
  return projected;
}

const absentFarEastLines = new WeakMap<object, ResolvedFontMetric>();

/** LIBRARY_ABSENT_FAR_EAST_FACE_LINE: 1.3 em, placed on the box of the face that
 * paints instead (`metric`) with the same room above and below it. The line
 * is the absent face's, so it does not depend on which characters of a span
 * the painting face draws. The box of a parsed face is its line without the
 * Far East factor, which is on its sides already. */
function absentFarEastLine(metric: ResolvedFontMetric): ResolvedFontMetric {
  void LIBRARY_ABSENT_FAR_EAST_FACE_LINE;
  const retained = absentFarEastLines.get(metric);
  if (retained) return retained;
  const box = metric.farEastCodePage && metric.otherClassLine ? metric.otherClassLine : metric;
  const ascent = metric.normalAscentRatio ?? box.designAscentRatio ?? 0;
  const descent = metric.normalDescentRatio ?? box.designDescentRatio ?? 0;
  const room = (WORD_FAR_EAST_SINGLE_LINE_FACTOR - ascent - descent) / 2;
  const line = Object.freeze({
    ...metric,
    farEastCodePage: true,
    lineHeightRatio: WORD_FAR_EAST_SINGLE_LINE_FACTOR,
    ...(metric.eastAsianLineHeightRatio === undefined ? {} : { eastAsianLineHeightRatio: WORD_FAR_EAST_SINGLE_LINE_FACTOR }),
    designAscentRatio: ascent + room,
    designDescentRatio: descent + room,
  });
  if (Object.isFrozen(metric)) absentFarEastLines.set(metric, line);
  return line;
}

/** Vertical admission shared by ordinary text and numbering markers. Resource
 * identity, tuple ambiguity and glyph coverage are resolved before this gate.
 * Canvas sides remain the fallback; exact spacing suppresses design geometry. */
export function selectedFontLineMetric(
  localFont: ResolvedFontMetric | undefined,
  naturalMetricAllowed: boolean,
  projection: FontLineBoxProjection = 'word',
): { resourceMetric: ResolvedFontMetric | undefined; lineMetric: ResolvedFontMetric | undefined } {
  const resourceMetric = (naturalMetricAllowed || localFont?.designAscentRatio == null)
    && (localFont?.lineHeightRatio != null || localFont?.designAscentRatio != null
      || localFont?.eastAsianLineHeightRatio != null) ? projectedResourceMetric(localFont, projection) : undefined;
  return { resourceMetric, lineMetric: resourceMetric };
}

/** Whether a face lends its geometry to a span. A subset face
 * (`unicodeRanges`) lends it only to spans whose every scalar it owns: a
 * FontFace tuple can win CSS selection while Canvas silently paints missing
 * glyphs from another face. Ranges are normalized once at the service boundary.
 *
 * A measured face lends its line to a span it draws in part: a character it
 * lacks adds the face that draws it to that line and takes nothing from the
 * text beside it, and a span is often a whole paragraph
 * (WORD_MISSING_GLYPH_LINE). The exception is a face outside the Far East
 * class in a span with East Asian text it lacks: that text's own Far East
 * face, unmeasured here, decides the line, so the East Asian fallback line
 * stays.
 *
 * `paintsGlyphs` is false only for a probe that selects a face without painting
 * it: the paragraph mark (§17.3.1.29). Painted-glyph ownership exists to keep a
 * span from borrowing the geometry of a face Canvas did not draw it with; a
 * mark draws nothing, so its box is the selected resource's own line box even
 * when that face lacks the script-matched probe glyph (for example an
 * East Asian slot authored with a Latin face). Unicode-range subsets still
 * gate the match, because they decide which registered resource is selected. */
export function metricCoversText(
  metric: ResolvedFontMetric, text: string, route?: CanvasFontRoute, paintsGlyphs = true,
  farEast = false,
): boolean {
  if (paintsGlyphs && metric.requiresGlyphCoverage) {
    void WORD_MISSING_GLYPH_LINE;
    const share = localFontMetricShare(metric, text, route);
    if (share === 'none' || (share === 'part' && !farEast && EAST_ASIAN_RE.test(text))) return false;
  }
  const ranges = metric.unicodeRanges;
  if (ranges === undefined || text.length === 0) return true;
  for (const scalar of text) {
    const codePoint = scalar.codePointAt(0)!;
    let low = 0;
    let high = ranges.length;
    while (low < high) {
      const middle = (low + high) >>> 1;
      if (ranges[middle][1] < codePoint) low = middle + 1;
      else high = middle;
    }
    if (low >= ranges.length || ranges[low][0] > codePoint) return false;
  }
  return true;
}


/** An authored-family key alone cannot prove the selected route. Match the
 * chosen face tuple and acquisition source before admitting its metric;
 * a substitute may preserve the request while painting another face. */
export function metricMatchesSelectedFont(
  metric: ResolvedFontMetric,
  selected: FontResolution,
  text: string,
  paintsGlyphs = true,
): boolean {
  if (resourceMetricKey(metric) !== resolutionMetricKey(selected)
    || !metricCoversText(metric, text, selected.route, paintsGlyphs, selected.authoredFarEast === true)) return false;
  const identity = metric.sourceIdentity;
  if (selected.source === 'embedded') {
    // The production loader routes Canvas to a resource-derived private family.
    // Its metric must come from that same registration, including when another
    // document embeds different bytes under the same authored family/style.
    return selected.resourceIdentity === undefined
      ? identity?.startsWith('embedded:') === true
      : identity === selected.resourceIdentity;
  }
  if (selected.source === 'local' || selected.source === 'substitute' || selected.source === 'source'
    || selected.source === 'css') {
    // The same CSS tuple may be supplied by an unrelated caller or another
    // loaded face. Only the resource that created this resolver route may lend
    // vertical geometry; a matching family name is insufficient.
    return identity !== undefined && identity === selected.resourceIdentity;
  }
  return false;
}


/** Multiple resources may be registered under one CSS family/style. The
 * authored alias does not control Canvas's choice among overlapping faces;
 * only geometry shared by every covering resource is safe to admit.
 *
 * A metric names an East Asian line only when its own cmap has East Asian
 * characters, and readers take the ordinary line without one. The
 * `unicode-range` slices of one East Asian web font overlap on Latin text and
 * differ in exactly that, so the lines are compared, not their presence. */
export function sameResourceGeometry(a: ResolvedFontMetric, b: ResolvedFontMetric): boolean {
  return a.farEastCodePage === b.farEastCodePage
    && a.lineHeightRatio === b.lineHeightRatio
    && a.designAscentRatio === b.designAscentRatio
    && a.designDescentRatio === b.designDescentRatio
    && a.lineGapRatio === b.lineGapRatio
    && (a.eastAsianLineHeightRatio ?? a.lineHeightRatio) === (b.eastAsianLineHeightRatio ?? b.lineHeightRatio)
    && a.fontBoxRatio === b.fontBoxRatio
    && sameOtherClassLine(a.otherClassLine, b.otherClassLine);
}

function sameOtherClassLine(a: ResolvedFontMetric['otherClassLine'], b: ResolvedFontMetric['otherClassLine']): boolean {
  return a === b || (!!a && !!b && a.farEastCodePage === b.farEastCodePage && a.lineHeightRatio === b.lineHeightRatio
    && a.designAscentRatio === b.designAscentRatio && a.designDescentRatio === b.designDescentRatio);
}


export type MetricTupleIndex = ReadonlyMap<string, readonly ResolvedFontMetric[]>;

export const metricTupleIndexes = new WeakMap<object, MetricTupleIndex>();


export function selectedMetricKey(
  family: string,
  weight: number,
  style: string,
): string {
  return `${normalizeFontMetricFamily(family)}\0${weight}\0${style}`;
}


const resourceMetricKeys = new WeakMap<ResolvedFontMetric, string>();

function resourceMetricKey(metric: ResolvedFontMetric): string {
  const cached = resourceMetricKeys.get(metric);
  if (cached !== undefined) return cached;
  const key = selectedMetricKey(metric.family, metric.weight ?? 400, metric.style ?? 'normal');
  if (Object.isFrozen(metric)) resourceMetricKeys.set(metric, key);
  return key;
}

const resolutionMetricKeys = new WeakMap<FontResolution, string>();

/** Retained resolutions are immutable and shared by every span of a tuple.
 * Local aliases can be long: normalize once rather than at every line-metric
 * and catalog-admission lookup. Mutable custom resolutions stay uncached. */
function resolutionMetricKey(selected: FontResolution): string {
  const cached = resolutionMetricKeys.get(selected);
  if (cached !== undefined) return cached;
  const key = selectedMetricKey(selected.resolvedFamily, selected.weight, selected.style);
  if (Object.isFrozen(selected)) resolutionMetricKeys.set(selected, key);
  return key;
}


/** A frozen service snapshot is immutable for the document lifetime, so one
 * tuple/source index can serve every paragraph. A custom mutable service gets
 * one temporary index per synchronous buildSegments call, then can change its
 * entries before the next call. */
export function indexedFontMetrics(
  metrics: Readonly<Record<string, ResolvedFontMetric>>,
): MetricTupleIndex {
  const frozenRoot = Object.isFrozen(metrics);
  if (frozenRoot) {
    const retained = metricTupleIndexes.get(metrics);
    if (retained) return retained;
  }
  const values = Object.values(metrics);
  const cacheable = frozenRoot && values.every((metric) => Object.isFrozen(metric));
  const mutable = new Map<string, ResolvedFontMetric[]>();
  for (const metric of values) {
    const key = resourceMetricKey(metric);
    const candidates = mutable.get(key);
    if (candidates) candidates.push(metric);
    else mutable.set(key, [metric]);
  }
  for (const candidates of mutable.values()) Object.freeze(candidates);
  if (cacheable) metricTupleIndexes.set(metrics, mutable);
  return mutable;
}


export function selectResourceMetric(
  index: MetricTupleIndex,
  selected: FontResolution,
  probeText: string,
  paintsGlyphs = true,
): ResolvedFontMetric | undefined {
  if (selected.source === 'native') {
    // The measured line describes the route's first available face, not the
    // absent authored one; it lends geometry only to clusters that face draws
    // (or, for a paragraph mark that draws nothing, to the face it selects).
    const metric = selected.routeLineMetric;
    if (metric && (selected.absentFarEast || (selected.absentFarEast === false && EAST_ASIAN_RE.test(probeText)))) {
      return absentFarEastLine(metric);
    }
    return metric && metricCoversText(metric, probeText, selected.route, paintsGlyphs, selected.authoredFarEast === true)
      ? measuredMetricForAuthoredClass(metric, selected.authoredFarEast === true) : undefined;
  }
  // A served face (`source`, or a `substitute` claimed through a font
  // source) and an application FontFace (`css`) carry a resource identity;
  // only metrics built from that family's own faces match it
  // (source-font-metrics.ts).
  if (selected.source !== 'embedded' && selected.source !== 'local'
    && selected.source !== 'substitute' && selected.source !== 'source'
    && selected.source !== 'css') return undefined;
  const candidates = index.get(resolutionMetricKey(selected)) ?? [];
  // A substitute stands in for an absent face, as a native fallback does. Any
  // subset of the served family gives the box.
  if (selected.source === 'substitute' && selected.authoredFarEast && selected.resourceIdentity !== undefined) {
    const served = candidates.find((metric) => metric.sourceIdentity === selected.resourceIdentity);
    if (served) return absentFarEastLine(served);
  }
  let first: ResolvedFontMetric | undefined;
  for (const metric of candidates) {
    if (!metricMatchesSelectedFont(metric, selected, probeText, paintsGlyphs)) continue;
    first ??= metric;
  }
  if (!first) return undefined;
  // Source identity proves which resource was requested, but not which of the
  // overlapping CSS faces Canvas actually paints. Compare every covering
  // resource in the tuple, including resources acquired from other sources.
  let normalLineAgrees = true;
  let wordBoxAgrees = true;
  for (const metric of candidates) {
    if (!metricCoversText(metric, probeText, selected.route, paintsGlyphs, selected.authoredFarEast === true)) continue;
    if (!sameResourceGeometry(first, metric)) return undefined;
    normalLineAgrees &&= sameNormalLine(first, metric);
    wordBoxAgrees &&= sameWordBox(first, metric);
  }
  const metric = measuredMetricForAuthoredClass(withoutProjectionInputs(first, !normalLineAgrees, !wordBoxAgrees),
    selected.authoredFarEast === true);
  if (selected.source !== 'substitute') return metric;
  return EAST_ASIAN_RE.test(probeText) ? absentFarEastLine(metric)
    : metricInAuthoredClass(metric, selected.authoredFarEast === true);
}

const authoredClassLines = [new WeakMap<object, ResolvedFontMetric>(), new WeakMap<object, ResolvedFontMetric>()];

/**
 * A parsed substitute's line in the authored face's Office class. A served
 * face drawn in place of an absent authored face (`substitute`) carries its
 * own OS/2 class, but the line follows the class the document records
 * for the authored face (FontResolution.authoredFarEast, core
 * far-east-class.ts), as for a measured line
 * ({@link measuredMetricForAuthoredClass}): when the two differ, the same
 * tables' line in the authored class replaces the face's own
 * (ResolvedFontMetric.otherClassLine). A metric without that projection is
 * kept as it is.
 */
export function metricInAuthoredClass(metric: ResolvedFontMetric, farEast: boolean): ResolvedFontMetric {
  const other = metric.otherClassLine;
  if (metric.farEastCodePage === undefined || metric.farEastCodePage === farEast
    || !other || other.farEastCodePage !== farEast) return metric;
  const cache = authoredClassLines[farEast ? 1 : 0]!;
  const retained = cache.get(metric);
  if (retained) return retained;
  const projected = Object.freeze({
    ...metric,
    farEastCodePage: farEast,
    lineHeightRatio: other.lineHeightRatio,
    designAscentRatio: other.designAscentRatio,
    designDescentRatio: other.designDescentRatio,
    ...(metric.eastAsianLineHeightRatio !== undefined ? { eastAsianLineHeightRatio: other.lineHeightRatio } : {}),
  });
  if (Object.isFrozen(metric)) cache.set(metric, projected);
  return projected;
}

/** A LibreOffice producer's kept Word box of a Far East face, compared as
 * the normal line is. */
function sameWordBox(a: ResolvedFontMetric, b: ResolvedFontMetric): boolean {
  return a.wordLineHeightRatio === b.wordLineHeightRatio
    && a.wordAscentRatio === b.wordAscentRatio
    && a.wordDescentRatio === b.wordDescentRatio;
}

/** The face's own normal line (LIBREOFFICE_FONT_LINE_BOX) is projection
 * input outside the Word geometry compared above: overlapping resources that
 * disagree on it lend none, and keep their Word geometry. */
function sameNormalLine(a: ResolvedFontMetric, b: ResolvedFontMetric): boolean {
  return a.normalAscentRatio === b.normalAscentRatio
    && a.normalDescentRatio === b.normalDescentRatio
    && a.normalLineGapRatio === b.normalLineGapRatio;
}

const strippedMetrics = [new WeakMap<ResolvedFontMetric, ResolvedFontMetric>(),
  new WeakMap<ResolvedFontMetric, ResolvedFontMetric>(), new WeakMap<ResolvedFontMetric, ResolvedFontMetric>()];

/** `metric` without the projection inputs its overlapping resources disagree
 * on (the normal line, the kept Word box); its own geometry stays. */
function withoutProjectionInputs(metric: ResolvedFontMetric, normal: boolean, word: boolean): ResolvedFontMetric {
  normal &&= metric.normalAscentRatio !== undefined || metric.normalDescentRatio !== undefined
    || metric.normalLineGapRatio !== undefined;
  word &&= metric.wordLineHeightRatio !== undefined || metric.wordAscentRatio !== undefined
    || metric.wordDescentRatio !== undefined;
  if (!normal && !word) return metric;
  const cache = strippedMetrics[(normal ? 1 : 0) + (word ? 2 : 0) - 1]!;
  let stripped = cache.get(metric);
  if (!stripped) {
    const {
      normalAscentRatio, normalDescentRatio, normalLineGapRatio,
      wordLineHeightRatio, wordAscentRatio, wordDescentRatio, ...rest
    } = metric;
    stripped = Object.freeze({
      ...rest,
      ...(normal ? {} : { normalAscentRatio, normalDescentRatio, normalLineGapRatio }),
      ...(word ? {} : { wordLineHeightRatio, wordAscentRatio, wordDescentRatio }),
    });
    cache.set(metric, stripped);
  }
  return stripped;
}


/** The metric whose OS/2 xAvgCharWidth (averageCharWidthRatio) belongs to the
 * resource that paints. Width inference has a stricter, independent
 * projection: conflicting xAvg metadata cannot revoke a valid vertical metric
 * for the same selected face. */
export function selectResourceAverageWidthMetric(
  index: MetricTupleIndex,
  selected: FontResolution,
  probeText: string,
): ResolvedFontMetric | undefined {
  // A native face has no parsed resource.
  if (selected.source === 'native') return undefined;
  const candidates = index.get(resolutionMetricKey(selected)) ?? [];
  const withSpace = `${probeText} `;
  const first = candidates.find((metric) => metricMatchesSelectedFont(metric, selected, withSpace));
  const ratio = first?.averageCharWidthRatio;
  if (ratio == null || ratio <= 0) return undefined;
  return candidates.every((metric) => !metricCoversText(metric, withSpace, selected.route, true, selected.authoredFarEast === true)
    || metric.averageCharWidthRatio === ratio) ? first : undefined;
}
