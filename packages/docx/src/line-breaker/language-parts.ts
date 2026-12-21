import { canvasFontRouteFaces, canvasFontRouteWithLanguage, graphemeClusterOffsets, type CanvasFontRoute } from '@silurus/ooxml-core';
import { canvasLanguagePinAt, languageRangeIndex, languageSlotGroup, type CanvasLanguagePin, type TextShapeRequest } from '../layout/text.js';
import type { LayoutImageSeg, LayoutMathSeg, LayoutTabSeg, LayoutTextSeg, SnapGridClusterCells } from './model.js';
import type { SequenceLanguageRange, SequencePaintRange } from './text-sequence.js';

/**
 * A §17.3.2.20 language seam is never a segment boundary: the piece of text
 * around it is one segment, so the line breaker sees the segments, break
 * opportunities and emergency splits of the same text without the seam. Such
 * a segment (LayoutTextSeg.languageRanges) retains one Canvas language
 * decision per stretch on its shape request (CanvasLanguagePin.parts). This
 * module is the one reader of those stretches for everything that is not the
 * text service: the facts of one character, the route at a segment edge, and
 * the split of a closed line's segments into one segment per applied
 * language, which is what retained geometry and paint consume.
 *
 * The invariant this keeps, precisely:
 * - break opportunities (and the segments and emergency-split candidates)
 *   are identical to those of the same text without the seams;
 * - lines are identical to the untagged lines wherever the shaped advances
 *   agree: every language withheld, or admitted languages whose forms are
 *   as wide as the untagged ones;
 * - where admitted languages shape different advances (that is what locl
 *   is for), fitting uses the admitted advances, so a line may break
 *   elsewhere. Canvas shapes one string in one `lang`, so no ligature,
 *   kerning pair or joining crosses a seam between two different admitted
 *   languages: untagged `office` takes its `fi` ligature, `off` + `ice` in
 *   two admitted languages is measured as the two strings.
 * Both statements compare text whose regional (w:eastAsia) and bidi
 * (w:bidi) inputs are held fixed. Those raw values remain inputs of the
 * pre-existing punctuation layout rules (wordIsOverflowPunctuation in
 * line-compatibility.ts, read per character by segmentPunctuationRange),
 * which may legitimately place breaks differently from text without them,
 * seam or no seam: RTL `ab.5-אב 3.5cd` with a raw w:bidi `ar` breaks as the
 * same text uniformly tagged `ar` does, not as text without w:bidi.
 *
 * Bounded policies (where a language is deliberately not applied, so the
 * text is exactly the untagged text):
 * - scoped substitute routes carry no Canvas language. Text shaped through
 *   a script-scoped visual substitute (TextShapeSpan.substituteScope) is one
 *   string for Canvas across font slots and routes, so the independent
 *   language axes of those slots cannot reach it without splitting the
 *   string or carrying one route's proof over another's text. Its language
 *   is always withheld (the one gate is appliedLanguage in
 *   layout/text.ts): its spans, segments, lines, intrinsic widths and draws
 *   (lang inherit) are those of the same text without languages, and its
 *   piece retains no decision (segment-builder.ts withAcquiredRouteLanguage).
 * - a registered-slot word that crosses a requested-language seam carries
 *   no Canvas language. A registered-slot join (one physical face across
 *   the ascii and highAnsi slots, TextShapeRequest.joinRegisteredLatinSlots
 *   or joinRegisteredGrapheme) is one string on one route; where its text
 *   requests different canonical Canvas languages (or retains different
 *   decisions), no one language stands for it and shaping it per stretch
 *   would split that string, so its language is withheld (the gate is the
 *   join in layout/text.ts): it is one span, shaped, broken, measured,
 *   kerned at its word boundaries and painted (lang inherit) exactly as the
 *   same text without languages. A join requesting one language is proved
 *   once over the whole unit, admitted or withheld as one.
 * - a cursively joined word that crosses an applied-language seam carries
 *   no Canvas language. Canvas shapes one string in one `lang`, so a split
 *   at a seam between two letters that join (Unicode Joining_Type: the
 *   nearest non-transparent character before the seam joins on its
 *   following side, D, L or the join-causing C that includes ZWJ, and the
 *   nearest after it on its preceding side, D, R or C; ZWNJ and other
 *   non-joining characters break the join) would paint them unjoined.
 *   Where only the applied language differs across the seam (same slot,
 *   scope and route), the whole word (that run of text between whitespace)
 *   is withheld (the gate is in layout/text.ts, after the coverage proof):
 *   it is one span, shaped, broken, measured and painted (lang inherit)
 *   exactly as the same text without languages. Seams that cut no join
 *   (Devanagari conjuncts, combining marks, variation selectors, ALEF
 *   before a letter) keep their languages.
 *
 * Every function returns at once for a segment without stretches (all text
 * of a document without languages).
 */

/** One stretch of a segment's text in one applied Canvas language
 * (segment-local UTF-16 offsets). */
export interface SegmentLanguagePart {
  readonly start: number;
  readonly end: number;
  readonly lang: string | undefined;
}

type PartSegment = Pick<LayoutTextSeg, 'text' | 'textShapeRequest'>;
type LineItem = LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg;

/** The stretches of `segment`'s text that differ in the applied Canvas
 * language, or undefined when it has one (always, without languages). */
export function segmentLanguageParts(segment: PartSegment): readonly SegmentLanguagePart[] | undefined {
  const request = segment.textShapeRequest;
  const parts = request?.canvasLanguagePin?.parts;
  if (!parts) return undefined;
  const offset = request!.substituteContext?.offset ?? 0;
  const end = offset + segment.text.length;
  let index = languageRangeIndex(parts, offset);
  if (parts[index]!.end >= end) return undefined;
  const result: SegmentLanguagePart[] = [];
  for (let start = offset; start < end; index += 1) {
    const part = parts[index];
    const partEnd = Math.min(end, part?.end ?? end);
    const lang = part?.lang ?? undefined;
    const previous = result.at(-1);
    if (previous && previous.lang === lang) result[result.length - 1] = { ...previous, end: partEnd - offset };
    else result.push({ start: start - offset, end: partEnd - offset, lang });
    start = partEnd;
    if (!part) break;
  }
  return result.length > 1 ? result : undefined;
}

/** The stretches of one applied Canvas language of the segment-local
 * range `[start, end)`, clipped to it, or undefined for a segment whose
 * request retains one decision (always, without languages). The first
 * intersecting retained part is found by binary search and only the parts
 * intersecting the range are read, so per-cell probes of a segment with many
 * stretches stay linear in the cells (not cells × stretches). */
export function segmentLanguageStretches(
  segment: Pick<LayoutTextSeg, 'textShapeRequest'>,
  start: number,
  end: number,
): readonly SegmentLanguagePart[] | undefined {
  const request = segment.textShapeRequest;
  const parts = request?.canvasLanguagePin?.parts;
  if (!parts) return undefined;
  const offset = request!.substituteContext?.offset ?? 0;
  const result: SegmentLanguagePart[] = [];
  for (let index = languageRangeIndex(parts, offset + start), from = start; from < end; index += 1) {
    const part = parts[index];
    const partEnd = part ? Math.min(end, part.end - offset) : end;
    const lang = part?.lang ?? undefined;
    const previous = result.at(-1);
    if (previous && previous.lang === lang) result[result.length - 1] = { start: previous.start, end: partEnd, lang };
    else result.push({ start: from, end: partEnd, lang });
    from = partEnd;
    if (!part) break;
  }
  return result;
}

/** The route `segment`'s last character is measured and painted through:
 * its {@link LayoutTextSeg.fontRoute} (that of its first character) in the
 * language of its last stretch. */
export function segmentEndRoute(segment: Pick<LayoutTextSeg, 'text' | 'textShapeRequest' | 'fontRoute'>): CanvasFontRoute | undefined {
  const route = segment.fontRoute;
  const pin = segment.textShapeRequest?.canvasLanguagePin;
  if (!route || !pin?.parts || segment.text.length === 0) return route;
  const offset = segment.textShapeRequest!.substituteContext?.offset ?? 0;
  const lang = canvasLanguagePinAt(pin, offset + segment.text.length - 1) ?? undefined;
  return lang === route.lang ? route : canvasFontRouteWithLanguage(canvasFontRouteFaces(route), lang);
}

/** The shape request and route of the slice `[start, end)` of a segment
 * whose request retains several language decisions: the route is that of the
 * slice's first character, and a slice inside one stretch retains that one
 * decision. `sliced` is the request already sliced to the range. Empty for a
 * segment with one decision. */
export function slicedLanguageRoute(
  segment: Pick<LayoutTextSeg, 'textShapeRequest' | 'fontRoute'>,
  sliced: TextShapeRequest | undefined,
  start: number,
  end: number,
): Pick<LayoutTextSeg, 'textShapeRequest' | 'fontRoute'> | Record<string, never> {
  const pin = segment.textShapeRequest?.canvasLanguagePin;
  const parts = pin?.parts;
  if (!sliced || !pin || !parts) return {};
  const offset = (segment.textShapeRequest!.substituteContext?.offset ?? 0) + start;
  const index = languageRangeIndex(parts, offset);
  const lang = parts[index]!.lang;
  const single = parts[index]!.end >= offset + (end - start);
  const route = segment.fontRoute;
  return {
    textShapeRequest: {
      ...sliced,
      canvasLanguagePin: single
        ? { group: pin.group, route: pin.route, lang }
        : { ...pin, lang },
    },
    ...(route && (lang ?? undefined) !== route.lang
      ? { fontRoute: canvasFontRouteWithLanguage(canvasFontRouteFaces(route), lang ?? undefined) } : {}),
  };
}

/** The retained decisions of `pin` for the context range `[start, end)`,
 * ending exactly at `end` (binary search, then only the range's own parts). */
function pinPartsIn(pin: CanvasLanguagePin, start: number, end: number): Readonly<{ end: number; lang: string | null }>[] {
  const parts = pin.parts;
  if (!parts) return [{ end, lang: pin.lang }];
  const last = languageRangeIndex(parts, end - 1);
  const result: Readonly<{ end: number; lang: string | null }>[] = [];
  for (let index = languageRangeIndex(parts, start); index < last; index += 1) result.push(parts[index]!);
  result.push({ end, lang: parts[last]!.lang });
  return result;
}

/** The request of a probe joining two adjacent pieces of one run context
 * (`left`'s text, then `right`'s: `text`), in the states both pieces were
 * measured in: `left`'s fields with each piece's own retained language
 * decisions, so the probe and the pieces it is compared with shape every
 * unit alike. A probe built from `left` alone would shape `right`'s later
 * stretches in `left`'s language and charge the difference as a pair.
 * Where neither piece holds several decisions and both retain the same one
 * (always, without languages) this is `left` with the joined text, as
 * before languages. A piece retaining no decision (text naming no language
 * for its slot) shapes without a Canvas language, which is the withheld
 * decision: next to a piece whose decisions were proved on the route both
 * meet at (`seamPiece`, the right piece, whose first character's route the
 * caller has proved equal to the left piece's last one), and which applies
 * no language there, it joins as that withheld decision, so a valid pair
 * beside untagged text is kept; the other piece's retained decisions
 * elsewhere in the probe are kept too. Undefined where the pieces retain
 * decisions of different slot groups or routes, or where a piece without a
 * decision meets an admitted language, which one probe cannot carry: the
 * caller declines the pair. */
export function joinedPieceRequest(
  left: Readonly<TextShapeRequest>,
  right: Readonly<TextShapeRequest>,
  text: string,
  seamPiece: Pick<LayoutTextSeg, 'fontRoute' | 'script'>,
): TextShapeRequest | undefined {
  let lp = left.canvasLanguagePin;
  let rp = right.canvasLanguagePin;
  if (lp === rp || (!lp?.parts && !rp?.parts && lp?.lang === rp?.lang
    && lp?.group === rp?.group && lp?.route === rp?.route)) return { ...left, text };
  if (!lp !== !rp) {
    // Only reached for text naming a language on one side of the seam.
    const pin = (lp ?? rp)!;
    const route = seamPiece.fontRoute;
    if (!route || route.lang !== undefined || pin.route !== route.fingerprint
      || !seamPiece.script || pin.group !== languageSlotGroup(seamPiece.script)) return undefined;
    const withheld: CanvasLanguagePin = { group: pin.group, route: pin.route, lang: null };
    if (lp) rp = withheld;
    else lp = withheld;
  }
  if (!lp || !rp || lp.group !== rp.group || lp.route !== rp.route) return undefined;
  const start = left.substituteContext?.offset ?? 0;
  const seam = start + left.text.length;
  const end = seam + right.text.length;
  return {
    ...left,
    text,
    languageRanges: left.languageRanges ?? right.languageRanges,
    canvasLanguagePin: { group: lp.group, route: lp.route, lang: canvasLanguagePinAt(lp, start),
      parts: [...pinPartsIn(lp, start, seam), ...pinPartsIn(rp, seam, end)] },
  };
}

/** The language range holding the character at segment-local UTF-16
 * `offset` of a segment crossing language ranges: its raw w:eastAsia and
 * w:bidi (langEastAsia, langBidi) are the inputs of the punctuation layout
 * rules, which a language seam inside the segment must not move to a
 * neighbouring character. Undefined for a segment without ranges, whose
 * callers read LayoutTextSeg.eastAsiaLanguage and
 * overflowPunctuationBidiLanguage directly (and call this only for a segment
 * with ranges, so text without languages takes no call). */
export function segmentPunctuationRange(
  segment: Pick<LayoutTextSeg, 'languageRanges' | 'textShapeRequest'>,
  offset: number,
): SequenceLanguageRange | undefined {
  const ranges = segment.languageRanges;
  const context = segment.textShapeRequest?.substituteContext;
  if (!ranges || !context) return undefined;
  return ranges[languageRangeIndex(ranges, context.offset + offset)];
}

/** The SEA break offsets of `breaks` (ascending, segment-local) strictly
 * inside the stretch `[start, end)`, rebased to it; undefined when the
 * segment has none. A stretch finds its first offset by binary search and
 * reads only its own, so splitting a segment into many stretches reads each
 * offset once (not the whole list per stretch). */
export function stretchSeaBreaks(
  breaks: readonly number[] | undefined,
  start: number,
  end: number,
): number[] | undefined {
  if (!breaks) return undefined;
  let index = 0;
  let high = breaks.length;
  while (index < high) {
    const middle = (index + high) >>> 1;
    if (breaks[middle]! <= start) index = middle + 1;
    else high = middle;
  }
  const result: number[] = [];
  for (; index < breaks.length; index += 1) {
    const offset = breaks[index]!;
    if (offset >= end) break;
    result.push(offset - start);
  }
  return result;
}

/** Whether the seam before `current` (after `previous`, both text of one
 * piece) is a UAX #14 no-break pair of ordinary text. A stretch ends with a
 * whole grapheme cluster, whose base classifies the left side (LB9).
 * Dictionary (SEA) and CJK text keep their own opportunities. */
export type LanguagePartSeamJoins = (previous: string, current: string, beforeCp: number | undefined) => boolean;

/**
 * The segments of a closed line with every segment that holds several
 * applied Canvas languages replaced by one segment per stretch, in logical
 * order: retained geometry and paint draw each stretch through its own
 * route, the state it was measured in.
 *
 * The line's breaks, its width and each segment's place are already
 * decided on the contiguous text. A stretch takes its own advance
 * (`advance`, the breaker's measurement of the stretch as a segment: the
 * text service measured the segment span by span, so these are its parts,
 * and each is measured once, linear in the text); the leading allocations
 * stay with the first stretch and the trailing ones, with any residual,
 * with the last, so the stretch widths sum to the segment's committed width
 * exactly. Returns `line` itself when no segment needs it (always, without
 * languages).
 */
export function splitLineLanguageParts(
  line: LineItem[],
  advance: (stretch: LayoutTextSeg) => number,
  slice: (segment: LayoutTextSeg, start: number, end: number) => LayoutTextSeg,
  seamJoins: LanguagePartSeamJoins,
): LineItem[] {
  let result: LineItem[] | undefined;
  for (let index = 0; index < line.length; index += 1) {
    const item = line[index]!;
    const segment = 'text' in item ? item : undefined;
    const parts = segment ? segmentLanguageParts(segment) : undefined;
    if (!segment || !parts) {
      result?.push(item);
      continue;
    }
    result ??= line.slice(0, index);
    result.push(...segmentPieces(segment, parts, advance, slice, seamJoins));
  }
  return result ?? line;
}

/** One stretch of a segment's text in the paint of one run
 * (FORMATTING_SEAM_NO_BREAK; segment-local UTF-16 offsets). */
interface SegmentPaintPart {
  readonly start: number;
  readonly end: number;
  readonly range: SequencePaintRange;
}

function segmentPaintParts(segment: LayoutTextSeg): SegmentPaintPart[] {
  const ranges = segment.paintRanges!;
  const offset = segment.paintOffset ?? 0;
  const end = offset + segment.text.length;
  const result: SegmentPaintPart[] = [];
  for (let index = languageRangeIndex(ranges, offset), start = offset; start < end && index < ranges.length; index += 1) {
    const partEnd = Math.min(end, ranges[index]!.end);
    result.push({ start: start - offset, end: partEnd - offset, range: ranges[index]! });
    start = partEnd;
  }
  return result;
}

/**
 * FORMATTING_SEAM_NO_BREAK: the segments of a closed line with every
 * segment of a text sequence whose runs differ in paint given the paint of
 * the run that owns its text, and one that crosses paint ranges replaced by
 * one segment per range, in logical order. Everything that decides the line
 * (its breaks, widths, tab positions and gap opportunities) is already
 * settled on the contiguous text, as for the same text in one run.
 *
 * The parts are not shaped again: `shape` gives the cluster geometry of the
 * contiguous segment once, and each part keeps its own clusters of it
 * ({@link LayoutTextSeg.contiguousShape}), so a pair kerned across a paint
 * seam stands as in one run. The part is still painted on its own, from
 * its pen: what its first cluster advances less (or more) after the text
 * before it than shaped alone (`ownAdvance`, in the clusters' unit) is the
 * part's seam pair ({@link LayoutTextSeg.leadingWordBoundaryPx}), which
 * moves its glyphs and not its clusters; its face box and ink are its own
 * (line-finalize.ts). A part's advance is the difference of the
 * segment's prefix advances at its ends (`prefixAdvance`, given the shaped
 * advance of the prefix inside the contiguous text); allocations follow
 * {@link splitLineLanguageParts}. Where a paint seam falls inside a shaped
 * cluster (a ligature of two paints), or no shaping service gives clusters,
 * `prefixAdvance` measures each prefix on its own and the parts are shaped
 * as slices are. `position` serves the retained gap opportunities. Returns
 * undefined when no segment changes.
 */
export function splitLinePaintParts(
  line: readonly LineItem[],
  shape: (segment: LayoutTextSeg) => LayoutTextSeg['shapedClusters'],
  ownAdvance: (segment: LayoutTextSeg, start: number, end: number) => number,
  prefixAdvance: (segment: LayoutTextSeg, end: number, shapedAdvance: number | undefined) => number,
  slice: (segment: LayoutTextSeg, start: number, end: number) => LayoutTextSeg,
  seamJoins: LanguagePartSeamJoins,
): Readonly<{
  line: LineItem[];
  /** The segment index and code point offset in `line` of a code point of
   * the line as it was, and whether it now ends its segment. */
  position: (segIndex: number, cpOffset: number) => readonly [number, number, boolean | undefined];
}> | undefined {
  let result: LineItem[] | undefined;
  // Per item of `line`: the index of its first part, and for an item that
  // became several their starting code point offsets.
  const firsts: number[] = [];
  const starts: (readonly number[] | undefined)[] = [];
  const owned = (segment: LayoutTextSeg, part: SegmentPaintPart): LayoutTextSeg =>
    segment.paintRunIndex === part.range.runIndex ? segment
      : { ...segment, ...part.range.paint, paintRunIndex: part.range.runIndex };
  for (let index = 0; index < line.length; index += 1) {
    const item = line[index]!;
    firsts.push(result?.length ?? index);
    if (!('text' in item) || !item.paintRanges || item.text.length === 0) {
      result?.push(item);
      continue;
    }
    const parts = segmentPaintParts(item);
    if (parts.length < 2) {
      // A segment inside one range takes that range's paint where it is
      // not the one it was built with (a piece cut from a later run's text).
      const next = parts.length === 1 ? owned(item, parts[0]!) : item;
      if (next !== item) result ??= line.slice(0, index);
      result?.push(next);
      continue;
    }
    result ??= line.slice(0, index);
    let cp = 0;
    // (One more than the parts: the segment's code point length.)
    starts[index] = [...parts.map((part) => {
      const at = cp;
      for (let unit = part.start; unit < part.end; unit += 1) {
        const code = item.text.charCodeAt(unit);
        if (code < 0xdc00 || code > 0xdfff) cp += 1;
      }
      return at;
    }), cp];
    // The clusters of each part and the shaped advance of the text up to
    // its end, read off the contiguous shape with one cursor.
    const clusters = shape(item);
    let partClusters: [first: number, end: number][] | undefined = clusters?.length ? [] : undefined;
    const shapedEnds: number[] = [];
    if (clusters && partClusters) {
      let cursor = 0;
      let advance = 0;
      for (const part of parts) {
        const first = cursor;
        while (cursor < clusters.length && clusters[cursor]!.range.end <= part.end) advance += clusters[cursor++]!.advancePt;
        if ((clusters[cursor]?.range.start ?? part.end) < part.end || clusters[first]?.range.start !== part.start) {
          partClusters = undefined;
          break;
        }
        partClusters.push([first, cursor]);
        shapedEnds.push(advance);
      }
    }
    const pieces = segmentPieces(item, parts,
      (_stretch, _part, at) => {
        const part = parts[at]!;
        return prefixAdvance(item, part.end, partClusters ? shapedEnds[at] : undefined)
          - (at > 0 ? prefixAdvance(item, part.start, partClusters ? shapedEnds[at - 1] : undefined) : 0);
      }, slice, seamJoins);
    pieces.forEach((piece, at) => {
      if (clusters && partClusters) {
        const [first, end] = partClusters[at]!;
        const part = parts[at]!;
        let left = Infinity;
        for (let cluster = first; cluster < end; cluster += 1) left = Math.min(left, clusters[cluster]!.offsetPt);
        // (The placement adds the seam pair to every cluster origin: the
        // clusters give it back, so they stand where the one segment's do.)
        const lead = clusters[first]!;
        const pair = at > 0 ? lead.advancePt - ownAdvance(item, lead.range.start, lead.range.end) : 0;
        if (Math.abs(pair) > 1e-9) piece.leadingWordBoundaryPx = pair * (item.charScale ?? 1);
        piece.shapedClusters = clusters.slice(first, end).map((cluster) => ({
          range: { start: cluster.range.start - part.start, end: cluster.range.end - part.start },
          offsetPt: cluster.offsetPt - left - (Math.abs(pair) > 1e-9 ? pair : 0),
          advancePt: cluster.advancePt,
        }));
        piece.contiguousShape = true;
      }
      result!.push(owned(piece, parts[at]!));
    });
  }
  if (!result) return undefined;
  return {
    line: result,
    position: (segIndex, cpOffset) => {
      const split = starts[segIndex];
      if (!split) return [firsts[segIndex] ?? segIndex, cpOffset, undefined];
      // The last part that starts at or before the code point.
      let part = 0;
      for (let high = split.length - 2; part < high;) {
        const middle = (part + high + 1) >>> 1;
        if (split[middle]! <= cpOffset) part = middle; else high = middle - 1;
      }
      return [firsts[segIndex]! + part, cpOffset - split[part]!, cpOffset === split[part + 1]! - 1];
    },
  };
}

/** The pieces of `segment`, one per part ({@link splitLineLanguageParts}
 * states the width rule). */
function segmentPieces<Part extends Readonly<{ start: number; end: number }>>(
  segment: LayoutTextSeg,
  parts: readonly Part[],
  advance: (stretch: LayoutTextSeg, part: Part, partIndex: number) => number,
  slice: (segment: LayoutTextSeg, start: number, end: number) => LayoutTextSeg,
  seamJoins: LanguagePartSeamJoins,
): LayoutTextSeg[] {
  const result: LayoutTextSeg[] = [];
  const leading = (segment.leadingWordBoundaryPx ?? 0) + (segment.snapGridLeadingPadPx ?? 0);
  // A snapped East Asian segment's stretches take the fitter's whole cells
  // (§17.6.5), walked once in source order and rebased to each stretch.
  const fittedCells = segment.snapGridClass === 'eastAsia' && segment.snapGridCellPitchPx
    ? segment.snapGridClusterCells : undefined;
  let fittedIndex = 0;
  let consumed = 0;
  for (const [partIndex, part] of parts.entries()) {
    const first = partIndex === 0;
    const last = partIndex === parts.length - 1;
    const stretch = slice(segment, part.start, part.end);
    let stretchCells: SnapGridClusterCells[] | undefined;
    if (fittedCells) {
      stretchCells = [];
      while (fittedIndex < fittedCells.length && fittedCells[fittedIndex]!.start < part.start) fittedIndex++;
      while (fittedIndex < fittedCells.length && fittedCells[fittedIndex]!.end <= part.end) {
        const cluster = fittedCells[fittedIndex++]!;
        stretchCells.push({ start: cluster.start - part.start, end: cluster.end - part.start, cells: cluster.cells });
      }
    }
    // (The last part takes what is left: it is not measured.)
    const width = last ? segment.measuredWidth - consumed : (stretchCells
      ? stretchCells.reduce((sum, cluster) => sum + cluster.cells, 0) * segment.snapGridCellPitchPx!
      : advance(stretch, part, partIndex)) + (first ? leading : 0);
    consumed += width;
    const text = stretch.text;
    const before = first ? '' : segment.text.slice(parts[partIndex - 1]!.start, part.start);
    const piece: LayoutTextSeg = {
      ...stretch,
      measuredWidth: width,
      leadingWordBoundaryPx: first ? segment.leadingWordBoundaryPx : undefined,
      ...(first ? {} : {
        // The seam is inside one piece of text: no break opportunity of
        // its own, and a justification gap only where the text has one.
        joinPrev: !/\s$/u.test(before) && !/^\s/u.test(text) && seamJoins(before, text,
          before.codePointAt(graphemeClusterOffsets(before).at(-1) ?? 0)) ? true : undefined,
        hardJoinPrev: undefined,
        explicitBreakBefore: undefined,
        breakBefore: true,
        ruby: undefined,
        paragraphFinalIdeographicSpaceTailStart: undefined,
      }),
      ...(segment.snapGridClass !== undefined ? {
        snapGridClass: segment.snapGridClass,
        snapGridCellPitchPx: segment.snapGridCellPitchPx,
        snapGridClusterCells: stretchCells,
        snapGridLeadingPadPx: first ? segment.snapGridLeadingPadPx : 0,
        snapGridTrailingPadPx: last ? segment.snapGridTrailingPadPx : 0,
        snapGridNaturalWidthPx: width - (first ? segment.snapGridLeadingPadPx ?? 0 : 0)
          - (last ? segment.snapGridTrailingPadPx ?? 0 : 0),
      } : {}),
      ...(last ? {} : {
        latinNaturalTrailingSpacePx: undefined,
        latinSpaceCompressionPx: undefined,
        mixedNaturalTrailingSpacePx: undefined,
        mixedNaturalTrailingSpaceCount: undefined,
        paragraphFinalIdeographicSpaceTail: undefined,
        paragraphFinalIdeographicSpaceLocalCount: undefined,
        paragraphFinalIdeographicSpaceCount: undefined,
      }),
    };
    result.push(piece);
  }
  return result;
}
