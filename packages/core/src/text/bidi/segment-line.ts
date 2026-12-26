export { getDefaultBidiEngine, getBidiEngineLifecycleToken } from './engine.js';
export { bidiClass } from './char-data.js';
import { getDefaultBidiEngine } from './engine.js';
import { hasStrongRtl, OBJECT_PLACEHOLDER, buildVisualOrder } from './line-order.js';
import type { BidiClass } from './types.js';
import { bidiClass, bracket } from './char-data.js';
import { isUnmodifiedNativeBidiEngine } from './uax9/index.js';

export type IsolateDirection = 'ltr' | 'rtl' | 'own';

export interface SegmentLineBidiOptions {
  /** DrawingML and Word tabs use Bidi_Class S; ordinary cell objects do not. */
  isTab?: (segment: unknown) => boolean;
  /** Word's run-level rtl mark, which makes a line bidirectional. */
  isRtlMarked?: (segment: unknown) => boolean;
  /** A segment of an Arabic number: its digits are AN, and a segment that is
   * only a slash parts the numbers beside it (ON). */
  digitsAsAN?: (segment: unknown) => boolean;
  /** Word paints a whole word slice RTL if any non-space unit is odd-level. */
  directionFromAnyOdd?: boolean;
  /** Host-authored direction of a text span. In a line with a span against the
   * base direction, consecutive segments of one direction resolve together
   * inside a UAX #9 directional isolate. Objects and tabs return undefined and
   * terminate the span; 'own' is a left-to-right isolate of one segment. */
  isolateDirection?: (segment: unknown) => IsolateDirection | undefined;
  /** Where the text of a segment stands in a paragraph resolved whole. A line
   * that holds such a segment is not resolved again: it takes its stretch of
   * those levels, and L1 and L2 alone are applied to the line. */
  paragraphLevels?: (segment: unknown) => ParagraphLevelSpan | undefined;
}

/** The resolved UAX #9 levels of a paragraph's text (UTF-16 units) and the
 * unit at which a segment starts in it. */
export interface ParagraphLevelSpan {
  readonly levels: Uint8Array;
  /** By unit: the level of an edge before it that keeps the text on its two
   * sides from being reversed as one run, though their levels are the same. */
  readonly edges?: ReadonlyMap<number, number>;
  readonly start: number;
}

/** The level of a character that UAX #9 removes (X9). */
const REMOVED_LEVEL = 255;

export interface SegmentLineVisualOrder {
  order: number[];
  rtl: boolean[];
}

/** Internal acquired-cell view. One resolved anchor per caller-owned source
 * cell, never a public per-character payload. In particular a space-only
 * cell's content rtl flag is false while its actual anchor can be odd. */
export interface SegmentLineResolvedOrder extends SegmentLineVisualOrder {
  anchorLevels: Uint8Array;
}

/** Caller-owned UTF-16 cells partition ORIGINAL parent text. Empty/textless
 * parents retain their single original placeholder; no scope or tab is added. */
export interface SegmentLineSourceCell {
  readonly parentIndex: number;
  readonly startUTF16: number;
  readonly endUTF16: number;
  readonly spaceOnly: boolean;
}
export interface SegmentLineSourceCellOrder extends SegmentLineResolvedOrder {
  readonly view: 'cells' | 'parents';
}

const textOf = (segment: unknown): string | undefined => {
  const value = (segment as { text?: unknown }).text;
  return typeof value === 'string' ? value : undefined;
};

/** The HL1 class of one UTF-16 code unit, shared with certification. */
function classOverrideForUnit(text: string, offset: number, digitsAsAN: boolean): BidiClass | undefined {
  if (!digitsAsAN) return undefined;
  const code = text.charCodeAt(offset);
  if (code >= 0x30 && code <= 0x39) return 'AN';
  return text === '/' ? 'ON' : undefined;
}

/** Exact native UAX#9 Unicode 17 (revision 51, X1-X10/W2-W7/N0-N2/I2/L1-L2)
 * execution certificate, not an alternate bidi policy.
 * Explicit formatting, BN/B/S text classes, brackets/NSM and unknown shapes
 * require full resolution; ordinary strong direction marks keep their UCD class.
 * R/AL-bearing pieces outside opposite spans keep their level-1 odd anchor.
 * Pure L pieces must start L, end L/EN before trailing U+0020, and contain no
 * R/AL/AN: W2/W7 reset at their first L, N1/N2 bound interior NI by L, and their
 * content stays level 2 both at outer base 1 and inside a synthetic LRI span.
 * Space-only slices have rtl=false but can have level 2: with L pieces present,
 * certify their level-1 anchor only at host start, after an R piece, or where
 * L1 resets them before an actual S tab/end. Tabs are barriers, not strong R.
 * Other space contexts, and L pieces that an isolate boundary parts, require
 * full resolution. L2 runs on the exact short anchor vector; the all-R case
 * retains its direct descending order.
 * Only synchronous acquisition memo misses opt in; no result cache lives here.
 */
export function certifyNativeSegmentLineOrder(
  segments: readonly unknown[], baseRtl: boolean,
  options: SegmentLineBidiOptions,
): SegmentLineVisualOrder | undefined {
  if (!baseRtl || !options.directionFromAnyOdd) return undefined;
  const engine = getDefaultBidiEngine();
  if (!isUnmodifiedNativeBidiEngine(engine)
    || segments.some((segment) => options.paragraphLevels?.(segment))) return undefined;
  // Private tags preserve real tab barriers until space certification. Reuse
  // this backing store as the level vector only after those checks finish.
  const SPACE = 0, RIGHT = 1, LEFT = 2, TAB = 3;
  const kinds = new Uint8Array(segments.length);
  const rtl: boolean[] = [];
  let hasL = false;
  let previousText: string | undefined;
  let previousDigits = false;

  let previousIsolate: IsolateDirection | undefined;
  let previousKind: number | undefined;

  const classifyPiece = (text: string, digitsAsAN: boolean): number | undefined => {
    let contentEnd = text.length;
    while (contentEnd > 0 && text[contentEnd - 1] === ' ') contentEnd--;
    let hasR = false;
    let rightEligible = true;
    let leftEligible = true;
    let first: BidiClass | undefined;
    let lastContent: BidiClass | undefined;
    for (let offset = 0; offset < text.length;) {
      const cp = text.codePointAt(offset)!;
      const original = bidiClass(cp);
      // Reject real controls even if a host override might replace their type.
      switch (original) {
        case 'L': case 'R': case 'AL': case 'EN': case 'AN': case 'ES': case 'ET':
        case 'CS': case 'ON': case 'WS': break;
        default: return undefined;
      }
      if (bracket(cp)) return undefined;
      const override = classOverrideForUnit(text, offset, digitsAsAN);
      const effective = override ?? original;
      first ??= effective;
      if (offset < contentEnd) lastContent = effective;
      if (original === 'L' || effective === 'L') rightEligible = false;
      if (effective === 'R' || effective === 'AL' || effective === 'AN') leftEligible = false;
      if (offset < contentEnd && (effective === 'R' || effective === 'AL')) hasR = true;
      offset += cp > 0xffff ? 2 : 1;
    }
    if (contentEnd === 0) return SPACE;
    if (rightEligible && hasR) return RIGHT;
    if (leftEligible && first === 'L' && (lastContent === 'L' || lastContent === 'EN')) return LEFT;
    return undefined;
  };
  for (const segment of segments) {
    if (typeof segment !== 'object' || segment === null) return undefined;
    const isolate = options.isolateDirection?.(segment);
    if (isolate === 'own') return undefined;
    const text = textOf(segment);
    if (options.isTab?.(segment) === true) {
      if ((isolate !== undefined && isolate !== 'rtl')
        || (text !== undefined && text.length !== 0)) return undefined;
      kinds[rtl.length] = TAB;
      rtl.push(true);
      previousText = undefined;
      previousKind = undefined;
      continue;
    }
    if (text === undefined || text.length === 0) return undefined;
    const digitsAsAN = options.digitsAsAN?.(segment) === true;
    // Per-segment hooks above remain fresh even on a hit. This constant local
    // workspace reuses only intrinsic kind, never space context or geometry.
    const adjacent = previousKind !== undefined && text === previousText && digitsAsAN === previousDigits && isolate === previousIsolate;
    const kind = adjacent ? previousKind : classifyPiece(text, digitsAsAN);
    if (kind === undefined || (kind !== LEFT && isolate !== undefined && isolate !== 'rtl')) return undefined;
    // The level-1 end of an isolate parts two L pieces in L2.
    if (kind === LEFT && previousKind === LEFT && (isolate === 'ltr') !== (previousIsolate === 'ltr')) return undefined;
    previousText = text;
    previousDigits = digitsAsAN;
    previousIsolate = isolate;
    previousKind = kind;
    kinds[rtl.length] = kind;
    rtl.push(kind === RIGHT);
    if (kind === LEFT) hasL = true;
  }
  if (hasL) {
    for (let start = 0; start < kinds.length;) {
      if (kinds[start] !== SPACE) { start++; continue; }
      let end = start + 1;
      while (end < kinds.length && kinds[end] === SPACE) end++;
      if (start !== 0 && kinds[start - 1] !== RIGHT
        && end !== kinds.length && kinds[end] !== TAB) return undefined;
      start = end;
    }
    for (let index = 0; index < kinds.length; index++) {
      if (kinds[index] !== LEFT) kinds[index] = RIGHT;
    }
    return { order: engine.reorderVisual(kinds, 0, kinds.length), rtl };
  }
  const order: number[] = [];
  for (let index = segments.length - 1; index >= 0; index--) order.push(index);
  return { order, rtl };
}

/** Shared UAX#9 gate, including Word's run-level rtl mark when requested. */
export function segmentLineHasRtl(
  segments: readonly unknown[], options: SegmentLineBidiOptions = {},
): boolean {
  return segments.some((segment) => {
    const text = textOf(segment) ?? '';
    if (options.isRtlMarked?.(segment) || hasStrongRtl(text)) return true;
    // Numbers and marks of right-to-left text can stand on a line alone.
    const span = options.paragraphLevels?.(segment);
    return span !== undefined && span.levels.subarray(span.start, span.start + text.length)
      .some((level) => level !== REMOVED_LEVEL && (level & 1) === 1);
  });
}

/** The levels of a line whose paragraph was resolved whole: undefined where no
 * segment has its place in one. Tabs are segment separators (S); an object
 * takes the level of the one unit it is between the texts beside it. */
function lineOfParagraphLevels(
  segments: readonly unknown[], full: string, start: readonly number[], end: readonly number[],
  paragraphLevel: number, options: SegmentLineBidiOptions,
): Uint8Array | undefined {
  const spans = options.paragraphLevels && segments.map(options.paragraphLevels);
  const first = spans?.findIndex((span) => span !== undefined) ?? -1;
  if (first < 0) return undefined;
  const levels = new Uint8Array(full.length).fill(paragraphLevel);
  // UAX #9 L1: spaces before a separator and at the end of the line.
  const resetSpaces = (from: number): void => {
    for (let at = from; at >= 0 && full[at] === ' '; at -= 1) levels[at] = paragraphLevel;
  };
  let source = spans![first]!.levels;
  let next = spans![first]!.start - first;
  for (const [index, span] of spans!.entries()) {
    if (span) ({ levels: source, start: next } = span);
    const edge = span?.edges?.get(span.start);
    if (edge !== undefined) levels[start[index]! - 1] = edge;
    if (options.isTab?.(segments[index])) resetSpaces(start[index]! - 1);
    else for (let at = start[index]!; at < end[index]!; at += 1) {
      levels[at] = source[next + at - start[index]!] ?? levels[at - 1] ?? paragraphLevel;
    }
    next += end[index]! - start[index]!;
  }
  resetSpaces(full.length - 1);
  return levels;
}

/**
 * UAX#9 L2 ordering of laid-out segments. All three renderers paint complete
 * segments with Canvas; this helper supplies their visual order and per-segment
 * direction. Host hooks express Word's run isolates and PowerPoint's tab
 * separator without copying the algorithm. The segment-level approximation
 * cannot split a single styled run at an internal embedding-level boundary.
 */
export function computeSegmentLineVisualOrder(
  segments: readonly unknown[], baseRtl: boolean,
  options: SegmentLineBidiOptions = {},
): SegmentLineVisualOrder {
  return computeSegmentLineOrder(segments, baseRtl, options, false);
}

/** Source-local native shaping boundaries from the SAME authored whole-host
 * assembly and UAX #9 resolution used below. Unicode 17 / rev.51 §3.5 requires
 * shaping within resolved level runs. No font, width, occurrence identity or
 * alternate classification is introduced. Callers still own grapheme-safe
 * eligibility and may not treat a SPACE level as a visible ink direction. */
export interface SegmentNativeLevelUnit {
  readonly parentIndex: number;
  readonly startUTF16: number;
  readonly endUTF16: number;
  readonly level: number;
}
export function resolveSegmentNativeLevelUnits(
  segments: readonly unknown[], baseRtl: boolean, options: SegmentLineBidiOptions,
): readonly SegmentNativeLevelUnit[] | undefined {
  if (!isUnmodifiedNativeBidiEngine(getDefaultBidiEngine())) return undefined;
  let units: readonly SegmentNativeLevelUnit[] = [];
  computeSegmentLineOrder(segments, baseRtl, options, false, undefined,
    resolved => { units = resolved; });
  return units;
}

/** Final acquired-cell projection only. Author scopes are assembled from the
 * ORIGINAL parents. A mixed visible island cannot be split by paint, so its
 * whole line returns the parents in the order of the same resolution (#2076).
 * Default format consumers do not use this entry. */
export function computeSegmentLineSourceCellOrder(
  parents: readonly unknown[], cells: readonly SegmentLineSourceCell[],
  baseRtl: boolean, options: SegmentLineBidiOptions,
): SegmentLineSourceCellOrder {
  const legacy = (): SegmentLineSourceCellOrder => ({
    ...computeSegmentLineOrder(parents, baseRtl, options, true) as SegmentLineResolvedOrder,
    view: 'parents',
  });
  if (!options.directionFromAnyOdd) return legacy();
  let ci = 0;
  for (let pi = 0; pi < parents.length; pi++) {
    const text = textOf(parents[pi]) ?? '';
    let end = 0, count = 0;
    while (cells[ci]?.parentIndex === pi) {
      const cell = cells[ci++]!;
      if (!Number.isInteger(cell.startUTF16) || !Number.isInteger(cell.endUTF16)
        || cell.startUTF16 !== end || cell.endUTF16 < end || cell.endUTF16 > text.length
        || (text.length > 0 && cell.endUTF16 === end)
        || cell.spaceOnly !== (text.slice(cell.startUTF16, cell.endUTF16) === ' ')) return legacy();
      end = cell.endUTF16; count++;
    }
    if (count === 0 || end !== text.length || (text.length === 0 && count !== 1)) return legacy();
  }
  if (ci !== cells.length) return legacy();
  return computeSegmentLineOrder(parents, baseRtl, options, true, cells) as SegmentLineSourceCellOrder;
}

function computeSegmentLineOrder(
  segments: readonly unknown[], baseRtl: boolean,
  options: SegmentLineBidiOptions, retainAnchorLevels: boolean,
  projection?: readonly SegmentLineSourceCell[],
  retainNativeUnits?: (units: readonly SegmentNativeLevelUnit[]) => void,
): SegmentLineVisualOrder | SegmentLineResolvedOrder | SegmentLineSourceCellOrder {
  const count = segments.length;
  if (count === 0 && projection) return { view: 'cells', order: [], rtl: [], anchorLevels: new Uint8Array(0) };
  if (count === 0) return retainAnchorLevels
    ? { order: [], rtl: [], anchorLevels: new Uint8Array(0) } : { order: [], rtl: [] };
  let full = '';
  const start = new Array<number>(count);
  const end = new Array<number>(count);
  // The UAX#9 engine treats a missing entry as no override, so only authored
  // HL1 positions need storage; the array can remain sparse.
  let override: (BidiClass | undefined)[] | undefined;
  let isolates: (IsolateDirection | undefined)[] | undefined;
  if (options.isolateDirection) {
    isolates = segments.map(segment => options.isolateDirection!(segment));
    // Isolates of the base direction matter only beside others.
    if (!isolates.some(direction => direction !== undefined && (direction === 'rtl') !== baseRtl)) isolates = undefined;
  }
  for (let i = 0; i < count; i++) {
    const segment = segments[i];
    const value = textOf(segment) ?? '';
    const isolate = isolates?.[i];
    if (isolate !== undefined && (isolates![i - 1] !== isolate || isolate === 'own')) {
      full += isolate === 'rtl' ? '\u2067' : '\u2066';
    }
    const digitsAsAN = options.digitsAsAN?.(segment) === true;
    // An edge is one more character (its level: lineOfParagraphLevels).
    const span = options.paragraphLevels?.(segment);
    if (span?.edges?.has(span.start)) full += OBJECT_PLACEHOLDER;
    start[i] = full.length;
    full += value.length > 0 ? value : OBJECT_PLACEHOLDER;
    end[i] = full.length;
    if (options.isTab?.(segment)) {
      (override ??= [])[start[i]] = 'S';
    } else if (digitsAsAN) {
      const classes = override ??= [];
      for (let offset = 0; offset < value.length; offset++) {
        const type = classOverrideForUnit(value, offset, true);
        if (type !== undefined) classes[start[i]! + offset] = type;
      }
    }
    if (isolate !== undefined && (isolates![i + 1] !== isolate || isolate === 'own')) full += '\u2069';
  }
  const known = lineOfParagraphLevels(segments, full, start, end, baseRtl ? 1 : 0, options);
  const { levels, paragraphLevel } = known ? { levels: known, paragraphLevel: baseRtl ? 1 : 0 }
    : getDefaultBidiEngine().computeLevels(full, baseRtl ? 'rtl' : 'ltr', override);
  if (retainNativeUnits) {
    const units: SegmentNativeLevelUnit[] = [];
    for (let parentIndex = 0; parentIndex < count; parentIndex++) {
      const value = textOf(segments[parentIndex]) ?? '';
      if (value.length === 0) continue;
      let first = 0;
      for (let offset = 1; offset <= value.length; offset++) {
        if (offset !== value.length && levels[start[parentIndex]! + offset] === levels[start[parentIndex]! + first]) continue;
        units.push({ parentIndex, startUTF16: first, endUTF16: offset,
          level: levels[start[parentIndex]! + first]! });
        first = offset;
      }
    }
    retainNativeUnits(units);
    return { order: [], rtl: [] };
  }
  if (projection) {
    const cellStart = projection.map(cell => start[cell.parentIndex]! + cell.startUTF16);
    const cellEnd = projection.map(cell =>
      end[cell.parentIndex]! - start[cell.parentIndex]! === 1
        && (textOf(segments[cell.parentIndex]) ?? '').length === 0
        ? end[cell.parentIndex]! : start[cell.parentIndex]! + cell.endUTF16);
    const fine = projectResolvedLine(full, levels, paragraphLevel, cellStart, cellEnd, options,
      projection, true) as SegmentLineResolvedOrder | undefined;
    if (fine) return { ...fine, view: 'cells' };
    const coarse = projectResolvedLine(full, levels, paragraphLevel, start, end, options,
      undefined, true) as SegmentLineResolvedOrder;
    return { ...coarse, view: 'parents' };
  }
  return projectResolvedLine(full, levels, paragraphLevel, start, end, options, undefined, retainAnchorLevels)!;
}

function projectResolvedLine(
  full: string, levels: Uint8Array, paragraphLevel: number,
  start: readonly number[], end: readonly number[], options: SegmentLineBidiOptions,
  cells: readonly SegmentLineSourceCell[] | undefined, retainAnchorLevels: boolean,
): SegmentLineVisualOrder | SegmentLineResolvedOrder | undefined {
  const count = start.length;
  if (!options.directionFromAnyOdd) {
    const { order, segLevels } = buildVisualOrder(levels, paragraphLevel, start);
    const rtl = Array.from(segLevels, (level) => (level & 1) === 1);
    return retainAnchorLevels ? { order, rtl, anchorLevels: segLevels } : { order, rtl };
  }

  // Word's whitespace-delimited slices use a content-level paint direction.
  // Exclude trailing spaces, then choose the first anchor with that parity so
  // L2 and the Canvas direction agree for a leading-neutral RTL slice.
  const rtl = new Array<boolean>(count);
  const anchor = new Array<number>(count);
  // Segments followed by an isolate boundary, which resolved lower than their
  // content, with its offset: UAX#9 L2 ends the level run there.
  let parted: number[] | undefined;
  for (let i = 0; i < count; i++) {
    let scanEnd = end[i];
    while (scanEnd > start[i] && full[scanEnd - 1] === ' ') scanEnd--;
    let firstOdd = -1;
    let firstEven = -1;
    for (let k = start[i]; k < scanEnd; k++) {
      const level = levels[k];
      if (level === REMOVED_LEVEL) continue;
      if ((level & 1) === 1 && firstOdd < 0) firstOdd = k;
      else if ((level & 1) === 0 && firstEven < 0) firstEven = k;
    }
    if (cells && !cells[i]!.spaceOnly && firstOdd >= 0 && firstEven >= 0) return undefined;
    rtl[i] = firstOdd >= 0;
    anchor[i] = firstOdd >= 0 ? firstOdd : firstEven >= 0 ? firstEven : start[i];
    if (i + 1 < count) {
      let low = anchor[i]!;
      for (let k = end[i]!; k < start[i + 1]!; k++) if (levels[k]! < levels[low]!) low = k;
      if (low !== anchor[i]) (parted ??= []).push(i, low);
    }
  }
  if (parted) {
    const starts: number[] = [];
    const parent: number[] = [];
    for (let i = 0, next = 0; i < count; i++) {
      starts.push(anchor[i]!);
      parent.push(i);
      if (parted[next] !== i) continue;
      starts.push(parted[next + 1]!);
      next += 2;
      parent.push(-1);
    }
    const { order, segLevels } = buildVisualOrder(levels, paragraphLevel, starts);
    const visual = order.map((index) => parent[index]!).filter((index) => index >= 0);
    return retainAnchorLevels
      ? { order: visual, rtl, anchorLevels: segLevels.filter((_, index) => parent[index]! >= 0) }
      : { order: visual, rtl };
  }
  const { order, segLevels } = buildVisualOrder(levels, paragraphLevel, anchor);
  return retainAnchorLevels ? { order, rtl, anchorLevels: segLevels } : { order, rtl };
}
