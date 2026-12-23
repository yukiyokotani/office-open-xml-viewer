/**
 * Laid-out table cell paragraphs, kept between the two passes of a table and between its paints.
 */
import type { Paragraph } from '../types';
import type { LayoutSegment, LayoutLine } from './text-model.js';
import { layoutParagraph } from './text-layout.js';

/**
 * Paragraph layouts that renderTable's row sizing measured, kept for the paint
 * of the same cells. Row sizing measures a cell at the width and colour it is
 * painted with, so paint reuses those lines instead of breaking every
 * paragraph twice.
 *
 * - It is passed explicitly to the cell's own renderTextBody calls
 *   (TableLayoutAccess), never held in module state, so no other text body
 *   (a nested render on another canvas or with another render context, an
 *   onTextRun consumer) can see it.
 * - Only row sizing records, and only for cells on the growth rule, whose
 *   paint lays the same paragraphs out the same way. Paint, cells that row
 *   sizing skips (shrink-to-fit) and cells on the earlier rule (rotated,
 *   stacked, warped, multi-column, ODF) store nothing, so trial layouts (a
 *   shrink search at many scales) are never kept.
 * - Retention is bounded by payload, not by line count: recording stops
 *   once TABLE_LAYOUT_RETAINED_PAYLOAD units (segments, metric marks, the
 *   characters of their text, layoutPayload, and each distinct CSS font
 *   string once, interned in `fonts`) are held, and a painted cell drops its
 *   paragraphs. A large table reuses the layouts of its first cells and lays
 *   the rest out again, as it would without the memo: past the bound it
 *   costs a measure and a paint per cell. Matching paint-only cost there
 *   would mean holding every layout until the table background, which needs
 *   every row height, is painted. Nothing outlives renderTable, so a font that
 *   loads later is picked up by the next render.
 * - Recorded lines are frozen. Everything a layout pass or paint derives from
 *   them (fontAlgn offsets, resolved tab widths) goes on that pass's own copy,
 *   so a discarded pass cannot change what a later pass paints.
 */
export interface TableLayoutMemo {
  layouts: Map<Paragraph, Map<string, readonly LayoutLine[]>>;
  /** Payload currently held: layoutPayload of every retained layout plus
   * the length of every string in `fonts`. */
  payload: number;
  /** The CSS font strings of retained segments and marks, each held once and
   * shared (interned) by every retained segment that uses it, with the
   * number of retained segments and marks using it. */
  fonts?: Map<string, { font: string; refs: number }>;
}

/** What renderTable hands one cell's renderTextBody call. */
export interface TableCellText {
  /** Measured layouts for reuse (TableLayoutAccess). */
  layouts?: TableLayoutAccess;
  /** A growth-rule cell: size and paint by the painted line box. */
  paintedLineBox?: boolean;

}

/** A cell's view of the memo: `record` is true for row sizing of a cell
 * whose paint reuses the result. */
interface TableLayoutAccess {
  memo: TableLayoutMemo;
  record: boolean;
}

/** Retention bound of TableLayoutMemo, in layoutPayload units (about one
 * small object or one UTF-16 unit each). Memory policy only: past it,
 * layouts are computed again and paint is unchanged. */
const TABLE_LAYOUT_RETAINED_PAYLOAD = 65_536;

/** What a layout retains apart from its font strings: one unit per line,
 * segment and metric mark, and one per text character. */
function layoutPayload(lines: readonly LayoutLine[]): number {
  let payload = 0;
  for (const line of lines) {
    payload += 1;
    for (const seg of line.segments) payload += 1 + seg.text.length;
    for (const mark of line.metricMarks ?? []) payload += 1 + mark.text.length;
  }
  return payload;
}

/** Every segment and metric mark of a layout. */
function* layoutPieces(lines: readonly LayoutLine[]): Generator<LayoutSegment> {
  for (const line of lines) {
    yield* line.segments;
    if (line.metricMarks) yield* line.metricMarks;
  }
}

function freezeLayout(lines: LayoutLine[]): LayoutLine[] {
  for (const line of lines) {
    for (const seg of line.segments) Object.freeze(seg);
    Object.freeze(line.segments);
    if (line.metricMarks) {
      for (const mark of line.metricMarks) Object.freeze(mark);
      Object.freeze(line.metricMarks);
    }
    Object.freeze(line);
  }
  return Object.freeze(lines) as LayoutLine[];
}

/** One renderTextBody call's layouts, for its current font scale only: a
 * new scale (a normAutofit or shrink-to-fit trial) releases the previous
 * scale's layouts, so discarded trials are not kept. */
export interface CallLayouts {
  fontScale: number | undefined;
  byParagraph: Map<Paragraph, Map<string, LayoutLine[]>>;
}

let callLayoutsProbe: ((retained: number) => void) | undefined;

/** Tests only: observe how many layouts a call holds after each store. */
export function probeCallLayoutsForTest(probe: ((retained: number) => void) | undefined): void {
  callLayoutsProbe = probe;
}

export function tableParagraphLayout(
  access: TableLayoutAccess | undefined,
  callLayouts: CallLayouts,
  ...args: Parameters<typeof layoutParagraph>
): LayoutLine[] {
  const [ctx, para, ...rest] = args;
  const fontScale = args[9];
  if (callLayouts.fontScale !== fontScale) {
    callLayouts.fontScale = fontScale;
    callLayouts.byParagraph.clear();
  }
  // Object inputs (render context) are the same throughout one call and one
  // table, so the key holds the scalar inputs.
  const key = rest.map((value) => typeof value === 'object' ? '' : String(value)).join('|');
  let inCall = callLayouts.byParagraph.get(para);
  if (!inCall) callLayouts.byParagraph.set(para, inCall = new Map());
  const fromCall = inCall.get(key);
  if (fromCall) return fromCall;
  const cached = access?.memo.layouts.get(para)?.get(key) as LayoutLine[] | undefined;
  if (cached) {
    inCall.set(key, cached);
    return cached;
  }
  const lines = layoutParagraph(ctx, para, ...rest);
  inCall.set(key, lines);
  if (callLayoutsProbe) {
    let retained = 0;
    for (const byKey of callLayouts.byParagraph.values()) retained += byKey.size;
    callLayoutsProbe(retained);
  }
  if (!access) return lines;
  const { memo, record } = access;
  if (!record) return lines;
  // A CSS font string carries the authored family names, so it is not
  // bounded by the text: each distinct one is charged once, when the memo
  // first holds it, and shared by the segments that use it.
  const fonts = memo.fonts ??= new Map();
  let payload = layoutPayload(lines);
  const added = new Set<string>();
  for (const piece of layoutPieces(lines)) {
    if (!fonts.has(piece.font) && !added.has(piece.font)) {
      added.add(piece.font);
      payload += piece.font.length;
    }
  }
  if (memo.payload + payload > TABLE_LAYOUT_RETAINED_PAYLOAD) return lines;
  for (const piece of layoutPieces(lines)) {
    let entry = fonts.get(piece.font);
    if (!entry) fonts.set(piece.font, entry = { font: piece.font, refs: 0 });
    entry.refs++;
    piece.font = entry.font;
  }
  let byKey = memo.layouts.get(para);
  if (!byKey) memo.layouts.set(para, byKey = new Map());
  byKey.set(key, freezeLayout(lines));
  memo.payload += payload;
  return lines;
}

export function dropTableLayouts(memo: TableLayoutMemo, paragraphs: readonly Paragraph[]): void {
  for (const para of paragraphs) {
    const byKey = memo.layouts.get(para);
    if (!byKey) continue;
    for (const lines of byKey.values()) {
      memo.payload -= layoutPayload(lines);
      for (const piece of layoutPieces(lines)) {
        const entry = memo.fonts?.get(piece.font);
        if (entry && --entry.refs === 0) {
          memo.fonts!.delete(piece.font);
          memo.payload -= piece.font.length;
        }
      }
    }
    memo.layouts.delete(para);
  }
}
