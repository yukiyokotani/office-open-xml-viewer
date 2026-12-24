/**
 * Stacked text (`textRotation="255"`, ECMA-376 Part 1 §18.8.1): letters upright,
 * one below the other. The specification says no more, so columns, alignment and
 * automatic height are those Excel for Windows prints (control workbooks of
 * issue #2984: fonts, alignments, Wrap Text, line feeds and stored heights).
 *
 * One layout serves every value: plain, rich, and in symbol-encoded faces.
 */
import {
  hexToRgba, PT_TO_PX, verticalTrLongMark, verticalVertGlyphReachable, type CjkLang,
} from '@silurus/ooxml-core';
import { DEFAULT_KINSOKU_RULES, isCjkBreakChar } from '@silurus/ooxml-core/internal/text-breaks';
import type { Cell, CellFont, CellXf } from '../types.js';
import { drawStackedVerticalChar } from '../vertical-text.js';
import { buildFont } from './cell-fonts.js';
import { vMetricPx } from './cell-text.js';

/** One authored code point in its painted form and font. */
export interface StackedSlot { text: string; font: CellFont }

interface StackedColumn {
  slots: StackedSlot[];
  /** The line height of the largest font: columns are lines turned upright. */
  width: number;
  /** What vertical alignment places. */
  height: number;
}

/** Where a stacked value starts another column. */
export type StackedBreaks = 'none' | 'lineFeeds' | 'wrap';

/**
 * The height of a slot. Excel's is the line height of the font (1.1 em in MS
 * Gothic, 1.25 em in Arial, 1.7 em in Meiryo), which this renderer does not
 * know (vMetricPx). The compact end of that range never breaks a column that
 * Excel sized the row for.
 */
const SLOT_EM = 1.1;

/** Highest row Excel has, 409.5 pt. */
const MAX_ROW_PX = 546;

/**
 * Wrap Text breaks a stacked value into columns, at its line feeds and at the
 * height of the cell. So does justified or distributed alignment of either
 * axis, without Wrap Text. Fill never breaks. A text of explicit breaks (an
 * OpenDocument cell) has those alone.
 */
export function stackedBreaks(cell: Cell, xf: CellXf): StackedBreaks {
  const spreads = (align: string | null | undefined) => align === 'justify' || align === 'distributed';
  if (xf.alignH === 'fill') return 'none';
  if (xf.wrapText || spreads(xf.alignH) || spreads(xf.alignV)) return 'wrap';
  return cell.value.type === 'text' && cell.value.explicitBreaks ? 'lineFeeds' : 'none';
}

/** Excel indents stacked text along its direction, from the top or bottom edge,
 *  under every horizontal alignment that takes an indent. */
export function stackedIndentPx(xf: CellXf, indentPx: number): number {
  return xf.alignH === 'center' || xf.alignH === 'centerContinuous' ? 0 : indentPx;
}

const isSpace = (slot: StackedSlot | undefined) => slot?.text === ' ';
const codePoint = (slot: StackedSlot) => slot.text.codePointAt(0) ?? 0;

/** Whether a column may end between two slots: after a space, and beside an
 *  East Asian character unless kinsoku forbids it. */
function breaksBetween(before: StackedSlot, after: StackedSlot): boolean {
  if (isSpace(after)) return false;
  if (isSpace(before)) return true;
  const [last, first] = [codePoint(before), codePoint(after)];
  return (isCjkBreakChar(last) || isCjkBreakChar(first))
    && !DEFAULT_KINSOKU_RULES.lineEndForbidden.has(last)
    && !DEFAULT_KINSOKU_RULES.lineStartForbidden.has(first);
}

/** The columns of a stacked value, first (rightmost) to last. */
export function layoutStackedText(
  slots: readonly StackedSlot[], breaks: StackedBreaks, cellH: number, cs: number,
): StackedColumn[] {
  const columns: StackedColumn[] = [];
  let size = slots[0]?.font.size ?? 0;
  const push = (from: number, to: number, placedTo = to) => {
    const own = slots.slice(from, to);
    // An empty column is as wide as the text before it.
    if (own.length > 0) size = own.reduce((max, slot) => Math.max(max, slot.font.size), 0);
    columns.push({
      slots: own,
      width: vMetricPx(size, cs, 1.2),
      height: slots.slice(from, placedTo).reduce((sum, slot) => sum + slotHeight(slot, cs), 0),
    });
  };
  if (breaks === 'none') {
    // A line feed takes an empty slot. Excel centres or bottom-aligns the text
    // before the first one alone, and what follows runs on below it.
    const lineFeed = slots.findIndex((slot) => slot.text === '\n');
    push(0, slots.length, lineFeed < 0 ? undefined : lineFeed);
    return columns;
  }
  // Unrounded, so that a zoom level never changes the columns; a pixel of
  // slack for the rounded height of the cell.
  const limit = breaks === 'wrap' ? cellH + Math.max(1, cs) : Infinity;
  const exact = (slot: StackedSlot) => slot.font.size * PT_TO_PX * SLOT_EM * cs;
  let start = 0;
  while (start <= slots.length) {
    let end = start;
    while (end < slots.length && slots[end]!.text !== '\n') end++;
    // A column keeps one slot at least. Excel splits a word (or a number)
    // taller than the cell, and drops the spaces a column ends at.
    do {
      let next = start;
      let height = 0;
      while (next < end && (next === start || height + exact(slots[next]!) <= limit)) {
        height += exact(slots[next++]!);
      }
      if (next < end && !isSpace(slots[next])) {
        let legal = next;
        while (legal > start && !breaksBetween(slots[legal - 1]!, slots[legal]!)) legal--;
        if (legal > start) next = legal;
      }
      let last = next;
      if (next < end) {
        while (last > start && isSpace(slots[last - 1])) last--;
        while (next < end && isSpace(slots[next])) next++;
      }
      push(start, last);
      start = next;
    } while (start < end);
    start = end + 1;
  }
  return columns;
}

function slotHeight(slot: StackedSlot, cs: number): number {
  return vMetricPx(slot.font.size, cs, SLOT_EM);
}

/**
 * The slots of a value: one per code point, a combining mark included, as in
 * Excel; a variation selector stays with its character.
 */
export function stackedSlots(slots: readonly StackedSlot[]): StackedSlot[] {
  const out: StackedSlot[] = [];
  for (const slot of slots) {
    const base = out.at(-1);
    if (base && /^[\uFE00-\uFE0F\u{E0100}-\u{E01EF}]$/u.test(slot.text)) {
      out[out.length - 1] = { text: base.text + slot.text, font: base.font };
    } else out.push(slot);
  }
  return out;
}

/** The area a stacked value is aligned in, in canvas px. */
interface StackedGeom {
  x: number; y: number; width: number; height: number;
  alignH: string; alignV: string;
  leftPad: number; paddingX: number; paddingY: number;
  /** {@link stackedIndentPx}. */
  indent: number;
}

export function drawStackedText(
  ctx: CanvasRenderingContext2D, slots: readonly StackedSlot[], breaks: StackedBreaks,
  geom: StackedGeom, cs: number, fontColor: string | null | undefined, cjkFallback?: CjkLang,
): void {
  const { x, y, width, height, alignH, alignV, paddingX, paddingY, indent } = geom;
  const columns = layoutStackedText(slots, breaks, height - indent, cs);
  const total = columns.reduce((sum, column) => sum + column.width, 0);
  // Justified columns are spread from edge to edge; one alone is at the right.
  // Distributed ones are spread alike, one alone centred. (Excel starts them at
  // the centre and loses the last ones outside the cell.)
  const spread = alignH === 'justify' || (alignH === 'distributed' && columns.length > 1);
  const gap = spread && columns.length > 1
    ? Math.max(0, (width - paddingX * 2 - total) / (columns.length - 1)) : 0;
  let right = alignH === 'right' || spread ? x + width - paddingX
    : alignH === 'left' || alignH === 'fill' ? x + geom.leftPad + total
      // General alignment centres every type.
      : x + (width + total) / 2;
  const top = alignV === 'top' || (alignV === 'justify' && breaks !== 'none');
  const centered = alignV === 'center' || (alignV === 'distributed' && breaks !== 'none');
  ctx.textAlign = 'center';
  ctx.textBaseline = 'top';
  // A font (one object per run) selects its faces by all the text it paints.
  const textByFont = new Map<CellFont, string>();
  for (const { font, text } of slots) textByFont.set(font, (textByFont.get(font) ?? '') + text);
  let current: CellFont | undefined;
  for (const column of columns) {
    const centerX = right - column.width / 2;
    right -= column.width + gap;
    // Each column is aligned by its own height.
    let slotY = top ? y + paddingY + indent
      : centered ? y + (height - column.height) / 2
        : y + height - column.height - paddingY - indent;
    for (const slot of column.slots) {
      const charH = slotHeight(slot, cs);
      const cp = codePoint(slot);
      // A line feed or another control character has a slot and no glyph.
      if (cp >= 0x20) {
        if (slot.font !== current) {
          current = slot.font;
          ctx.font = buildFont(ctx, current, cs, cjkFallback, textByFont.get(current));
          const color = fontColor ?? current.color;
          ctx.fillStyle = color ? hexToRgba(color) : '#000000';
        }
        const vertCapable = verticalTrLongMark(cp) && verticalVertGlyphReachable(ctx, cp);
        drawStackedVerticalChar(ctx, slot.text, centerX, slotY, charH, vertCapable);
      }
      slotY += charH;
    }
  }
}

/**
 * The text height an automatic row gives a stacked value. A wrapped one takes
 * the fewest letters in a column whose columns fit the width; Excel keeps one
 * where the lines alone are too many for it.
 */
export function stackedAutoHeightPx(
  slots: readonly StackedSlot[], breaks: StackedBreaks, cellWidth: number,
): number {
  const tallest = (columns: StackedColumn[]) =>
    columns.reduce((max, column) => Math.max(max, column.slots.reduce((sum, slot) => sum + slotHeight(slot, 1), 0)), 0);
  if (breaks !== 'wrap') return tallest(layoutStackedText(slots, breaks, 0, 1));
  const one = slots.reduce((max, slot) => Math.max(max, slotHeight(slot, 1)), 0);
  const fits = (columns: StackedColumn[]) =>
    columns.reduce((sum, column) => sum + column.width, 0) <= cellWidth;
  if (!fits(layoutStackedText(slots, 'lineFeeds', 0, 1))) return one;
  for (let height = one; height < MAX_ROW_PX; height += one) {
    const columns = layoutStackedText(slots, breaks, height, 1);
    if (fits(columns)) return tallest(columns);
  }
  return MAX_ROW_PX;
}
