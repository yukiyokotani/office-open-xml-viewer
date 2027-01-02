import type { DefinedName } from '../../types.js';
import { parseA1 } from '../../a1.js';
import { MAX_WORKSHEET_COL, MAX_WORKSHEET_ROW } from '../grid-geometry.js';

/** Consecutive rows or columns, 1-based, both ends included. */
export interface Span {
  readonly first: number;
  readonly last: number;
}

/** One range of a print name. A direction that the range covers whole (`$A:$C`
 *  has all rows) is absent. */
export interface NamedRange {
  readonly rows?: Span;
  readonly cols?: Span;
}

/** The ranges of `_xlnm.Print_Area` or `_xlnm.Print_Titles` (ECMA-376 §18.2.5),
 *  in list order. A part that is not a plain range is left out. */
export function printNameRanges(
  names: readonly DefinedName[] | undefined, name: '_xlnm.Print_Area' | '_xlnm.Print_Titles',
): NamedRange[] {
  // The sheet's own names follow those of the workbook.
  const formula = names?.filter((entry) => entry.name === name).at(-1)?.formula ?? '';
  // Commas and exclamation marks may stand in a quoted sheet name.
  return (formula.match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? []).flatMap((part) => {
    const range = parseRange(part.replace(/^\s*(?:'(?:[^']|'')*'|[^'!(#]*)!/, '').trim());
    return range ? [range] : [];
  });
}

function parseRange(text: string): NamedRange | null {
  const isRange = text.includes(':');
  const match = /^\$?([A-Z]{1,3})?\$?(\d{1,7})?(?::\$?([A-Z]{1,3})?\$?(\d{1,7})?)?$/.exec(text);
  if (!match) return null;
  const [, col, row] = match;
  const [endCol, endRow] = isRange ? [match[3], match[4]] : [col, row];
  // Both ends name the same: cells, columns or rows. A single end names a cell.
  if (!col !== !endCol || !row !== !endRow || !(isRange ? col || row : col && row)) return null;
  const cols = col && endCol ? span(parseA1(`${col}1`)?.col, parseA1(`${endCol}1`)?.col, MAX_WORKSHEET_COL) : undefined;
  const rows = row && endRow ? span(parseA1(`A${row}`)?.row, parseA1(`A${endRow}`)?.row, MAX_WORKSHEET_ROW) : undefined;
  return cols === null || rows === null ? null : { rows, cols };
}

/** `null` if an end is off the grid, `undefined` if the span is all of the axis. */
function span(a: number | undefined, b: number | undefined, size: number): Span | null | undefined {
  if (a === undefined || b === undefined) return null;
  const first = Math.min(a, b);
  const last = Math.max(a, b);
  return first === 1 && last === size ? undefined : { first, last };
}
