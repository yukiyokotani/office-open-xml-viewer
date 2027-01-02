import type { XlsxWorksheetLimits } from '@silurus/ooxml-core';
import { dropGrids } from './formula.js';
import type { Cell, Worksheet, WorksheetCellRange } from './types.js';

/** The cells read of a sheet, all worksheets whose formulas name it share. */
export interface FormulaSource {
  /** Absent while there are none: unread, unreadable, or given up. */
  cells?: readonly Cell[];
  /** The length of their texts in UTF-8. */
  textBytes: number;
}

/** The areas of another sheet that the conditional-formatting formulas of a worksheet
 * name, as the parser sends them. Projections of the worksheet share the object. */
export interface FormulaSheet {
  name: string;
  ranges: readonly WorksheetCellRange[];
  source?: FormulaSource;
}

interface Kept extends FormulaSource { ranges: readonly WorksheetCellRange[]; all: boolean }

/** What to read of a sheet, as the parser's `formula_cells` takes it: its name, four
 * numbers for each area, whether to take all its cells if there is room for them, and the
 * room: a number of cells and the length of their texts. */
export type FormulaCellsRequest = [name: string, areas: Uint32Array, all: boolean, cells: number, textBytes: number];

/** Nothing for a sheet that cannot be read, and without `cells` if there is no room. */
type Answer = { cells?: Cell[]; textBytes: number; all: boolean } | null;

/** Every cell read is looked up in the areas. The parser sends at most as many. */
const MAX_AREAS = 32;

/** The areas that the worksheet names, if any. Not part of the public model. */
export const formulaSheetsOf = (worksheet: Worksheet): readonly FormulaSheet[] => (worksheet as { formulaSheets?: FormulaSheet[] }).formulaSheets ?? [];

const contains = (a: WorksheetCellRange, b: WorksheetCellRange) => a.top <= b.top && a.left <= b.left && a.bottom >= b.bottom && a.right >= b.right;
const covers = (kept: Kept | undefined, ranges: readonly WorksheetCellRange[]): kept is Kept => (
  !!kept && (kept.all || ranges.every((range) => kept.ranges.some((area) => contains(area, range)))));

const keyOf = (sheets: readonly FormulaSheet[], { name }: FormulaSheet) => (
  JSON.stringify([name, sheets.map((sheet) => [sheet.name, sheet.ranges])]));

/**
 * The cached cells of other sheets that conditional-formatting formulas need. They are
 * read when the rules of a worksheet are first evaluated, once for each sheet, whatever
 * number of worksheets names it: a worksheet that names cells not read yet makes the
 * second and last reading take the whole sheet, if there is room for it.
 *
 * All of them together take at most what one worksheet may (`maxCells`,
 * `maxOwnedUtf8Bytes`), in addition to the worksheets retained. Without room the sheets
 * that were not used for longest are given up, to be read again on demand. A sheet
 * that does not fit alongside the others a worksheet names stays unread, which makes the
 * formulas that need it unsupported. It never makes a worksheet fail.
 */
export class FormulaCells {
  /** In the order of their last use. */
  private kept = new Map<string, Kept>();
  /** What cannot be read, or has no room. */
  private failed = new Set<string>();
  /** Nothing is kept but what the worksheet names, and that alone is read. */
  private exact = false;

  /** `lent`: the caller owns the worksheets, and may copy or store them. Each has only
   * the cells that it names, and keeps them. */
  constructor(
    private readonly limits: Pick<Required<XlsxWorksheetLimits>, 'maxCells' | 'maxOwnedUtf8Bytes'>,
    private readonly lent = false,
  ) {}

  /** Gives the worksheet the cells that are kept. Returns what has to be read for it,
   * and is to be called again once that is added. */
  request(worksheet: Worksheet): FormulaCellsRequest | undefined {
    const sheets = formulaSheetsOf(worksheet);
    const wanted = this.wanted(sheets);
    let { maxCells, maxOwnedUtf8Bytes } = this.limits;
    for (const sheet of sheets) {
      const source = this.kept.get(sheet.name);
      if (!covers(source, sheet.ranges)) continue;
      maxCells -= source.cells?.length ?? 0;
      maxOwnedUtf8Bytes -= source.textBytes;
      attach(sheet, this.lent ? namedPart(source, sheet.ranges) : source, this.lent);
      this.kept.delete(sheet.name);
      this.kept.set(sheet.name, source);
    }
    if (!wanted) {
      this.exact = false;
      return undefined;
    }
    const areas = this.areasToRead(wanted).flatMap(({ top, left, bottom, right }) => [top, left, bottom, right]);
    return [wanted.name, new Uint32Array(areas), this.kept.has(wanted.name), maxCells, maxOwnedUtf8Bytes];
  }

  /** Takes the answer to the request that was made last. */
  add(worksheet: Worksheet, json: Uint8Array): void {
    const sheets = formulaSheetsOf(worksheet);
    const wanted = this.wanted(sheets)!;
    const answer = JSON.parse(new TextDecoder().decode(json)) as Answer;
    if (!answer?.cells) {
      // Reading the whole sheet may fail behind the areas.
      if (this.exact || (!answer && !this.kept.has(wanted.name))) this.failed.add(keyOf(sheets, wanted));
      else {
        this.clear();
        this.exact = true;
      }
      return;
    }
    const source = { ...answer, ranges: this.areasToRead(wanted) } as Kept;
    const before = this.kept.get(wanted.name);
    if (before && covers(source, before.ranges)) {
      // Worksheets that use the cells read before get the new ones too.
      if (before.cells) dropGrids(before.cells);
      Object.assign(before, source);
    } else {
      if (before) this.giveUp(wanted.name, before);
      this.kept.set(wanted.name, source);
    }
    let cells = 0;
    let textBytes = 0;
    for (const source of this.kept.values()) {
      cells += source.cells?.length ?? 0;
      textBytes += source.textBytes;
    }
    for (const [name, source] of this.kept) {
      if (cells <= this.limits.maxCells && textBytes <= this.limits.maxOwnedUtf8Bytes) break;
      if (sheets.some((sheet) => sheet.name === name)) continue;
      cells -= source.cells?.length ?? 0;
      textBytes -= source.textBytes;
      this.giveUp(name, source);
    }
  }

  clear(): void {
    for (const [name, source] of this.kept) this.giveUp(name, source);
  }

  /** The first sheet that has to be read. */
  private wanted(sheets: readonly FormulaSheet[]): FormulaSheet | undefined {
    return sheets.find((sheet) => !covers(this.kept.get(sheet.name), sheet.ranges) && !this.failed.has(keyOf(sheets, sheet)));
  }

  private areasToRead({ name, ranges }: FormulaSheet): readonly WorksheetCellRange[] {
    const more = this.kept.get(name)?.ranges.filter((area) => !ranges.some((range) => contains(range, area))) ?? [];
    return more.length + ranges.length > MAX_AREAS ? ranges : [...ranges, ...more];
  }

  private giveUp(name: string, source: Kept): void {
    this.kept.delete(name);
    if (!this.lent) dropFormulaSource(source);
  }
}

/** Frees the cells, to which compiled formulas refer as well. The formulas are compiled
 * again before their next use (`formulaCellsChanged`). */
function dropFormulaSource(source: FormulaSource): void {
  if (source.cells) {
    dropGrids(source.cells);
    (source.cells as Cell[]).length = 0;
  }
  source.cells = undefined;
  source.textBytes = 0;
}

/** Only what the caller owns is copied with the model. */
function attach(sheet: FormulaSheet, source: FormulaSource, enumerable: boolean): void {
  Object.defineProperty(sheet, 'source', { value: source, enumerable, configurable: true });
}

const namedParts = new WeakMap<readonly Cell[], Map<string, FormulaSource>>();

/** The cells within the areas, for all worksheets that name the same. */
function namedPart({ cells }: FormulaSource, ranges: readonly WorksheetCellRange[]): FormulaSource {
  if (!cells) return { textBytes: 0 };
  const parts = namedParts.get(cells) ?? new Map<string, FormulaSource>();
  namedParts.set(cells, parts);
  const key = JSON.stringify(ranges);
  const part = parts.get(key) ?? {
    cells: cells.filter(({ row: top, col: left }) => ranges.some((range) => contains(range, { top, left, bottom: top, right: left }))),
    textBytes: 0,
  };
  parts.set(key, part);
  return part;
}

/** Gives the formulas of all worksheets of a workbook the cells of each other. `read` gives
 * a worksheet those of a sheet that cannot be read to its end. */
export function shareWorksheetCells(worksheets: readonly Worksheet[], read: (worksheet: Worksheet) => void): void {
  const byName = new Map(worksheets.map((worksheet) => [worksheet.name, worksheet]));
  const sources = new Map<string, FormulaSource>();
  for (const worksheet of worksheets) {
    const sheets = formulaSheetsOf(worksheet);
    if (sheets.some(({ name }) => byName.get(name)?.parseError)) read(worksheet);
    for (const sheet of sheets) {
      const named = byName.get(sheet.name);
      if (!named || named.parseError) continue;
      const source = sources.get(sheet.name) ?? { cells: named.rows.flatMap((row) => row.cells), textBytes: 0 };
      sources.set(sheet.name, source);
      attach(sheet, namedPart(source, sheet.ranges), true);
    }
  }
}
