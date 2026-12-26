import type { LineLayout, ParagraphLayout, TableLayout } from './types.js';
import { stableFingerprint } from './fingerprint.js';

type NoteReferenceSourceBlock =
  | Readonly<{
      type: 'paragraph';
      runs: readonly Readonly<{
        type: string;
        noteRef?: Readonly<{ kind: 'footnote' | 'endnote'; id: string; customMarkFollows?: boolean }>;
      }>[];
    }>
  | Readonly<{
      type: 'table';
      rows: readonly Readonly<{
        cells: readonly Readonly<{ content: readonly NoteReferenceSourceBlock[] }>[];
      }>[];
    }>
  | Readonly<{ type: string }>;

/** Build default sequential numbering from first-reference order. Unreferenced
 * note-part entries do not consume a displayed number (§17.18.22/.34). */
export function buildNoteNumberMap(
  notes: readonly Readonly<{ id: string }>[] | undefined,
  referenceIds: readonly string[],
  customReferenceIds: ReadonlySet<string> = new Set(),
): Map<string, number> {
  const numbers = new Map<string, number>();
  if (!notes) return numbers;
  const available = new Set(notes.map((note) => note.id));
  let ordinal = 0;
  referenceIds.forEach((id) => {
    // CT_FtnEdnRef/@customMarkFollows: custom notes remain owned/indexed but
    // never consume an automatic ordinal. Zero suppresses in-note *Ref ink.
    if (available.has(id) && !numbers.has(id)) numbers.set(id, customReferenceIds.has(id) ? 0 : ++ordinal);
  });
  return numbers;
}

/** One section's numbering rule for a note kind (§17.11.17-.20). */
export interface SectionNoteNumberingRule {
  readonly format: string;
  readonly start: number;
  readonly restart?: 'continuous' | 'eachSect' | 'eachPage';
}

/** Number-map value of a note whose reference has a custom mark
 * (customMarkFollows): no automatic value is ever negative. */
export const CUSTOM_NOTE_MARK = -1;

function nextPageNoteOrdinal(counts: Map<number, number>, page: number | undefined): number | undefined {
  if (page === undefined) return undefined;
  const ordinal = (counts.get(page) ?? 0) + 1;
  counts.set(page, ordinal);
  return ordinal;
}

/** Display values and formats of automatic notes in first-reference order.
 * Each reference takes the rule of the section that holds it (§17.11.5/.11
 * over §17.11.4/.12): the first automatic note starts at numStart, and a
 * section whose rule restarts each section (§17.11.19 eachSect) restarts
 * its first note there. A custom mark (customMarkFollows) keeps the
 * CUSTOM_NOTE_MARK sentinel and consumes no value; numStart 0 is an ordinary
 * automatic value. Top-level sectionBreak elements end sections. */
export function buildSectionedNoteNumbers(
  notes: readonly Readonly<{ id: string }>[] | undefined,
  elements: readonly NoteReferenceSourceBlock[],
  kind: 'footnote' | 'endnote',
  ruleFor: (sectionIndex: number) => SectionNoteNumberingRule,
  customReferenceIds: ReadonlySet<string> = new Set(noteReferenceIdsInDocumentOrder(elements, kind, true)),
  /** Absent on the first pass, when eachPage numbering continues. */
  pageNumbering?: FootnoteNumberingFeedback,
): Readonly<{ values: Map<string, number>; formats: Map<string, string>; eachPageValues: Map<string, number> }> {
  const values = new Map<string, number>();
  const formats = new Map<string, string>();
  const eachPageValues = new Map<string, number>();
  if (!notes) return { values, formats, eachPageValues };
  const available = new Set(notes.map((note) => note.id));
  // WORD_EACH_PAGE_NOTE_NUMBERING: one running count advances for every
  // automatic note and numbers notes of continuous sections; it restarts at
  // numStart at the first note and where an eachSect section begins. A note
  // of an eachPage section is numbered by its place among the eachPage notes
  // on its page (1, 2, …), whatever their sections and numStart.
  let counter: number | undefined;
  let previousSection = -1;
  const pageCounts = new Map<number, number>();
  let sectionIndex = 0;
  const visitRuns = (runs: Extract<NoteReferenceSourceBlock, { runs: unknown }>['runs']) => {
    for (const run of runs) {
      const ref = run.type === 'text' ? run.noteRef : undefined;
      if (ref?.kind !== kind || ref.id.length === 0 || !available.has(ref.id) || values.has(ref.id)) continue;
      if (customReferenceIds.has(ref.id)) {
        values.set(ref.id, CUSTOM_NOTE_MARK);
        continue;
      }
      const rule = ruleFor(sectionIndex);
      counter = counter === undefined || (rule.restart === 'eachSect' && sectionIndex !== previousSection)
        ? rule.start : counter + 1;
      let value = counter;
      if (rule.restart === 'eachPage') {
        const ordinal = nextPageNoteOrdinal(pageCounts, pageNumbering?.pages.get(ref.id));
        value = pageNumbering?.pinnedNumbers.get(ref.id) ?? ordinal ?? counter;
        eachPageValues.set(ref.id, value);
      }
      values.set(ref.id, value);
      formats.set(ref.id, rule.format);
      previousSection = sectionIndex;
    }
  };
  const visit = (blocks: readonly NoteReferenceSourceBlock[], topLevel: boolean) => {
    for (const element of blocks) {
      if (element.type === 'paragraph' && 'runs' in element) visitRuns(element.runs);
      else if (element.type === 'table' && 'rows' in element) {
        for (const row of element.rows) for (const cell of row.cells) visit(cell.content, false);
      } else if (topLevel && element.type === 'sectionBreak') sectionIndex += 1;
    }
  };
  visit(elements, true);
  return { values, formats, eachPageValues };
}

/** The first physical page of each footnote reference in the laid-out main
 * story, including its tables and text boxes, for §17.11.19 eachPage numbering. */
export function footnoteReferencePages(
  layout: Readonly<{ pages: readonly Readonly<{ pageIndex: number; layers: Readonly<{ body: readonly unknown[] }> }>[] }>,
): Map<string, number> {
  const pages = new Map<string, number>();
  const visit = (node: unknown, pageIndex: number): void => {
    if (node === null || typeof node !== 'object') return;
    if (Array.isArray(node)) {
      for (const child of node) visit(child, pageIndex);
      return;
    }
    const record = node as Readonly<Record<string, unknown>>;
    const reference = record.noteReference as Readonly<{ kind?: unknown; id?: unknown }> | undefined;
    if ((record.kind === 'text' || record.kind === 'anchor-host') && reference?.kind === 'footnote'
      && typeof reference.id === 'string' && reference.id.length > 0 && !pages.has(reference.id)) {
      pages.set(reference.id, pageIndex);
    }
    for (const key of ['lines', 'placements', 'rows', 'cells', 'blocks', 'layout', 'story', 'textBoxes', 'drawings']) {
      if (key in record) visit(record[key], pageIndex);
    }
  };
  for (const page of layout.pages) visit(page.layers.body, page.pageIndex);
  return pages;
}

export interface FootnoteNumberingFeedback {
  readonly pages: ReadonlyMap<string, number>;
  readonly pinnedNumbers: ReadonlyMap<string, number>;
}

type FootnoteNumberingObservation = Readonly<{
  pages: ReadonlyMap<string, number>;
  pageCount: number;
  referencePageTotal: number;
  numbers: ReadonlyMap<string, number>;
}>;

/** §17.11.19 makes the label depend on the reference page. If label widths
 * make pagination cycle, keep the moving references' labels from the phase
 * with more pages, then the one with references farther forward overall.
 * The other marks use physical page counts. If a pinned mark still
 * oscillates by changing neighboring ordinals, stop counting that mark
 * toward the other labels on pages it visits. */
export function createFootnoteNumberingPagination() {
  const seen = new Map<string, { index: number; changes: number }>();
  const history: FootnoteNumberingObservation[] = [];
  const excludedFromCounts = new Set<string>();
  let cyclePins: ReadonlyMap<string, number> = new Map();
  let feedback: FootnoteNumberingFeedback | undefined;
  let frozenNumbers: ReadonlyMap<string, number> | undefined;
  let changes = 0;
  let generation = 0;
  return {
    get feedback() { return feedback; },
    observe(
      layout: Parameters<typeof footnoteReferencePages>[0],
      numbers: ReadonlyMap<string, number> = new Map(),
      otherFeedback: unknown,
      passesRemaining: number,
    ) {
      const pages = footnoteReferencePages(layout);
      for (const id of pages.keys()) {
        if (!numbers.has(id) || excludedFromCounts.has(id)) pages.delete(id);
      }
      if (!frozenNumbers) {
        const previous = feedback?.pages;
        let changed = previous?.size !== pages.size;
        let referencePageTotal = 0;
        for (const [id, page] of pages) {
          changed ||= previous?.get(id) !== page;
          referencePageTotal += page;
        }
        if (previous && changed) changes++;
        const observation = { pages, pageCount: layout.pages.length, referencePageTotal, numbers };
        const state = stableFingerprint('footnote-numbering-pagination', [otherFeedback, Object.fromEntries(pages)]);
        const lastSeenAt = seen.get(state);
        const cycle = lastSeenAt && lastSeenAt.changes !== changes;
        // Hold the applied labels with two passes left so reserves can
        // update once and then be confirmed without a further width change.
        if (changes > 0 && passesRemaining <= 2) {
          frozenNumbers = numbers;
        } else if (cycle) {
          let preferred: FootnoteNumberingObservation = observation;
          const moving = new Set<string>();
          // The closing phase repeats the first phase's observed pages.
          // Comparing against that map also picks up disappearing references.
          for (let index = lastSeenAt.index + 1; index < history.length; index++) {
            const candidate = history[index]!;
            if (candidate.pageCount > preferred.pageCount
              || (candidate.pageCount === preferred.pageCount && candidate.referencePageTotal > preferred.referencePageTotal)) {
              preferred = candidate;
            }
            for (const [id, page] of candidate.pages) {
              if (pages.get(id) !== page) moving.add(id);
            }
            for (const id of pages.keys()) {
              if (!candidate.pages.has(id)) moving.add(id);
            }
          }
          const pinnedNumbers = new Map(cyclePins);
          for (const id of moving) {
            if (pinnedNumbers.has(id)) {
              // A pinned mark can still move if it changes the following
              // marks' numbers. Remove its contribution to that feedback.
              excludedFromCounts.add(id);
              pages.delete(id);
            } else {
              const number = preferred.numbers.get(id) ?? numbers.get(id);
              if (number !== undefined) pinnedNumbers.set(id, number);
            }
          }
          cyclePins = pinnedNumbers;
          seen.clear();
          history.length = 0;
          generation++;
          // Seed the new cycle history with the outgoing state that the
          // solver will record for this pass. Its applied numbers predate
          // the new pins, so leave it out of the phase history.
          const outgoing = stableFingerprint('footnote-numbering-pagination', [otherFeedback, Object.fromEntries(pages)]);
          seen.set(outgoing, { index: -1, changes });
        } else {
          seen.set(state, { index: history.length, changes });
          history.push(observation);
        }
      }
      if (frozenNumbers) {
        seen.clear();
        history.length = 0;
        // The labels stay fixed as fields and reserves settle. Compare them
        // with current page ordinals in source order and pin only mismatches.
        const pinnedNumbers = new Map(cyclePins);
        const counts = new Map<number, number>();
        for (const [id, number] of frozenNumbers) {
          const ordinal = nextPageNoteOrdinal(counts, pages.get(id));
          if (number !== ordinal) pinnedNumbers.set(id, number);
        }
        feedback = { pages, pinnedNumbers };
        return { generation, frozen: true };
      }
      feedback = { pages, pinnedNumbers: cyclePins };
      return { generation, frozen: false, pages: Object.fromEntries(pages) };
    },
  };
}

/** Index note-part entries by their OOXML id for story acquisition. */
export function indexNotes<T extends Readonly<{ id: string }>>(
  notes: readonly T[] | undefined,
): Map<string, T> {
  const indexed = new Map<string, T>();
  if (!notes) return indexed;
  for (const note of notes) indexed.set(note.id, note);
  return indexed;
}

/** For each footnote id the main document story references more than once,
 * the index of the last top-level element that references it. A recovery
 * permission is granted per id, so it reaches every occurrence (#2113,
 * `notePublicationPageLimit`). */
export function repeatedFootnoteLastReferenceIndexes(
  elements: readonly NoteReferenceSourceBlock[],
): ReadonlyMap<string, number> {
  const counts = new Map<string, number>();
  const last = new Map<string, number>();
  const visit = (blocks: readonly NoteReferenceSourceBlock[], index: number) => {
    for (const element of blocks) {
      if (element.type === 'paragraph' && 'runs' in element) {
        for (const run of element.runs) {
          if (run.type === 'text' && run.noteRef?.kind === 'footnote' && run.noteRef.id.length > 0) {
            counts.set(run.noteRef.id, (counts.get(run.noteRef.id) ?? 0) + 1);
            last.set(run.noteRef.id, index);
          }
        }
      } else if (element.type === 'table' && 'rows' in element) {
        for (const row of element.rows) for (const cell of row.cells) visit(cell.content, index);
      }
    }
  };
  elements.forEach((element, index) => visit([element], index));
  return new Map([...last].filter(([id]) => (counts.get(id) ?? 0) > 1));
}

/** Collect first reference order from the main document story. */
export function noteReferenceIdsInDocumentOrder(
  elements: readonly NoteReferenceSourceBlock[],
  kind: 'footnote' | 'endnote',
  customOnly = false,
): readonly string[] {
  const ids: string[] = [];
  const seen = new Set<string>();
  for (const element of elements) {
    if (element.type === 'paragraph' && 'runs' in element) {
      for (const run of element.runs) {
        if (run.type !== 'text'
          || run.noteRef?.kind !== kind
          || run.noteRef.id.length === 0
          || (customOnly && run.noteRef.customMarkFollows !== true)
          || seen.has(run.noteRef.id)) continue;
        seen.add(run.noteRef.id);
        ids.push(run.noteRef.id);
      }
    } else if (element.type === 'table' && 'rows' in element) {
      for (const row of element.rows) for (const cell of row.cells) {
        for (const id of noteReferenceIdsInDocumentOrder(cell.content, kind, customOnly)) {
          if (seen.has(id)) continue;
          seen.add(id);
          ids.push(id);
        }
      }
    }
  }
  return Object.freeze(ids);
}

function noteIdsInRetainedLines(
  lines: readonly LineLayout[],
  kind: 'footnote' | 'endnote',
): readonly string[] {
  return Object.freeze([...new Set(lines.flatMap((line) => line.placements.flatMap((placement) => (
    (placement.kind === 'text' || placement.kind === 'anchor-host') && placement.noteReference?.kind === kind
      && placement.noteReference.id !== ''
      ? [placement.noteReference.id]
      : []
  ))))]);
}

function tableNoteIds(
  table: TableLayout,
  kind: 'footnote' | 'endnote',
): readonly string[] {
  return table.rows.flatMap((row) => 'ownership' in row && row.ownership === 'repeated-header' ? [] : row.cells.flatMap(
    (cell) => cell.blocks.flatMap((block) => noteIdsInRetainedSlice(block.layout, kind)),
  ));
}

function noteIdsInRetainedSlice(
  slice: ParagraphLayout | TableLayout,
  kind: 'footnote' | 'endnote',
): readonly string[] {
  const ids = slice.kind === 'paragraph'
    ? noteIdsInRetainedLines(slice.lines, kind)
    : tableNoteIds(slice, kind);
  return Object.freeze([...new Set(ids)]);
}

/** Whether `node` refers to a footnote at any depth: in its lines, and in
 * everything a paragraph or table holds outside them that the layout keeps
 * (nested tables, positioned tables and their resolved placements, text
 * boxes and drawings, at any depth: the members footnoteReferencePages
 * reads, and a table's positioned children). Stops at the first reference.
 * The answer of each paragraph, table and text box is kept, so asking again
 * for one, or for anything that holds it, reads none of its lines again. */
export function refersToFootnote(node: ParagraphLayout | TableLayout): boolean {
  return nodeRefersToFootnote(node);
}
const nodesReferringToFootnotes = new WeakMap<object, boolean>();
const FOOTNOTE_REFERENCE_MEMBERS = [
  'lines', 'placements', 'rows', 'cells', 'blocks', 'layout', 'story', 'textBoxes', 'drawings',
  'floatingTables', 'resolvedFloatingTables', 'child',
] as const;

function nodeRefersToFootnote(node: unknown): boolean {
  if (node === null || typeof node !== 'object') return false;
  if (Array.isArray(node)) return node.some(nodeRefersToFootnote);
  const record = node as Readonly<Record<string, unknown>>;
  const cached = record.kind === 'paragraph' || record.kind === 'table' || record.kind === 'textbox';
  if (cached) {
    const known = nodesReferringToFootnotes.get(node);
    if (known !== undefined) return known;
  }
  const reference = record.noteReference as Readonly<{ kind?: unknown }> | undefined;
  const result = ((record.kind === 'text' || record.kind === 'anchor-host') && reference?.kind === 'footnote')
    || FOOTNOTE_REFERENCE_MEMBERS.some((key) => key in record && nodeRefersToFootnote(record[key]));
  if (cached) nodesReferringToFootnotes.set(node, result);
  return result;
}

export function footnoteIdsInRetainedLines(lines: readonly LineLayout[]): readonly string[] {
  return noteIdsInRetainedLines(lines, 'footnote');
}

/** §17.11.21 / §17.18.34 assign the note to the physical page that paints its
 * reference; after splitting, parser-level paragraph/table identity is too broad.
 *
 * A header row repeated on a continuation page (§17.4.50) is a copy: its
 * reference marks print again, but its notes are printed on the page of the
 * source row alone (Windows Word, compatibility modes 14 and 15, one and two
 * columns, notes of two lines and of more than a page). */
export function footnoteIdsInRetainedSlice(
  slice: ParagraphLayout | TableLayout,
): readonly string[] {
  return noteIdsInRetainedSlice(slice, 'footnote');
}

interface FootnoteReferenceLineExtent {
  readonly ids: readonly string[];
  readonly aboveRowPt: number;
  readonly opensRow: boolean;
  readonly abovePt: number;
  readonly belowPt: number;
}

/** Where the lines that refer to footnotes stand in a table fragment, from its
 * top: the least extent that ends the fragment above such a line, and the one
 * that ends it below the line. Both hold the bottom margins of the cells the
 * line is in. `aboveRowPt` ends it above the table row of the line. An
 * exact row is not cut, so both extents of its lines are those of the row,
 * or of the outermost exact row around it.
 * `opensRow`: no line of the row is above. Rotated cells (§17.4.72) have no such line.
 * `originPt`: where the fragment starts in the extent that is measured. */
export function footnoteReferenceLineExtents(
  table: TableLayout,
  originPt = 0,
): FootnoteReferenceLineExtent[] {
  const extents: FootnoteReferenceLineExtent[] = [];
  const visit = (current: TableLayout, topPt: number, marginsPt: number, outerRowPt?: number, outerExactRowPt?: number) => {
    if (!refersToFootnote(current)) return;
    for (const row of current.rows) for (const cell of 'ownership' in row && row.ownership === 'repeated-header' ? [] : row.cells) {
      if (cell.verticalText) continue;
      const cellTopPt = topPt + cell.flowBounds.yPt;
      const bottomPt = marginsPt + Math.max(0, cell.flowBounds.yPt + cell.flowBounds.heightPt
        - (cell.contentBounds.yPt + cell.contentBounds.heightPt));
      const ownRowPt = topPt + cell.contentBounds.yPt + bottomPt;
      const aboveRowPt = outerRowPt ?? ownRowPt;
      for (const { layout, offsetPt } of cell.blocks) {
        const dyPt = cellTopPt + offsetPt;
        if (layout.kind === 'table') {
          visit(layout, dyPt, bottomPt, aboveRowPt, outerExactRowPt ?? (cell.clipBounds ? ownRowPt : undefined));
          continue;
        }
        layout.lines.forEach((line, index) => {
          const ids = footnoteIdsInRetainedLines([line]);
          if (ids.length === 0) return;
          const lineTopPt = dyPt + line.bounds.yPt - layout.flowBounds.yPt;
          const opensRow = lineTopPt + bottomPt <= aboveRowPt + 1e-6;
          const exactEndPt = cellTopPt + cell.flowBounds.heightPt;
          if (cell.clipBounds && (cell.verticalMerge === 'none' || lineTopPt >= exactEndPt)) {
            extents.push(Object.freeze({ ids, aboveRowPt, opensRow, abovePt: outerExactRowPt ?? ownRowPt, belowPt: exactEndPt + marginsPt }));
            return;
          }
          extents.push(Object.freeze({
            ids,
            aboveRowPt,
            opensRow,
            abovePt: lineTopPt + bottomPt,
            // `offsetPt` is below the space before the paragraph.
            belowPt: (index === layout.lines.length - 1 ? dyPt + layout.advancePt - layout.spacing.beforePt
              : lineTopPt + line.advancePt) + bottomPt,
          }));
        });
      }
    }
  };
  visit(table, originPt - table.flowBounds.yPt, 0);
  return extents;
}

/** The extent from the top of a row that holds the first line of its cells. */
export function firstLineExtentPt(row: TableLayout['rows'][number]): number {
  return Math.max(0, ...row.cells.map((cell) => {
    const first = cell.blocks[0];
    if (!first) return 0;
    const linePt = first.layout.kind === 'table' ? first.layout.advancePt : first.layout.lines[0]?.advancePt ?? 0;
    return cell.flowBounds.yPt - row.flowBounds.yPt + first.offsetPt + linePt
      + Math.max(0, cell.flowBounds.yPt + cell.flowBounds.heightPt - (cell.contentBounds.yPt + cell.contentBounds.heightPt));
  }));
}

/** §17.18.22: unreferenced endnotes are not displayed. */
export function endnoteIdsInRetainedSlice(
  slice: ParagraphLayout | TableLayout,
): readonly string[] {
  return noteIdsInRetainedSlice(slice, 'endnote');
}
