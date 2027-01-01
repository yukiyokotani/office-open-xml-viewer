import type { BodyAcquisitionState } from './acquisition-context.js';
import {
  paragraphAcquisitionCacheOf,
  type ParagraphAcquisitionRuntimeCache,
} from './runtime-state.js';
import { hasReferenceField } from './reference-fields.js';
import type { RetainedTableAcquisition } from './table-acquisition.js';
import type { TableLayoutSource } from './table-source-acquisition.js';
import type { LayoutServices } from './types.js';

/**
 * Cross-pass memo for top-level body table acquisitions.
 *
 * One pagination execution can run several complete body passes over the same
 * source: anchor-destination convergence, the
 * WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH carry passes, and header/footer
 * reserve or pagination-field convergence passes (each of which wraps the
 * execution's services in a fresh `createFieldAcquisitionServicesView` while
 * inheriting the same {@link ParagraphAcquisitionRuntimeCache}). Each pass
 * opens a new body layout session, whose per-session
 * `retainedTablesBySourceIndex` starts empty, so every table was acquired again
 * from scratch: column intrinsic widths, every cell paragraph, the table layout
 * and its snapshots.
 *
 * `acquireRetainedTable` is a deterministic function of its table source, the
 * inline extent and the acquisition state it reads. The memo key therefore
 * classifies EVERY {@link BodyAcquisitionState} field (the `Record` below is
 * exhaustive, so a new field fails type checking until it is classified):
 *
 * - `value`: location/section/style facts always included by value.
 * - `page-field`: page-number, total-page and date facts. Like
 *   `paragraphAcquisitionKey` (`paragraph-acquisition-key.ts`), a table whose cells contain
 *   only plain text (without note references), break and ptab runs — with no
 *   table positioning or cell paragraph frames — cannot read them, so its key
 *   omits them and reuses acquisitions even when reserve convergence shifts a
 *   table's page or updates `totalPages`.
 * - `note`: footnote/endnote numbering facts, omitted under the same
 *   no-note-reference / no-nested-environment rule.
 * - `services`: the execution's `LayoutServices` view. Underlying service
 *   identities and capabilities are always keyed; the view's own identity
 *   (which carries `FieldAcquisitionContext`) is keyed only when the table can
 *   read page fields or notes, so reserve-convergence `createFieldAcquisitionServicesView`
 *   wrappers share the memo for plain tables.
 * - `identity`: document-scoped objects shared by every pass of one execution
 *   (measurement context, settings). A different object misses.
 *   Section contexts are plain data rebuilt per page, so they key by value.
 * - `session`: values each session rebuilds identically from the same sealed
 *   source and options (closures, the session's own table record map).
 * - `replaced`: fields table acquisition never reads from the outer state
 *   (cell states replace `floats`, `floatParaSeq`, `y` and the page-start
 *   prescan set; `frozenAnchorFrames` is consulted only by body paragraphs).
 * - `anchor`: inputs used only to position retained anchors outside the
 *   cell's local frames. Acquisitions that depend on those inputs are excluded.
 *
 * Only acquisitions whose graph is reusable across pages are stored (the same
 * proof the within-session reuse relies on: no PAGE-field text or page-dependent
 * anchors or stories), and the markup-view author colour resolver bypasses the memo.
 * The memo is owned by {@link ParagraphAcquisitionRuntimeCache}, the scope of
 * the paragraph acquisition memo, so it spans every convergence view of one
 * pagination execution and starts fresh for every document layout or variant.
 * Retained cell layouts require a stable bidi provider for that pagination
 * execution. After changing the provider, start a new layout; local ordering
 * invalidation does not revise whole retained tables or within-pass records.
 */
type FieldClass =
  | 'value'
  | 'page-field'
  | 'note'
  | 'services'
  | 'identity'
  | 'session'
  | 'replaced'
  | 'anchor';

const BODY_ACQUISITION_STATE_FIELDS: Readonly<Record<keyof BodyAcquisitionState, FieldClass>> = {
  ctx: 'identity',
  verticalGlyphMeasurement: 'identity',
  acquisitionInputs: 'identity',
  contentX: 'value',
  contentW: 'value',
  y: 'replaced',
  pageH: 'value',
  pageIndex: 'page-field',
  totalPages: 'page-field',
  displayPageNumber: 'page-field',
  pageNumberFormat: 'page-field',
  marginLeft: 'value',
  marginRight: 'value',
  marginTop: 'value',
  marginBottom: 'value',
  pageWidth: 'value',
  layoutSettings: 'identity',
  sectionLayout: 'value',
  storyContext: 'identity',
  docEastAsian: 'value',
  fontFamilyClasses: 'identity',
  resolvedLocalFonts: 'identity',
  layoutServices: 'services',
  retainedTableAcquisition: 'session',
  acquireCompleteTextBoxStory: 'session',
  cellHostFlowPageTranslationPt: 'value',
  cellParagraphAnchorReferenceDeltaPt: 'value',
  textBoxStoryHostFrames: 'value',
  storyColumnFrame: 'anchor',
  anchorCellMinimumHeightPt: 'anchor',
  anchorCellSplitRow: 'anchor',
  anchorCellExactRow: 'anchor',
  retainedTablesBySourceIndex: 'session',
  uprightPhysicalTable: 'value',
  uprightBlockIndex: 'replaced',
  kinsoku: 'identity',
  defaultTabPt: 'value',
  currentDateMs: 'page-field',
  showTrackedChanges: 'value',
  revisionAuthorColor: 'session',
  noteNumbers: 'note',
  noteNumbering: 'note',
  noteReferenceNumber: 'note',
  containerShading: 'value',
  floats: 'replaced',
  floatParaSeq: 'replaced',
  pageAnchorPrescanned: 'replaced',
  frozenAnchorFrames: 'replaced',
  pinnedAnchorFrames: 'replaced',
  registeredDrawings: 'replaced',
  verticalCJK: 'value',
  verticalAllRotated: 'value',
  verticalPhys: 'value',
  anchorMargins: 'value',
};

const FIELD_NAMES = Object.freeze(
  Object.keys(BODY_ACQUISITION_STATE_FIELDS).sort(),
) as readonly (keyof BodyAcquisitionState)[];

/** Exhaustive key projection for every {@link LayoutServices} field: a new
 * field fails type checking until its key entry is added here. */
const LAYOUT_SERVICES_KEY: {
  readonly [K in keyof LayoutServices]-?: (
    value: LayoutServices[K],
    cache: ParagraphAcquisitionRuntimeCache,
  ) => unknown;
} = Object.freeze({
  text: (value, cache) => cache.objectIdentity(value),
  images: (value, cache) => cache.objectIdentity(value),
  math: (value, cache) => cache.objectIdentity(value),
  allowFootnoteContinuation: (value) => value === true,
  verticalGlyphFingerprint: (value, cache) => cache.fingerprintOrdinal(value ?? null),
});

const LAYOUT_SERVICES_FIELDS = Object.freeze(
  Object.keys(LAYOUT_SERVICES_KEY).sort(),
) as readonly (keyof LayoutServices)[];

interface TablePassKeyDependencies {
  readonly keysPageFields: boolean;
  readonly keysNotes: boolean;
}

const EMPTY_NOTE_NUMBERS: ReadonlyMap<string, number> = new Map();

/** Per-execution dependency cache; scoped to the same runtime cache as `memos`
 * so a caller mutating a table between executions never observes stale flags. */
const tableDependenciesByCache = new WeakMap<
  ParagraphAcquisitionRuntimeCache,
  WeakMap<TableLayoutSource, TablePassKeyDependencies>
>();

function computeTablePassKeyDependencies(table: TableLayoutSource): TablePassKeyDependencies {
  // Positioned tables (§17.4.57 tblpPr) can depend on page/column frames
  // outside cell-local flow.
  if (table.tblpPr != null) {
    return Object.freeze({ keysPageFields: true, keysNotes: true });
  }
  let hasField = false;
  let hasNoteRef = false;
  for (const row of table.rows) {
    for (const cell of row.cells) {
      // Rotated cells register `reacquire` closures over the acquiring pass's
      // outer state (`rotatedCellReacquisitions`), so keep them scoped to their
      // pass's `LayoutServices` view.
      if (cell.textDirection != null && cell.textDirection !== 'lrTb') {
        return Object.freeze({ keysPageFields: true, keysNotes: true });
      }
      for (const element of cell.content) {
        if (element.type === 'table') {
          const nested = computeTablePassKeyDependencies(element);
          if (nested.keysPageFields) hasField = true;
          if (nested.keysNotes) hasNoteRef = true;
          if (hasField && hasNoteRef) return Object.freeze({ keysPageFields: true, keysNotes: true });
          continue;
        }
        if (element.type !== 'paragraph' || element.framePr != null) {
          return Object.freeze({ keysPageFields: true, keysNotes: true });
        }
        // A reference field reads the texts that the pass's service view holds.
        if (hasReferenceField(element)) hasField = true;
        // Same conservative run boundary as paragraphAcquisitionKey (paragraph-acquisition-key.ts):
        // only plain text (without noteRef), break and ptab runs are guaranteed
        // not to read page fields, dates, note numbers or nested story/anchor state.
        for (const run of element.runs) {
          if (run.type === 'field') {
            hasField = true;
          } else if (run.type === 'text') {
            if (run.noteRef !== undefined) hasNoteRef = true;
          } else if (run.type !== 'break' && run.type !== 'ptab') {
            return Object.freeze({ keysPageFields: true, keysNotes: true });
          }
          if (hasField && hasNoteRef) return Object.freeze({ keysPageFields: true, keysNotes: true });
        }
      }
    }
  }
  return Object.freeze({ keysPageFields: hasField, keysNotes: hasNoteRef });
}

function tablePassKeyDependencies(
  cache: ParagraphAcquisitionRuntimeCache,
  table: TableLayoutSource,
): TablePassKeyDependencies {
  let byTable = tableDependenciesByCache.get(cache);
  if (!byTable) {
    byTable = new WeakMap();
    tableDependenciesByCache.set(cache, byTable);
  }
  const known = byTable.get(table);
  if (known) return known;
  const computed = computeTablePassKeyDependencies(table);
  byTable.set(table, computed);
  return computed;
}

function dependenciesForTables(
  cache: ParagraphAcquisitionRuntimeCache,
  tables: readonly TableLayoutSource[],
): TablePassKeyDependencies {
  let keysPageFields = false;
  let keysNotes = false;
  for (const table of tables) {
    const dep = tablePassKeyDependencies(cache, table);
    if (dep.keysPageFields) keysPageFields = true;
    if (dep.keysNotes) keysNotes = true;
    if (keysPageFields && keysNotes) break;
  }
  return { keysPageFields, keysNotes };
}

/** Retained acquisitions per table source, scoped to the execution's shared
 * pagination cache; each table keeps its two most recent keys. */
const memos = new WeakMap<
  ParagraphAcquisitionRuntimeCache,
  WeakMap<TableLayoutSource, Map<string, RetainedTableAcquisition>>
>();
const RETAINED_KEYS_PER_TABLE = 2;

/** The exact memo key for acquiring `sourceIndex` at `contentWidthPt` from
 * `state`, or undefined when the acquisition must not be memoized. Tables free
 * of fields, note references and nested objects omit page/field/note state and
 * the per-pass service view identity so reserve-convergence passes reuse them. */
export function retainedTablePassKey(
  state: BodyAcquisitionState,
  sourceIndex: number,
  contentWidthPt: number,
  tables: readonly TableLayoutSource[],
): string | undefined {
  const services = state.layoutServices;
  const cache = services ? paragraphAcquisitionCacheOf(services) : undefined;
  if (!services || !cache || state.revisionAuthorColor !== undefined) return undefined;
  const { keysPageFields, keysNotes } = dependenciesForTables(cache, tables);
  const parts: unknown[] = [sourceIndex, contentWidthPt, keysPageFields, keysNotes];
  for (const field of FIELD_NAMES) {
    const kind = BODY_ACQUISITION_STATE_FIELDS[field];
    if (kind === 'session' || kind === 'replaced' || kind === 'anchor') continue;
    if (kind === 'page-field') {
      parts.push(keysPageFields ? (state[field] ?? null) : null);
      continue;
    }
    if (kind === 'note') {
      if (!keysNotes) {
        parts.push(null);
      } else if (field === 'noteNumbers') {
        // Keys both the note-number map and `noteNumbering.formats` (which is
        // a Map and would otherwise serialize as `{}` under `noteNumbering`).
        parts.push(cache.noteNumberingKey(
          state.noteNumbers ?? EMPTY_NOTE_NUMBERS,
          state.noteNumbering?.formats,
        ));
      } else {
        parts.push(state[field] ?? null);
      }
      continue;
    }
    if (kind === 'services') {
      const serviceParts: unknown[] = LAYOUT_SERVICES_FIELDS.map((serviceField) => (
        (LAYOUT_SERVICES_KEY[serviceField] as (
          value: LayoutServices[typeof serviceField],
          runtimeCache: ParagraphAcquisitionRuntimeCache,
        ) => unknown)(services[serviceField], cache)
      ));
      serviceParts.push(keysPageFields || keysNotes ? cache.objectIdentity(services) : null);
      parts.push(serviceParts);
      continue;
    }
    const value = state[field];
    if (kind === 'identity') {
      parts.push(value === undefined || value === null
        ? null
        : cache.objectIdentity(value as object));
    } else {
      parts.push(value === undefined ? null : value);
    }
  }
  // Values are plain data (numbers, strings, booleans and small frames).
  return JSON.stringify(parts);
}

export function retainedTableFromPassMemo(
  services: LayoutServices,
  table: TableLayoutSource,
  key: string,
): RetainedTableAcquisition | undefined {
  const cache = paragraphAcquisitionCacheOf(services);
  if (!cache) return undefined;
  return memos.get(cache)?.get(table)?.get(key);
}

export function retainTableInPassMemo(
  services: LayoutServices,
  table: TableLayoutSource,
  key: string,
  acquisition: RetainedTableAcquisition,
): void {
  const cache = paragraphAcquisitionCacheOf(services);
  if (!cache) return;
  let byTable = memos.get(cache);
  if (!byTable) {
    byTable = new WeakMap();
    memos.set(cache, byTable);
  }
  let byKey = byTable.get(table);
  if (!byKey) {
    byKey = new Map();
    byTable.set(table, byKey);
  }
  byKey.delete(key);
  byKey.set(key, acquisition);
  while (byKey.size > RETAINED_KEYS_PER_TABLE) byKey.delete(byKey.keys().next().value!);
}
