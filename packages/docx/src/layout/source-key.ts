import type { SourceRef } from './types.js';
import type { BodyTableContinuationCursor } from './body-layout-kernel.js';
import type { TableFragmentCursor } from './table-pagination.js';
import { stableFingerprint } from './fingerprint.js';

export function sourceKey(source: SourceRef): string {
  return `${source.story}:${encodeURIComponent(source.storyInstance)}:${source.path.join('.')}`;
}

/** The source that {@link sourceKey} names. */
export function sourceOfKey(key: string): SourceRef {
  const [story, storyInstance, path] = key.split(':') as [SourceRef['story'], string, string];
  return { story, storyInstance: decodeURIComponent(storyInstance), path: path.split('.').map(Number) };
}

export function bodyOccurrenceKey(
  source: SourceRef,
  flowDomainId: string,
  fragmentStartKey: string,
): string {
  if (flowDomainId.length === 0 || fragmentStartKey.length === 0) {
    throw new RangeError('Body occurrence identity requires a flow domain and fragment start');
  }
  return [
    'body-occurrence',
    encodeURIComponent(sourceKey(source)),
    encodeURIComponent(flowDomainId),
    encodeURIComponent(fragmentStartKey),
  ].join('/');
}

function tableCursorKey(cursor: TableFragmentCursor): readonly unknown[] {
  return [
    cursor.rowIndex,
    cursor.rowFragmentIndex,
    cursor.cells.map((cell) => [
      cell.blockIndex,
      cell.paragraphLineStart,
      cell.nestedFragmentIndex,
      cell.nestedCursor === null ? null : tableCursorKey(cell.nestedCursor),
    ]),
  ];
}

/** Fragment-start component of a body table occurrence key. The paginator
 * binds accepted occurrences with it; owner-run measurement derives the same
 * key to keep its own occurrence out of the registry it resolves against. */
export function tableFragmentStartKey(cursor: BodyTableContinuationCursor | undefined): string {
  if (cursor === undefined) return 'root';
  if (cursor.kind === 'table') return `table:${JSON.stringify(tableCursorKey(cursor.cursor))}`;
  const tableCursor = cursor.cursor.tableCursor;
  return `adjacent-table:${cursor.cursor.tableIndex}:${cursor.cursor.sourceRowIndex}:${JSON.stringify(
    tableCursor === undefined ? null : tableCursorKey(tableCursor),
  )}`;
}

/** Acquisition identity shared by the page prescan and the accepted root table. */
export function bodyRootFloatingTablePlacementKey(
  source: SourceRef,
  pageIndex: number,
  rowIndex: number,
  rowFragmentIndex: number,
): string {
  return `table:${source.path.join('.')}:root:${pageIndex}:${rowIndex}:${rowFragmentIndex}`;
}

/** Identity of an upright block table of a vertical section
 * (`word-vertical-section-upright-block-table`). */
export function uprightBlockTableKey(source: SourceRef): string {
  return `upright-table:${sourceKey(source)}`;
}

export function imageResourceKey(source: SourceRef, partPath: string): string {
  return `image:${sourceKey(source)}:${encodeURIComponent(partPath)}`;
}

/** A picture and its backing image brush may reference the same part while
 * carrying different crops/effects, so they own distinct retained resources. */
export function vmlPictureResourceKey(source: SourceRef, partPath: string): string {
  return `vml-picture:${sourceKey(source)}:${encodeURIComponent(partPath)}`;
}

export function mathResourceKey(source: SourceRef, localName: string): string {
  return `math:${sourceKey(source)}:${encodeURIComponent(localName)}`;
}

export function chartResourceKey(source: SourceRef): string {
  return stableFingerprint('chart-resource', source);
}

export function anchorOccurrenceKey(source: SourceRef, parserLocalId: string): string {
  return `anchor:${sourceKey(source)}:${encodeURIComponent(parserLocalId)}`;
}

/** The top-level index of the story block that owns an anchor occurrence key
 * of `story` (the inverse of the key above for a block of that story), or
 * null for a key of another story or shape. */
export function anchorOccurrenceBlockIndex(occurrenceId: string, story: SourceRef): number | null {
  const prefix = `anchor:${story.story}:${encodeURIComponent(story.storyInstance)}:`;
  if (!occurrenceId.startsWith(prefix)) return null;
  const index = Number.parseInt(occurrenceId.slice(prefix.length), 10);
  return Number.isInteger(index) ? index : null;
}

/** Separate ownership permits the same part to have different fill/pen effects. */
export function vmlStrokeResourceKey(source: SourceRef, partPath: string): string {
  return `${imageResourceKey(source, partPath)}:vml-stroke`;
}

/** Each border owns an independent brush even when source parts are shared. */
export function vmlEdgeResourceKey(source: SourceRef, edge = ''): string {
  return `vml-edge:${sourceKey(source)}:${edge}`;
}
