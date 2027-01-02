import { projectBodyOccurrence } from './occurrence-projection.js';
import type { NoteLayout } from './types.js';
import type { BodyLayoutSession, NoteLayoutAcquisitionInput } from './body-layout-kernel.js';
import { holdsFootnoteCut, type ContinuationNoticeProvider, type FootnoteCursor, type FootnotePartition,
  type FootnotePartitionExtent, type partitionFootnote } from './footnote-fragmentation.js';

/** Whether the cut of one search over note capacities, a balanced page-wide
 * note area, keeps the continuation notice or drops it because it does not
 * fit. The first acquisition that cuts the note, at the search's full height,
 * decides; every smaller trial follows it. Deciding per trial would let a
 * smaller trial drop the notice and keep more of the note than the full
 * height did, and the search requires the kept source to grow with the
 * capacity (page-note-area.ts balancePageNoteArea). */
export type ContinuationNoticeChoice = { decision?: 'notice' | 'noticeless' };

/** Reuse a shaped note epoch only at its original width and where its lines
 * still break at the cut. Every different column width, and a section whose
 * grid breaks them elsewhere, starts the unpainted source suffix through canonical paragraph
 * acquisition; a line index must never stand in for a source cut. */
export function acquireNoteColumnPartition(
  session: Pick<BodyLayoutSession, 'layoutNotes'>,
  request: NoteLayoutAcquisitionInput,
  cursor: FootnoteCursor | null,
  capacityPt: number,
  partition: typeof partitionFootnote,
  notice?: ContinuationNoticeProvider,
  extent?: FootnotePartitionExtent,
  inspectAcquisition?: (note: NoteLayout) => void,
  /** `word-vertical-section-upright-block-table` (the note bands of vertical
   * sections, library policy): a part that fits the capacity but not with
   * the continuation notice after it is kept without the notice. `choice`
   * shares that decision across the trials of one search. Absent (every
   * other note band): the notice is part of every cut. */
  noticelessRetry?: Readonly<{ choice?: ContinuationNoticeChoice }>,
): FootnotePartition | null {
  if (!session.layoutNotes) throw new Error('Note continuation requires note acquisition');
  // A row/cell cursor owns a shaped epoch. Complete-block boundaries may
  // reflow the suffix; an in-row cut must keep its source geometry.
  // A note wrapped around the upright blocks of its page
  // (`wrapsUprightBlocks`) is laid out for the position it continues at, so
  // its suffix is laid out there as well; and a cut made in such a layout
  // (FootnoteCursor.uprightWrapped) holds for no other.
  let reflow = !cursor?.tableCursor && cursor?.sourceContinuation !== undefined
    && (cursor.inlineExtentPt !== request.container.bounds.widthPt || request.wrapsUprightBlocks === true
      || cursor.uprightWrapped === true);
  let sourceStart = reflow ? cursor!.sourceContinuation : cursor?.acquisitionStart;
  const acquire = () => session.layoutNotes!({ ...request,
    ...(sourceStart ? { sourceStart } : {}),
  })[0];
  let acquired = acquire();
  if (!cursor?.tableCursor && cursor?.sourceContinuation && acquired && !reflow
    && ((acquired.story.bandDependent && request.bandTranslationPt) || !holdsFootnoteCut(acquired, cursor))) {
    // The suffix is laid out on its own where the cut does not hold. And a
    // page-owned host must see the translation of the retained suffix,
    // excluding source lines discarded by a prior shaped-epoch line cursor.
    sourceStart = cursor.sourceContinuation;
    reflow = true;
    acquired = acquire();
  }
  if (acquired) inspectAcquisition?.(acquired);
  if (!acquired) return null;
  const from = reflow ? null : cursor;
  if (!noticelessRetry) {
    const result = extent !== 'overflow'
      ? partition(acquired, from, capacityPt, notice, extent)
      : partition(acquired, from, capacityPt, notice) ?? partition(acquired, from, capacityPt, notice, 'overflow');
    return result ? Object.freeze({ ...result, fragment: destinationOwnedNote(result.fragment),
      nextCursor: wrappedCut(result.nextCursor, request) }) : null;
  }
  const noticeChoice = noticelessRetry.choice;
  // The notice's room is taken from the capacity (not where the caller
  // reserved it, or keeps only the minimum).
  const noticeTakesRoom = notice !== undefined
    && (extent === undefined || extent === 'largest' || extent === 'overflow');
  const largest = extent === 'overflow' ? undefined : extent;
  const decided = noticeTakesRoom ? noticeChoice?.decision : undefined;
  const noticed = decided === 'noticeless' ? null : partition(acquired, from, capacityPt, notice, largest);
  // A part of the note fits the capacity, but none with the continuation
  // notice (ECMA-376 §17.18.33) after it. A note cut before it on the page
  // would have left it no room, so the page prints no notice, and a notice
  // that does not print takes no part in whether the note continues here:
  // the part is kept without it. A row of a table the note holds is such a
  // part under note overflow recovery. Every path that places a part of a
  // carried note comes through here: a page's opening, the page-start band
  // and each column of a page-wide note area.
  const kept = noticed ?? (noticeTakesRoom && decided !== 'notice'
    ? partition(acquired, from, capacityPt, undefined, largest) : null);
  // The first cut decides for the whole search (see ContinuationNoticeChoice).
  if (noticeTakesRoom && noticeChoice && decided === undefined && (noticed?.nextCursor || !noticed)) {
    noticeChoice.decision = noticed || !kept ? 'notice' : 'noticeless';
  }
  const result = kept
    // Last, the unit no note area holds, with its full ink.
    ?? (extent === 'overflow' ? partition(acquired, from, capacityPt, notice, 'overflow') : null);
  return result ? Object.freeze({ ...result, fragment: destinationOwnedNote(result.fragment),
    nextCursor: wrappedCut(result.nextCursor, request) }) : null;
}

/** A cut made in a note laid out around upright blocks is marked as such
 * (FootnoteCursor.uprightWrapped). */
function wrappedCut(cursor: FootnoteCursor | null, request: NoteLayoutAcquisitionInput): FootnoteCursor | null {
  return cursor && request.wrapsUprightBlocks === true && cursor.uprightWrapped !== true
    ? Object.freeze({ ...cursor, uprightWrapped: true as const }) : cursor;
}

/** Cache reuse shares source geometry, never a prior destination's ownership. */
export function destinationOwnedNote(note: NoteLayout): NoteLayout {
  const domain = `${note.flowDomainId}:${note.source.story}:${note.source.storyInstance}`;
  if (note.story.blocks.every(block => block.flowDomainId === domain)) return note;
  return Object.freeze({ ...note, story: Object.freeze({ ...note.story,
    blocks: Object.freeze(note.story.blocks.map((block, index) => {
      if (block.kind !== 'paragraph' && block.kind !== 'table') throw new Error('Unsupported retained note block');
      return projectBodyOccurrence(block, { occurrenceId: `${note.id}:block:${index}`,
        destination: { coordinateSpace: 'logical-page-points', flowDomainId: domain,
          translation: { xPt: 0, yPt: 0 } } });
    })),
  }) });
}
