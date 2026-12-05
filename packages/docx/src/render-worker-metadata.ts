import { buildBookmarkPageMap } from './bookmark-nav.js';
import { buildDocxOutline, type DocxOutlineEntry } from './outline.js';
import { collectLayoutSourceCommentRangesIfPresent, type CommentAnchorPlacement } from './comments.js';
import { isProvisionalLayout } from './review-projection.js';
import { textRunsForPage } from './text-run-projection.js';
import { layoutOptionsForRender, normalizeLayoutOptions } from './layout/options.js';
import { layoutSourceStoreOf } from './layout/runtime-state.js';
import {
  reviewProjectionIndexForDocument,
} from './layout/text-index.js';
import { collectLayoutSourceRevisionRangesIfPresent } from './revisions.js';
import type { RetainedRenderWorkerDocumentLayout } from './render-worker-layout.js';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import type { DeepReadonly, DocumentLayout } from './layout/types.js';
import type { DocumentLayoutMeta, DocumentMeta, RenderWorkerRequest } from './worker-protocol.js';

export type RenderWorkerReviewIndexInput = Pick<DocumentMeta, 'comments' | 'revisions'>;

/** The single worker-side projection from an immutable selected layout to the
 * synchronous geometry and indexes exposed by the host. Initial parse and
 * runtime view switching both delegate here. */
export function projectRenderWorkerLayoutMeta(
  layout: DeepReadonly<DocumentLayout>,
  source: LayoutSourceStore,
  review: RenderWorkerReviewIndexInput,
  options: Readonly<{ provisional?: boolean }> = {},
): DocumentLayoutMeta {
  const hasComments = review.comments.length > 0;
  const hasRevisions = review.revisions.length > 0;
  const reviewIndex = hasComments || hasRevisions
    ? reviewProjectionIndexForDocument(layout)
    : undefined;
  // A published prefix is projected as one by every route that reads it
  // (its publication, a view selection, a runs request), not only by the
  // route that says so: the mark belongs to the layout.
  const provisional = options.provisional === true || isProvisionalLayout(layout);
  const reviewProjection = reviewIndex
    ? {
        ...(provisional ? { completedSourceKeys: reviewIndex.completedSourceKeys } : {}),
        // Each comment's card owner is decided once against this layout.
        cardOwners: {
          sourcePages: reviewIndex.sourcePages,
          runsForPage: (pageIndex: number) => textRunsForPage(layout as DocumentLayout, pageIndex, { scale: 1 }),
        },
        splitRuns: reviewIndex.splitRuns,
        textRunIndex: reviewIndex.textRunIndex,
        // A placement is kept beside its range, so it is sent beside the
        // ranges: the collector fills this as it returns them.
        commentAnchorPlacements: [] as (CommentAnchorPlacement | null)[],
      }
    : undefined;
  return {
    diagnostics: layout.diagnostics,
    pageCount: layout.pages.length,
    pageSizes: layout.pages.map((page) => ({
      widthPt: page.geometry.widthPt,
      heightPt: page.geometry.heightPt,
    })),
    bookmarkPages: [...buildBookmarkPageMap(layout)],
    commentAnchorRanges: hasComments
      ? collectLayoutSourceCommentRangesIfPresent(
          review.comments,
          source,
          reviewIndex!.renderedRunIndex,
          reviewProjection,
        )
      : [],
    // Evaluated after the ranges above. Always present: a view switch
    // replaces the previous view's placements.
    commentAnchorPlacements: reviewProjection?.commentAnchorPlacements ?? [],
    revisionAnchorRanges: hasRevisions
      ? collectLayoutSourceRevisionRangesIfPresent(
          review.revisions,
          source,
          reviewIndex!.renderedRunIndex,
          reviewProjection,
        )
      : [],
  };
}

/** Select a runtime worker variant through the canonical store, then project
 * it through the same metadata authority used by initial parse. */
export function renderWorkerLayoutMeta(
  doc: RetainedRenderWorkerDocumentLayout,
  review: RenderWorkerReviewIndexInput,
  currentDateMs: number,
  showTrackedChanges: boolean,
): DocumentLayoutMeta {
  const source = layoutSourceStoreOf(doc.layoutServices);
  if (!source) throw new Error('Document layout source is not initialized');
  const layout = doc.layoutVariants.layoutFor(normalizeLayoutOptions(
    currentDateMs,
    doc.defaultCurrentDateMs,
    showTrackedChanges,
  ));
  return projectRenderWorkerLayoutMeta(layout, source, review);
}

/** Answer an `outline` request from the worker-retained layout source and the
 * requested variant. Same variant selection as `collectRuns`: under progressive
 * layout this reads the primed prefix, so headings past it carry no page yet. */
export function renderWorkerOutline(
  doc: RetainedRenderWorkerDocumentLayout,
  opts: Extract<RenderWorkerRequest, { type: 'outline' }>['opts'],
): DocxOutlineEntry[] {
  const source = layoutSourceStoreOf(doc.layoutServices);
  if (!source) throw new Error('Document layout source is not initialized');
  const layout = doc.layoutVariants.layoutFor(layoutOptionsForRender({
    ...opts,
    defaultCurrentDateMs: doc.defaultCurrentDateMs,
  }));
  return buildDocxOutline(source, layout);
}

const COMMENT_ANCHORS_BY_LAYOUT = new WeakMap<object, Pick<
  DocumentLayoutMeta, 'commentAnchorRanges' | 'commentAnchorPlacements'
>>();

/** The comment anchors of one retained worker variant, placed against it,
 * without selecting it: the host binds them to the runs it collects from
 * that layout. A layout that is a published prefix is projected as one, as
 * its publication was. Kept with the layout. */
export function renderWorkerCommentAnchors(
  doc: RetainedRenderWorkerDocumentLayout,
  review: RenderWorkerReviewIndexInput,
  currentDate: Date | number | undefined,
  showTrackedChanges: boolean,
): Pick<DocumentLayoutMeta, 'commentAnchorRanges' | 'commentAnchorPlacements'> {
  const source = layoutSourceStoreOf(doc.layoutServices);
  if (!source) throw new Error('Document layout source is not initialized');
  const layout = doc.layoutVariants.layoutFor(normalizeLayoutOptions(
    currentDate,
    doc.defaultCurrentDateMs,
    showTrackedChanges,
  ));
  let anchors = COMMENT_ANCHORS_BY_LAYOUT.get(layout);
  if (!anchors) {
    const meta = projectRenderWorkerLayoutMeta(layout, source, { comments: review.comments, revisions: [] });
    anchors = {
      commentAnchorRanges: meta.commentAnchorRanges,
      commentAnchorPlacements: meta.commentAnchorPlacements,
    };
    COMMENT_ANCHORS_BY_LAYOUT.set(layout, anchors);
  }
  return anchors;
}
