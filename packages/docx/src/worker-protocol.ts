import type { LayoutDiagnostic } from './layout/types.js';
import type { LocatedPlace } from '@silurus/ooxml-core/internal/find-controller';
import type { DocComment, DocNote, DocRevision, DocxOutlineEntry, DocxPlace, RenderPageOptions, WorkerResponse } from './types';
import type { CommentAnchorPlacement, CommentAnchorRange } from './comments';
import type { RevisionAnchorRange } from './revisions';
import type { DocxTextRunInfo } from './renderer';
import type {
  NormalizedOoxmlResourcePolicy,
  PullSessionCommand,
  PullSessionIdentity,
  PullSessionResponse,
  WorkerRendererDescriptors,
} from '@silurus/ooxml-core/worker';
import type { OoxmlResourceUsageSnapshot } from '@silurus/ooxml-core';
import type { DocxElementContextOptions } from './element-context';
import type { DocxElementContext, DocxPagePoint } from './selection-context';

/** Lightweight summary returned by the render worker's `parse` — everything
 *  the main-thread proxy needs for its synchronous getters. The full model
 *  stays in the worker. */
export interface DocumentMeta {
  diagnostics?: readonly LayoutDiagnostic[];
  resourceDiagnostics?: readonly LayoutDiagnostic[];
  pageCount: number;
  revisions: DocRevision[];
  comments: DocComment[];
  footnotes: DocNote[];
  endnotes: DocNote[];
  docId?: string;
  /** ECMA-376 §17.6.13 / §17.6.11 — per-page page size (pt), one entry per page,
   *  index-aligned with `pageCount`. Built worker-side from canonical page geometry
   *  so the main thread can lay out (e.g. a scroll viewer's spacer)
   *  without the full model. Genuinely per-page for a mixed-geometry document. */
  pageSizes: { widthPt: number; heightPt: number }[];
  /** ECMA-376 §17.13.6.2 — `bookmarkName → 0-based page index` for internal
   *  hyperlink anchors (`<w:hyperlink w:anchor>`, §17.16.23). Built worker-side
   *  from the paginated pages (the same source `pageSizes` uses) so an internal
   *  link can resolve its destination page in worker mode without the full model.
   *  Serialized as `[name, pageIndex]` entries (a `Map` can't cross the wire). */
  bookmarkPages: [string, number][];
  /** ECMA-376 §17.13.4 comment-anchor ranges resolved from every retained
   *  story. Built worker-side with the same source identities used by rendered
   *  text runs, so consumers can join anchors to geometry without the full
   *  model. Absent for metadata produced by an older worker build. */
  commentAnchorRanges?: CommentAnchorRange[];
  /** Where the worker's layout places each of `commentAnchorRanges`,
   *  index-aligned (comments.ts CommentAnchorPlacement); absent when none is
   *  placed. The host joins the two when it first reads the ranges. */
  commentAnchorPlacements?: (CommentAnchorPlacement | null)[];
  /** ECMA-376 §17.13.5 revision ranges joined to retained source identities.
   * Deletions carry a deterministic final-state geometry fallback. */
  revisionAnchorRanges?: RevisionAnchorRange[];
  /** Set when the main part failed to parse (#1974). The message is clamped in
   *  the worker; the full string stays in the worker's paint model. */
  partFailure?: { readonly message: string };
}

/** Geometry and layout-derived indexes for one retained worker variant.
 * Model-derived review/note data is invariant across variants and remains on
 * the host, so a runtime view switch transfers only the fields that pagination
 * can change. */
export type DocumentLayoutMeta = Pick<
  DocumentMeta,
  | 'diagnostics'
  | 'pageCount'
  | 'pageSizes'
  | 'bookmarkPages'
  | 'commentAnchorRanges'
  | 'commentAnchorPlacements'
  | 'revisionAnchorRanges'
>;

/**
 * Provisional layout geometry published by the render worker while it is still
 * paginating under `progressiveLayout`.
 *
 * Layout-derived indexes describe exactly the published prefix. They come from
 * the same projector as authoritative metadata, so opening pages have the same
 * bookmark, comment and tracked-change capabilities in main and worker modes.
 */
export interface DocumentLayoutPartial {
  diagnostics?: readonly LayoutDiagnostic[];
  /** Pages published so far — NOT the document's total. */
  pageCount: number;
  /** Per-page size (pt) for the published pages, index-aligned with `pageCount`. */
  pageSizes: { widthPt: number; heightPt: number }[];
  /** Bookmark anchors resolvable within the published prefix. Cheap: the map is
   *  built from the prefix pages this publication just laid out. Anchors beyond
   *  the prefix are simply absent until layout completes. */
  bookmarkPages: [string, number][];
  /** Comment anchors resolvable within the published prefix. */
  commentAnchorRanges?: CommentAnchorRange[];
  /** The placements of `commentAnchorRanges` in the published prefix. */
  commentAnchorPlacements?: (CommentAnchorPlacement | null)[];
  /** Revision anchors resolvable within the published prefix. */
  revisionAnchorRanges?: RevisionAnchorRange[];
  /** Whether these pages are known to match the final layout. Always false
   *  today because later convergence can still replace a checkpoint. */
  exact: boolean;
  /** Leading pages identical to the previous publication's. */
  unchangedPages?: number;
  /** Model-derived review data, sent with the FIRST publication only.
   *
   *  It comes from the parsed model rather than the layout, so it costs nothing
   *  to produce — but re-cloning it on every publication would be real wire
   *  bandwidth on a heavily reviewed document. The host seeds its metadata from
   *  this and keeps it across later publications. */
  review?: Pick<DocumentMeta, 'revisions' | 'comments' | 'footnotes' | 'endnotes' | 'docId' | 'resourceDiagnostics'>;
}

/** Serializable subset of RenderPageOptions (callbacks cannot cross the wire).
 * `errorPlaceholder` is resolved on the main thread and sent only as text. */
export type WireRenderPageOptions = Omit<RenderPageOptions, 'onTextRun' | 'errorPlaceholder'> & {
  errorPlaceholderText?: import('@silurus/ooxml-core/internal/part-failures').WireErrorPlaceholder;
};

// The base `parse` arm from types.ts is intentionally NOT reused: the render
// worker's `parse` carries the font-source descriptors, and two `parse`
// arms in one union would defeat `type`-based narrowing at use sites. The
// `init` arm is copied verbatim from `WorkerRequest`.
export type RenderWorkerRequest =
  | { type: 'init'; wasmUrl: string }
  | { type: 'servedFaceLinesMeasured'; forId: number; measurements: import('./served-face-lines.js').ServedFaceLineMeasurement[] }
  | { type: 'nativeRouteLinesMeasured'; forId: number; lines: (import('./native-route-line-metrics.js').DocxNativeRouteLine | null)[] }
  // `currentDateMs` / `showTrackedChanges` select the layout VARIANT the worker
  // paginates and reports metadata for. They are acquisition inputs, not paint
  // flags: hiding deletions changes line breaking, and DATE/TIME field text
  // changes measured widths, so each combination is a genuinely different
  // pagination with its own page count. Omitted means the document's default
  // view. `showTrackedChanges` is tri-state: it is sent only when the caller
  // chose a view, so the worker can otherwise apply the model source's view
  // default before its first pagination.
  | {
      type: 'parse';
      id: number;
      data: ArrayBuffer;
      resourcePolicy: NormalizedOoxmlResourcePolicy;
      /** Application-selected model source (LoadOptions.legacyDoc or odt). */
      source?: import('@silurus/ooxml-core').ModelSourceModuleDescriptor;
      sourceTransfer?: readonly Transferable[];
      sourceOwnerUrl?: string;
      /** Validated `LoadOptions.fonts` descriptors (plain, structured-clone
       * safe data; `fontFiles` bytes are copied, never transferred). The worker
       * re-validates them and runs the same font-source session as main mode
       * against its own FontFaceSet. Never the deprecated `useGoogleFonts`. */
      fonts?: readonly import('@silurus/ooxml-core/internal/font-sources').FontSourceDescriptor[];
      allowFootnoteContinuation?: boolean;
      cjkFallback?: import('@silurus/ooxml-core').CjkLang;
      /** Regional format snapshotted by the loader. */
      regionalFormat: string;
      defaultCurrentDateMs: number;
      currentDateMs?: number;
      showTrackedChanges?: boolean;
      renderers?: WorkerRendererDescriptors;
      progressiveLayout?: boolean;
    }
  | { type: 'selectLayoutView'; id: number; currentDateMs: number; showTrackedChanges: boolean }
  | {
      type: 'renderPage';
      id: number;
      pageIndex: number;
      opts: WireRenderPageOptions;
      /** Contextless caller-realm surface, transferred so worker text uses the
       *  caller's inherited canvas language. Absent: the worker creates one. */
      canvas?: OffscreenCanvas;
    }
  // IX6 — collect a page's text-run geometry WITHOUT transferring a bitmap. The
  // find controller scans every page for its runs; a bitmap per page would be
  // wasted work + transfer for pages the user never looks at.
  // `commentAnchors` asks, with the runs, for the comment anchors of the
  // layout they are read from, placed against it: one answer from one
  // retained layout, so the two cannot come from different publications.
  | { type: 'collectRuns'; id: number; pageIndex: number; opts: WireRenderPageOptions; commentAnchors?: true }
  | { type: 'collectElements'; id: number; pageIndex: number; opts: DocxElementContextOptions }
  | {
      type: 'hitTestElement';
      id: number;
      pageIndex: number;
      point: DocxPagePoint;
      opts: DocxElementContextOptions;
    }
  | { type: 'extractImage'; id: number; path: string }
  | { type: 'resourceUsage'; id: number }
  | { type: 'toMarkdown'; id: number }
  // The body heading outline, with pages read from the layout of the given view.
  | { type: 'outline'; id: number; currentDateMs: number; showTrackedChanges: boolean }
  // Places of marks, in the first `pageCount` pages of the layout of the view.
  | {
      type: 'locatePlaces'; id: number; currentDateMs: number; showTrackedChanges: boolean;
      places: readonly DocxPlace[]; pageCount: number; complete: boolean;
    };

export type RenderWorkerWireRequest =
  | RenderWorkerRequest
  | PullSessionCommand<number>;

export type RenderWorkerResponse =
  | { type: 'measureServedFaceLines'; forId: number; requests: import('./served-face-lines.js').ServedFaceLineRequest[] }
  | { type: 'measureNativeRouteLines'; forId: number; requests: import('./native-route-line-metrics.js').DocxNativeRouteRequest[] }
  | Exclude<WorkerResponse, { type: 'documentSessionOpened' }>
  | PullSessionResponse<ArrayBuffer, number>
  | {
      type: 'parsedMeta';
      id: number;
      meta: DocumentMeta;
      usage?: OoxmlResourceUsageSnapshot;
      /** Leading pages of this authoritative layout identical to the last
       *  progressive publication's (`DocumentLayoutPartial.unchangedPages`). */
      unchangedPages?: number;
      /** The tracked-change view the worker paginated (the effective view). */
      showTrackedChanges?: boolean;
    }
  | { type: 'layoutViewSelected'; id: number; meta: DocumentLayoutMeta }
  // OffscreenCanvas cannot select/probe the OpenType `vert` feature of faces
  // the library did not register (vertical-render-capability.ts). A render
  // worker that parses vertical East-Asian content opens a bounded model stream
  // so the proxy can continue through main-thread rendering instead of silently
  // painting horizontal glyph forms or receiving one monolithic JSON value.
  // The same continuation serves a worker realm that cannot register the
  // native-route sentinels (native-route-line-metrics.ts).
  | ({
      type: 'mainThreadVerticalFallback';
      id: number;
      /** Omitted for DOM vertical glyph selection. */
      reason?: 'nativeRouteSentinels';
      usage?: OoxmlResourceUsageSnapshot;
      /** The model source's own view preferences, validated in the worker. */
      viewDefaults?: { showTrackedChanges?: boolean };
    } & PullSessionIdentity<number>)
  // The worker projects structured-clone-safe run geometry from the same
  // retained layout variant it paints and ships it beside the bitmap.
  | { type: 'pageRendered'; id: number; bitmap: ImageBitmap; runs: DocxTextRunInfo[]; diagnostics?: readonly LayoutDiagnostic[] }
  | {
      type: 'runsCollected';
      id: number;
      runs: DocxTextRunInfo[];
      /** With `commentAnchors`: the anchors of the runs' layout. */
      commentAnchorRanges?: CommentAnchorRange[];
      commentAnchorPlacements?: (CommentAnchorPlacement | null)[];
    }
  | { type: 'elementsCollected'; id: number; contexts: DocxElementContext[] }
  // Progressive layout in worker mode: the worker publishes its provisional
  // prefixes as they are primed, then answers the original `parse` with the
  // authoritative `parsedMeta`. Keyed by `forId` rather than `id` ON PURPOSE —
  // `WorkerBridge` resolves a pending request on the FIRST response whose
  // `correlate()` returns its id, so an `id`-keyed partial would settle the
  // parse early and the authoritative metadata would arrive with nowhere to go.
  // An uncorrelated message is routed to the bridge's `onUnsolicited` hook
  // instead, which is exactly the push channel this needs.
  | { type: 'layoutPartial'; forId: number; partial: DocumentLayoutPartial; showTrackedChanges?: boolean }
  // Throttled liveness + progress heartbeat during a progressive parse. Also
  // load-bearing for safety: a document that never publishes a preview (one
  // short enough that previewing is pointless, or whose preview attempt threw)
  // would otherwise be silent between `parse` and `parsedMeta`, and the host
  // has given up its request timeout for the duration of a background layout.
  // This is what tells it the worker is alive rather than wedged.
  | { type: 'layoutProgress'; forId: number; committedPages: number }
  | { type: 'elementHit'; id: number; context: DocxElementContext | null }
  | { type: 'outlineCollected'; id: number; outline: readonly DocxOutlineEntry[] }
  | { type: 'placesLocated'; id: number; located: readonly LocatedPlace[] };
