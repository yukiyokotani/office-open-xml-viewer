import { docxPartFailureLog } from './part-failures.js';
import { vi } from 'vitest';
import type { FakeEl } from '@silurus/ooxml-core/testing/scroll-viewer-dom';
import type { DocxDocument } from './document';
import type { DocxTextRunInfo } from './renderer';
import type { CommentAnchorRange } from './comments';
import type { RenderPageOptions } from './types';
import type { WireRenderPageOptions } from './worker-protocol';
import type { DocxElementContext, DocxPagePoint } from './selection-context';
import type { DocComment } from './types';
import type { DocxElementContextOptions } from './element-context';
import { DocxScrollViewer, type DocxScrollViewerOptions } from './scroll-viewer';
import {
  attachDocumentLayoutRuntime,
  documentLayoutRuntimeOf,
} from './layout/runtime-state.js';
import { normalizeLayoutOptions } from './layout/options.js';
import {
  docxLayoutViewRequester,
  publishDocxLayoutView,
} from './document-layout-view.js';

export {
  installDom, makeContainer, makeEl, resizeViewer, type FakeEl,
} from '@silurus/ooxml-core/testing/scroll-viewer-dom';

/** Test-only adapter for mechanics cases that need a preloaded engine. Public
 * callers use `DocxScrollViewer.fromDocument()` directly. */
export function makeBorrowedDocxScrollViewer(
  container: HTMLElement,
  options: DocxScrollViewerOptions & { document: DocxDocument },
): DocxScrollViewer {
  const { document, ...viewerOptions } = options;
  return (DocxScrollViewer.fromDocument as (
    target: HTMLElement,
    engine: DocxDocument,
    opts: DocxScrollViewerOptions,
  ) => DocxScrollViewer)(container, document, viewerOptions);
}

export interface RenderCall {
  page: number;
  /** The per-call `width` (px) the viewer passed — asserted by T3 to confirm
   *  each page gets its OWN px width (uniform px-per-pt scale, §7). */
  width?: number;
  currentDate?: Date | number;
  /** §17.13.5 — the tracked-change view flag the viewer passed (absent =
   *  final view), so the option tests can pin the render-path threading. */
  showTrackedChanges?: boolean;
  /** #1974 — the `errorPlaceholder` option the viewer forwarded. */
  errorPlaceholder?: unknown;
  hasTextRunCallback?: boolean;
  /** The canvas element the viewer handed to `renderPage` (main mode). The
   *  flicker-free double-buffer settle renders into a SPARE canvas, so this lets
   *  a test confirm the on-screen canvas was NOT the render target until swap. */
  canvas?: FakeEl;
  resolve: () => void;
  reject: (e: Error) => void;
}

/** A fake DocxDocument covering exactly the surface DocxScrollViewer consumes.
 *  Deferred mode: renderPage / renderPageToBitmap return promises the test
 *  resolves via the recorded RenderCall, so coalescing / stale-drop is
 *  observable. */
export class FakeDocxEngine {
  destroyed = false;
  /** #1974 — the engine's failure log, as a real document holds it. */
  get _partFailureLog() { return docxPartFailureLog(this); }
  get partFailures() { return this._partFailureLog.list; }
  /** The layout view selected by load()/setLayoutView(). Borrowing viewers must
   *  inherit this instead of silently falling back to their option defaults. */
  get layoutView(): Readonly<{
    showTrackedChanges: boolean;
    currentDate: number;
  }> {
    const runtime = documentLayoutRuntimeOf(this);
    return {
      showTrackedChanges: runtime.activeLayoutOptions?.showTrackedChanges === true,
      currentDate: runtime.activeLayoutOptions?.currentDateMs ?? runtime.defaultCurrentDateMs,
    };
  }
  set layoutView(view: Readonly<{ showTrackedChanges: boolean; currentDate: number }>) {
    const runtime = documentLayoutRuntimeOf(this);
    runtime.activeLayoutOptions = normalizeLayoutOptions(
      view.currentDate,
      runtime.defaultCurrentDateMs,
      view.showTrackedChanges,
    );
  }
  renderCalls: RenderCall[] = [];
  bitmapCalls: RenderCall[] = [];
  createdBitmaps: Array<{ width: number; height: number; close: ReturnType<typeof vi.fn> }> = [];
  elementContext: DocxElementContext | null = null;
  elementContextCalls: Array<{
    pageIndex: number;
    point: DocxPagePoint;
    options: DocxElementContextOptions;
  }> = [];
  /** Runs fed to the `onTextRun` callback of `renderPage` (main) /
   *  `renderPageToBitmap` (worker) and returned by `collectPageRuns`, so a test
   *  can drive the viewer's per-slot text overlay (buildDocxTextLayer) and find
   *  scan without a real render. Empty/undefined ⇒ no runs emitted. IX6 — the
   *  worker path now ships runs back beside the bitmap, so the stub mirrors that
   *  by replaying `feedTextRuns` to `renderPageToBitmap`'s `onTextRun` too. */
  feedTextRuns?: DocxTextRunInfo[];
  comments: DocComment[] = [];
  commentAnchors: CommentAnchorRange[] = [];
  private _layoutComplete = true;
  private _layoutCompletion: Promise<void> = Promise.resolve();
  private _resolveLayoutCompletion: (() => void) | null = null;
  private _layoutFailure: unknown = undefined;
  constructor(
    private _pageCount: number,
    // Uniform-page convention: a single-element `_sizes` array means EVERY page
    // is that size (pageSize clamps the index). T2 variable-height tests pass a
    // full per-page array instead.
    private _sizes: Array<{ widthPt: number; heightPt: number }>,
    private _mode: 'main' | 'worker' = 'main',
    private deferred = false,
  ) {
    attachDocumentLayoutRuntime(this, 0);
  }
  /** Grow (or shrink) the document, as progressive layout does when the
   *  authoritative layout replaces the provisional prefix. */
  setPageCount(pageCount: number): void {
    this._pageCount = pageCount;
  }
  setLayoutComplete(layoutComplete: boolean): void {
    if (!layoutComplete && this._layoutComplete) {
      this._layoutCompletion = new Promise<void>((resolve) => {
        this._resolveLayoutCompletion = resolve;
      });
    }
    this._layoutComplete = layoutComplete;
    this._layoutFailure = undefined;
    if (layoutComplete) {
      this._resolveLayoutCompletion?.();
      this._resolveLayoutCompletion = null;
    }
  }
  setLayoutFailure(error: unknown): void {
    this._layoutComplete = false;
    this._layoutFailure = error;
    this._resolveLayoutCompletion?.();
    this._resolveLayoutCompletion = null;
    this._layoutCompletion = Promise.resolve();
  }
  /** Recorded {@link setLayoutView} calls — the viewer must move the document's
   *  active layout variant when its tracked-changes view toggles, BEFORE it
   *  reads any geometry from the new variant. */
  layoutViews: Array<{ showTrackedChanges?: boolean; currentDate?: Date | number }> = [];

  setLayoutView(view: { showTrackedChanges?: boolean; currentDate?: Date | number }): void {
    this.layoutViews.push({
      showTrackedChanges: view.showTrackedChanges,
      currentDate: view.currentDate,
    });
    const requester = (view as typeof view & {
      [docxLayoutViewRequester]?: object;
    })[docxLayoutViewRequester];
    const next = {
      showTrackedChanges: view.showTrackedChanges === true,
      currentDate: typeof view.currentDate === 'number'
        ? view.currentDate
        : view.currentDate?.getTime() ?? this.layoutView.currentDate,
    };
    if (
      this.layoutView.showTrackedChanges === next.showTrackedChanges
      && this.layoutView.currentDate === next.currentDate
    ) return;
    this.layoutView = next;
    publishDocxLayoutView(this.asDoc(), requester);
  }

  get pageCount(): number {
    return this._pageCount;
  }
  get layoutComplete(): boolean {
    return this._layoutComplete;
  }
  waitUntilLayoutComplete(): Promise<void> {
    return this._layoutCompletion.then(() => {
      if (this._layoutFailure !== undefined) throw this._layoutFailure;
    });
  }
  /** Mirrors the real `DocxDocument.mode` fact (document.ts) — the exact fact the
   *  viewer constructor reads to decide the render path (main ⇒ renderPage,
   *  worker ⇒ renderPageToBitmap). Design §11: no probing / no silent mis-pathing. */
  get mode(): 'main' | 'worker' {
    return this._mode;
  }
  pageSize(i: number): { widthPt: number; heightPt: number } {
    const clamped = Math.max(0, Math.min(i, this._sizes.length - 1));
    const s = this._sizes[clamped] ?? { widthPt: 0, heightPt: 0 };
    return { widthPt: s.widthPt, heightPt: s.heightPt };
  }
  commentAnchorRanges(): readonly CommentAnchorRange[] {
    return this.commentAnchors;
  }
  renderPage(_canvas: unknown, page: number, opts?: RenderPageOptions): Promise<void> {
    if (this._mode === 'worker') {
      // Record the attempt BEFORE throwing so a test can assert the viewer never
      // routes a worker-mode engine through renderPage (and detect wrong-path
      // routing). The real DocxDocument.renderPage is a non-async method that
      // THROWS synchronously in worker mode — mirror that exactly (do NOT return
      // Promise.reject), reusing the real error text (document.ts).
      this.renderCalls.push({ page, resolve: () => {}, reject: () => {} });
      throw new Error(
        "renderPage(canvas) is unavailable in mode: 'worker'; use renderPageToBitmap() and paint it via an ImageBitmapRenderingContext",
      );
    }
    // Mirror the real renderer's SYNCHRONOUS device-buffer clear: the real
    // renderDocumentToCanvas sets `canvas.width = round(cssWidth × dpr)` (which
    // clears the backing store to blank) up front, BEFORE its first await, then
    // paints after. The flicker-free settle path relies on this happening on a
    // SPARE off-screen canvas (never the on-screen one), so recording it lets the
    // double-buffer test assert the clear landed on the spare (test d).
    const canvas = _canvas as FakeEl | undefined;
    if (canvas && opts?.width && opts.width > 0) {
      const dpr = opts.dpr ?? 1;
      const size = this.pageSize(page);
      const scale = size.widthPt > 0 ? opts.width / size.widthPt : 0;
      canvas.width = Math.round(opts.width * dpr);
      canvas.height = Math.round(size.heightPt * scale * dpr);
    }
    // Emit any fed runs to the viewer's internal onTextRun so it can build the
    // per-slot overlay (mirrors the real renderer emitting run geometry).
    for (const r of this.feedTextRuns ?? []) opts?.onTextRun?.(r);
    return new Promise<void>((resolve, reject) => {
      const call: RenderCall = {
        page,
        width: opts?.width,
        currentDate: opts?.currentDate,
        showTrackedChanges: opts?.showTrackedChanges,
        errorPlaceholder: opts?.errorPlaceholder,
        hasTextRunCallback: typeof opts?.onTextRun === 'function',
        canvas,
        resolve: () => resolve(),
        reject,
      };
      this.renderCalls.push(call);
      if (!this.deferred) resolve();
    });
  }
  renderPageToBitmap(
    page: number,
    opts?: WireRenderPageOptions & { onTextRun?: (r: DocxTextRunInfo) => void },
  ): Promise<ImageBitmap> {
    const size = this.pageSize(page);
    const bmp = { width: Math.round(size.widthPt), height: Math.round(size.heightPt), close: vi.fn() };
    this.createdBitmaps.push(bmp);
    // IX6 — replay fed runs to the caller's collector, mirroring the real proxy
    // which invokes `onTextRun` with the runs the worker shipped beside the
    // bitmap. Lets a worker-mode test drive the selection overlay from the stub.
    for (const r of this.feedTextRuns ?? []) opts?.onTextRun?.(r);
    return new Promise<ImageBitmap>((resolve, reject) => {
      const call: RenderCall = {
        page,
        width: opts?.width,
        currentDate: opts?.currentDate,
        showTrackedChanges: opts?.showTrackedChanges,
        hasTextRunCallback: typeof opts?.onTextRun === 'function',
        resolve: () => resolve(bmp as unknown as ImageBitmap),
        reject,
      };
      this.bitmapCalls.push(call);
      if (!this.deferred) resolve(bmp as unknown as ImageBitmap);
    });
  }
  /** IX6 — mode-agnostic run collection for the find scan (mirrors the real
   *  `DocxDocument.collectPageRuns`). Returns the fed runs regardless of mode. */
  collectPageRuns(_page: number, _opts?: WireRenderPageOptions): Promise<DocxTextRunInfo[]> {
    return Promise.resolve([...(this.feedTextRuns ?? [])]);
  }
  getElementContextAt(
    pageIndex: number,
    point: DocxPagePoint,
    options: DocxElementContextOptions = {},
  ): Promise<DocxElementContext | null> {
    this.elementContextCalls.push({ pageIndex, point, options });
    return Promise.resolve(this.elementContext ? structuredClone(this.elementContext) : null);
  }
  /** The per-call `width` (px) recorded for every renderPage call, in call order.
   *  T3 asserts each mounted page received its OWN px width. */
  renderPageWidths(): number[] {
    return this.renderCalls.map((c) => c.width ?? NaN);
  }
  destroy(): void {
    this.destroyed = true;
  }
  /** IX-nav: a `bookmarkName → page index` table the test seeds so the viewer's
   *  internal `<w:anchor>` hyperlink dispatch resolves against a known map.
   *  Records every lookup so a test can assert which anchor was queried. */
  bookmarkPages = new Map<string, number>();
  bookmarkCalls: string[] = [];
  getBookmarkPage(name: string): number | undefined {
    this.bookmarkCalls.push(name);
    return this.bookmarkPages.get(name);
  }
  asDoc(): DocxDocument {
    return this as unknown as DocxDocument;
  }
}

/** Inspect internal controller contracts without adding methods to shipped viewers. */
export function viewerState(viewer: unknown) {
  const state = viewer as {
    _slots: Map<number, { mediaInteractive?: boolean }>;
    _baseScale(): number;
    _renderEpoch: number;
    _navigation: { contentAtViewportY(y: number): { unit: number; frac: number }; viewportYOf(unit: number, frac: number): number };
  };
  return {
    mounted: () => [...state._slots.keys()],
    interactive: () => [...state._slots].filter(([, slot]) => slot.mediaInteractive).map(([index]) => index),
    baseScale: () => state._baseScale(),
    epoch: () => state._renderEpoch,
    contentAt: (y: number) => { const p = state._navigation.contentAtViewportY(y); return { page: p.unit, frac: p.frac }; },
    viewportYOf: (unit: number, frac: number) => state._navigation.viewportYOf(unit, frac),
  };
}
