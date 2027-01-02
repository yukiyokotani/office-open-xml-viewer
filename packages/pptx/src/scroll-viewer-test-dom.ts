import { pptxPartFailureLog } from './part-failures.js';
import type { PptxPlacedElement } from './place-lookup.js';
import type { TableExtents } from './table-hit-extents';
import { vi } from 'vitest';
import type { FakeEl } from '@silurus/ooxml-core/testing/scroll-viewer-dom';
import type { PptxPresentation, PresentSlideOptions, RenderSlideOptions, RenderSlideToBitmapOptions } from './presentation';
import type { PresentationHandle } from './presentation-handle';
import type { PptxTextRunInfo } from './renderer';
import type { PptxComment } from './types';
import type {
  PptxElementBounds,
  PptxElementContextOptions,
  PptxElementContext,
  PptxSlidePoint,
} from './element-selection';
import { PptxScrollViewer, type PptxScrollViewerOptions } from './scroll-viewer';
import { publishPptxLayout } from './presentation-layout-events';

export {
  installDom, makeContainer, makeEl, resizeViewer, type FakeEl,
} from '@silurus/ooxml-core/testing/scroll-viewer-dom';

/** Test-only adapter for mechanics cases that need a preloaded engine. Public
 * callers use `PptxScrollViewer.fromPresentation()` directly. */
export function makeBorrowedPptxScrollViewer(
  container: HTMLElement,
  options: PptxScrollViewerOptions & { presentation: PptxPresentation },
): PptxScrollViewer {
  const { presentation, ...viewerOptions } = options;
  return (PptxScrollViewer.fromPresentation as (
    target: HTMLElement,
    engine: PptxPresentation,
    opts: PptxScrollViewerOptions,
  ) => PptxScrollViewer)(container, presentation, viewerOptions);
}

export interface RenderCall {
  slide: number;
  /** The per-call `width` (px) the viewer passed — asserted by T3 to confirm
   *  each slide gets its OWN px width (uniform px width from the deck-wide scale,
   *  §7). pptx slides are uniform, so every value equals the same px width, but
   *  the per-call contract still passes a width per slide. */
  width?: number;
  /** The canvas element the viewer handed to `renderSlide` (main mode). The
   *  flicker-free double-buffer settle renders into a SPARE canvas, so this lets
   *  a test confirm the on-screen canvas was NOT the render target until swap. */
  canvas?: FakeEl;
  resolve: () => void;
  reject: (e: Error) => void;
}

export interface PresentationCall extends RenderCall {
  handle: PresentationHandle & { destroy: ReturnType<typeof vi.fn> };
  reportError?: (error: Error) => void;
}

/** A fake PptxPresentation covering exactly the surface PptxScrollViewer consumes.
 *  Slide size is UNIFORM (slideWidth/slideHeight in EMU), unlike docx's per-index
 *  pageSize. Deferred mode: renderSlide / renderSlideToBitmap return promises the
 *  test resolves via the recorded RenderCall, so coalescing / stale-drop is
 *  observable. */
export class FakePptxEngine {
  destroyed = false;
  /** #1974 — the engine's failure log, as a real presentation holds it. */
  get _partFailureLog() { return pptxPartFailureLog(this); }
  get partFailures() { return this._partFailureLog.list; }
  renderCalls: RenderCall[] = [];
  bitmapCalls: RenderCall[] = [];
  presentationCalls: PresentationCall[] = [];
  createdBitmaps: Array<{ width: number; height: number; close: ReturnType<typeof vi.fn> }> = [];
  /** Runs fed to the `onTextRun` callback of `renderSlide` (main) /
   *  `renderSlideToBitmap` (worker) and returned by `collectSlideRuns`, so a test
   *  can drive the viewer's per-slot text overlay (buildPptxTextLayer) and find
   *  scan without a real render. Empty/undefined ⇒ no runs emitted. IX6 — the
   *  worker path now ships runs back beside the bitmap, so the stub mirrors that
   *  by replaying `feedTextRuns` to `renderSlideToBitmap`'s `onTextRun` too. */
  feedTextRuns?: PptxTextRunInfo[];
  commentsBySlide: readonly (readonly Readonly<PptxComment>[])[] = [];
  /** Test-authored hidden flags, exposed only once the slide is available. */
  hiddenSlides = new Set<number>();
  elementContext: PptxElementContext | null = null;
  elementContextCalls: Array<{
    slideIndex: number;
    point: PptxSlidePoint;
    options: PptxElementContextOptions;
  }> = [];
  elementBoundsCalls: Array<{ slideIndex: number; elementIds: readonly string[] }> = [];
  private _availableSlideCount: number;
  private _layoutComplete = true;
  private _layoutFailure: unknown = undefined;
  private _layoutDeferred: Promise<void> | null = null;
  private _resolveLayout: (() => void) | null = null;
  constructor(
    private _slideCount: number,
    public readonly slideWidth: number, // EMU, deck-wide (uniform)
    public readonly slideHeight: number, // EMU, deck-wide (uniform)
    private _mode: 'main' | 'worker' = 'main',
    private deferred = false,
  ) {
    this._availableSlideCount = _slideCount;
  }
  get slideCount(): number {
    return this._slideCount;
  }
  get availableSlideCount(): number {
    return this._availableSlideCount;
  }
  get layoutComplete(): boolean {
    return this._layoutComplete;
  }
  waitUntilLayoutComplete(): Promise<void> {
    return (this._layoutDeferred ?? Promise.resolve()).then(() => {
      if (this._layoutFailure !== undefined) throw this._layoutFailure;
    });
  }
  /** Test-only progressive publication seam. */
  setLayoutProgress(availableSlides: number, complete = false, error?: unknown): void {
    this._resolveLayout?.();
    this._availableSlideCount = availableSlides;
    this._layoutComplete = complete;
    this._layoutFailure = error;
    this._resolveLayout = null;
    if (error !== undefined) {
      this._layoutDeferred = Promise.resolve();
    } else if (!complete) {
      this._layoutDeferred = new Promise<void>((resolve) => { this._resolveLayout = resolve; });
    }
    publishPptxLayout(this, {
      availableSlides,
      slideCount: this._slideCount,
      exact: complete && error === undefined,
      complete,
      ...(error === undefined ? {} : { error }),
    });
  }
  /** Mirrors the real `PptxPresentation.mode` fact (presentation.ts) — the exact
   *  fact the viewer constructor reads to decide the render path (main ⇒
   *  renderSlide, worker ⇒ renderSlideToBitmap). Design §11: no probing / no
   *  silent mis-pathing. */
  get mode(): 'main' | 'worker' {
    return this._mode;
  }
  getComments(slideIndex: number): readonly Readonly<PptxComment>[] {
    return this.commentsBySlide[slideIndex] ?? [];
  }
  isHidden(slideIndex: number): boolean {
    return slideIndex < this._availableSlideCount && this.hiddenSlides.has(slideIndex);
  }
  renderSlide(_canvas: unknown, slide: number, opts?: RenderSlideOptions): Promise<void> {
    if (slide >= this._availableSlideCount && !this._layoutComplete) {
      return this.waitUntilSlideAvailable(slide).then(() => this.renderSlide(_canvas, slide, opts));
    }
    const canvas = _canvas as FakeEl | undefined;
    // Mirror the real renderer's backing-store sizing so tests can exercise the
    // dpr≠1 path: the real PptxPresentation.renderSlide sets `canvas.width =
    // round(cssWidth × dpr)` (and height to keep the slide aspect). A retina (dpr 2)
    // render leaves canvas.width at 2× the CSS box — the overlay must NOT copy it.
    // This ALSO mirrors the real renderer's SYNCHRONOUS device-buffer clear (the
    // whole reason main-mode settle must double-buffer): setting canvas.width up
    // front blanks the backing store, so a settle rendering into the ON-SCREEN
    // canvas would flash white. The flicker-free path renders into a spare, so this
    // recorded resize must land on the spare (test d).
    if (this._mode === 'main' && canvas && opts?.width && opts.width > 0) {
      const dpr = opts.dpr ?? 1;
      canvas.width = Math.round(opts.width * dpr);
      canvas.height = this.slideWidth > 0 ? Math.round((canvas.width * this.slideHeight) / this.slideWidth) : 0;
    }
    if (this._mode === 'worker') {
      // Record the attempt BEFORE throwing so a test can assert the viewer never
      // routes a worker-mode engine through renderSlide (and detect wrong-path
      // routing). The real PptxPresentation.renderSlide THROWS synchronously in
      // worker mode — mirror that exactly (do NOT return Promise.reject), reusing
      // the real error text (presentation.ts).
      this.renderCalls.push({ slide, resolve: () => {}, reject: () => {} });
      throw new Error(
        "renderSlide(canvas) is unavailable in mode: 'worker'; use renderSlideToBitmap() and paint it via an ImageBitmapRenderingContext",
      );
    }
    // Emit any fed runs to the viewer's internal onTextRun so it can build the
    // per-slot overlay (mirrors the real renderer emitting run geometry).
    for (const r of this.feedTextRuns ?? []) opts?.onTextRun?.(r);
    return new Promise<void>((resolve, reject) => {
      const call: RenderCall = { slide, width: opts?.width, canvas, resolve: () => resolve(), reject };
      this.renderCalls.push(call);
      if (!this.deferred) resolve();
    });
  }
  renderSlideToBitmap(slide: number, opts?: RenderSlideToBitmapOptions): Promise<ImageBitmap> {
    if (slide >= this._availableSlideCount && !this._layoutComplete) {
      return this.waitUntilSlideAvailable(slide).then(() => this.renderSlideToBitmap(slide, opts));
    }
    const w = opts?.width ?? 960;
    const h = this.slideWidth > 0 ? Math.round((w * this.slideHeight) / this.slideWidth) : 0;
    const bmp = { width: w, height: h, close: vi.fn() };
    this.createdBitmaps.push(bmp);
    // IX6 — replay fed runs to the caller's collector, mirroring the real proxy
    // which invokes `onTextRun` with the runs the worker shipped beside the
    // bitmap. Lets a worker-mode test drive the selection overlay from the stub.
    for (const r of this.feedTextRuns ?? []) opts?.onTextRun?.(r);
    return new Promise<ImageBitmap>((resolve, reject) => {
      const call: RenderCall = {
        slide,
        width: opts?.width,
        resolve: () => resolve(bmp as unknown as ImageBitmap),
        reject,
      };
      this.bitmapCalls.push(call);
      if (!this.deferred) resolve(bmp as unknown as ImageBitmap);
    });
  }
  presentSlide(_canvas: unknown, slide: number, opts?: PresentSlideOptions): Promise<PresentationHandle> {
    if (slide >= this._availableSlideCount && !this._layoutComplete) {
      return this.waitUntilSlideAvailable(slide).then(() => this.presentSlide(_canvas, slide, opts));
    }
    const canvas = _canvas as FakeEl | undefined;
    if (canvas && opts?.width && opts.width > 0) {
      const dpr = opts.dpr ?? 1;
      canvas.width = Math.round(opts.width * dpr);
      canvas.height = this.slideWidth > 0
        ? Math.round((canvas.width * this.slideHeight) / this.slideWidth)
        : 0;
    }
    for (const r of this.feedTextRuns ?? []) opts?.onTextRun?.(r);
    const handle = {
      play: vi.fn(),
      pause: vi.fn(),
      destroy: vi.fn(),
    };
    return new Promise<PresentationHandle>((resolve, reject) => {
      const call: PresentationCall = {
        slide,
        width: opts?.width,
        canvas,
        handle,
        reportError: opts?.onError,
        resolve: () => resolve(handle),
        reject,
      };
      this.presentationCalls.push(call);
      if (!this.deferred) resolve(handle);
    });
  }
  /** IX6 — mode-agnostic run collection for the find scan (mirrors the real
   *  `PptxPresentation.collectSlideRuns`). Returns the fed runs regardless of mode. */
  collectSlideRuns(_slide: number, _width?: number): Promise<PptxTextRunInfo[]> {
    return Promise.resolve([...(this.feedTextRuns ?? [])]);
  }
  /** The slide ids of the preflight facts, where a test gives the slides any. */
  slideIds?: readonly number[];
  get _preflight(): { slides: { slideId: number }[] } | undefined {
    return this.slideIds && { slides: this.slideIds.map((slideId) => ({ slideId })) };
  }
  /** One element for each `shapeId` of the fed runs and of `emptyShapes`. */
  emptyShapes: readonly string[] = [];
  _findPlacedElements(_slide: number, shapeIds: readonly string[]): Promise<PptxPlacedElement[]> {
    const own = new Map((this.feedTextRuns ?? []).map((run) => [run.shapeId ?? '', run.elementIndex ?? -1]));
    for (const id of this.emptyShapes) own.set(id, 100);
    return Promise.resolve([...own].filter(([shapeId]) => shapeIds.includes(shapeId))
      .map(([shapeId, elementIndex]) => ({ shapeId, elementIndex })));
  }
  private async waitUntilSlideAvailable(slide: number): Promise<void> {
    while (slide >= this._availableSlideCount && !this._layoutComplete) {
      await this._layoutDeferred;
    }
    if (this._layoutFailure !== undefined) throw this._layoutFailure;
  }
  /** The viewers' render path (viewerRenders): the public methods here; a
   *  render hands `onExtents` the extents `tableExtentsFor` gives. */
  _renderSlide(
    canvas: unknown, slide: number, opts: RenderSlideOptions,
    onExtents?: (extents: TableExtents) => void,
  ): Promise<void> {
    const render = this.renderSlide(canvas, slide, opts);
    const extents = this.tableExtentsFor?.(slide);
    return extents && onExtents ? render.then(() => onExtents(extents)) : render;
  }
  _renderSlideToBitmap(
    slide: number, opts: RenderSlideToBitmapOptions,
    onExtents?: (bitmap: ImageBitmap, extents: TableExtents) => void,
  ): Promise<ImageBitmap> {
    const render = this.renderSlideToBitmap(slide, opts);
    const extents = this.tableExtentsFor?.(slide);
    return extents && onExtents ? render.then((bitmap) => { onExtents(bitmap, extents); return bitmap; }) : render;
  }
  _presentSlide(canvas: unknown, slide: number, opts: PresentSlideOptions, _publish: boolean): Promise<PresentationHandle> {
    return this.presentSlide(canvas, slide, opts);
  }
  /** Table extents a render of `slide` attaches to its result (bitmap or
   *  canvas), as the real presentation does (table-hit-extents.ts). */
  tableExtentsFor?: (slide: number) => TableExtents | undefined;
  /** The extents each viewer hit test passed (elementContextAtRender). */
  readonly elementContextExtents: (TableExtents | undefined)[] = [];
  /** The viewers' hit-test path: records the extents, then answers like
   *  getElementContextAt (which tests may replace). */
  _elementContextAt(
    slideIndex: number,
    point: PptxSlidePoint,
    options: PptxElementContextOptions,
    tableExtents: TableExtents | undefined,
  ): Promise<PptxElementContext | null> {
    this.elementContextExtents.push(tableExtents);
    return this.getElementContextAt(slideIndex, point, options);
  }
  getElementContextAt(
    slideIndex: number,
    point: PptxSlidePoint,
    options: PptxElementContextOptions = {},
  ): Promise<PptxElementContext | null> {
    this.elementContextCalls.push({ slideIndex, point, options });
    return Promise.resolve(this.elementContext ? {
      ...structuredClone(this.elementContext),
      slideIndex,
      point: { ...point },
    } : null);
  }
  getElementBoundsByIds(
    slideIndex: number,
    elementIds: readonly string[],
  ): Promise<readonly PptxElementBounds[]> {
    this.elementBoundsCalls.push({ slideIndex, elementIds: [...elementIds] });
    return Promise.resolve([]);
  }
  /** The per-call `width` (px) recorded for every renderSlide call, in call order.
   *  T3 asserts each mounted slide received its OWN px width. */
  renderSlideWidths(): number[] {
    return this.renderCalls.map((c) => c.width ?? NaN);
  }
  destroy(): void {
    this.destroyed = true;
  }
  /** IX-nav: a `ref → slide index` table the test seeds so the viewer's internal
   *  hyperlink dispatch resolves against a known map. A relative-jump ref (e.g.
   *  `#next`) can be encoded as a function of `current` via `resolveFn`. Records
   *  every call so a test can assert the current index passed for a relative jump. */
  internalTargets = new Map<string, number>();
  resolveFn?: (ref: string, current: number) => number | undefined;
  resolveCalls: Array<{ ref: string; current: number }> = [];
  resolveInternalTarget(ref: string, currentIndex = 0): number | undefined {
    this.resolveCalls.push({ ref, current: currentIndex });
    if (this.resolveFn) return this.resolveFn(ref, currentIndex);
    return this.internalTargets.get(ref);
  }
  asPres(): PptxPresentation {
    return this as unknown as PptxPresentation;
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
    contentAt: (y: number) => { const p = state._navigation.contentAtViewportY(y); return { slide: p.unit, frac: p.frac }; },
    viewportYOf: (unit: number, frac: number) => state._navigation.viewportYOf(unit, frac),
  };
}
