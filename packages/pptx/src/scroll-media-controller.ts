import { StaticCanvasRenderDispatcher } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import type { VisibleWindow } from '@silurus/ooxml-core/internal/virtual-scroll';
import type { HyperlinkTarget } from '@silurus/ooxml-core';
import { viewerRenders, type PptxPresentation } from './presentation';
import type { PresentationHandle } from './presentation-handle';
import type { PptxTextRunInfo } from './renderer';
import { buildPptxTextLayer } from './text-layer';
import { renderExtentsOf, type TableExtents } from './table-hit-extents';
import type { DimOptions } from './types';

export interface MediaSlot {
  canvas: HTMLCanvasElement;
  wrapper: HTMLDivElement;
  textLayer: HTMLDivElement | null;
  dispatcher: StaticCanvasRenderDispatcher;
  renderedSlide: number;
  renderedScale: number;
  mediaInteractive: boolean;
  presentationGeneration: number;
  presentationHandle: PresentationHandle | null;
  /** Table extents of the render the slot shows (table-hit-extents.ts). */
  tableExtents: { slide: number; extents: TableExtents | undefined } | undefined;
}

interface MediaHooks<Slot extends MediaSlot> {
  presentation(): PptxPresentation | null;
  slots(): ReadonlyMap<number, Slot>;
  epoch(): number;
  scale(): number;
  dpr(): number;
  width(): number;
  height(): number;
  imageResources(): NonNullable<Parameters<PptxPresentation['presentSlide']>[2]>['imageResources'];
  errorPlaceholder?(): NonNullable<Parameters<PptxPresentation['presentSlide']>[2]>['errorPlaceholder'];
  textSelection(): boolean;
  findActive(): boolean;
  mediaEnabled(): boolean;
  renderStatic(slide: number, slot: Slot): void;
  mediaRange(): VisibleWindow;
  rangeContains(range: VisibleWindow, slide: number): boolean;
  /** Hidden-slide `'dim'` overlay for `slide`, if any. */
  dim?(slide: number): DimOptions | undefined;
  shadow(): string | false;
  hyperlinkHandler(): ((target: HyperlinkTarget) => void) | undefined;
  refreshFindRuns(slide: number, runs: PptxTextRunInfo[], width: number): void;
  redrawHighlights(slide: number, slot: Slot): void;
  commitComments(slide: number, slot: Slot): void;
  clearTextPreview(layer: HTMLDivElement): void;
  reportError(error: unknown): void;
}

/** PPTX-only interactive video presentation lifecycle, separate from the
 * shared static slot renderers. Handles belong to the canvas they painted. */
export class PptxScrollMediaController<Slot extends MediaSlot> {
  /** Tracks initial in-place renders, which have no static base to fall back
   * on. A recycled slot or a spare-canvas commit gets a new dispatcher. */
  private readonly initialTargets = new WeakMap<Slot, StaticCanvasRenderDispatcher>();

  constructor(private readonly hooks: MediaHooks<Slot>) {}

  renderInteractive(i: number, slot: Slot, width: number, dpr: number,
    scale: number, epoch: number, reportErrors = true): Promise<void> {
    const presentation = this.hooks.presentation();
    if (!presentation) return Promise.resolve();
    const generation = ++slot.presentationGeneration;
    if (slot.renderedScale < 0) this.initialTargets.set(slot, slot.dispatcher);
    slot.presentationHandle?.destroy();
    slot.presentationHandle = null;
    let accepted = false;
    const isCurrent = () => this.isCurrent(i, slot, generation, epoch);
    const runs: PptxTextRunInfo[] = [];
    const wantOverlay = this.hooks.textSelection() && !!slot.textLayer;
    const wantRuns = wantOverlay || this.hooks.findActive();
    return viewerRenders.presentSlide(presentation, slot.canvas, i, {
      width, dpr, imageResources: this.hooks.imageResources(),
      ...this.errorPlaceholderOption(),
      ...this.dimOption(i),
      onTextRun: wantRuns ? (run) => runs.push(run) : undefined,
      onError: (error) => {
        if (generation === slot.presentationGeneration) this.hooks.reportError(error);
      },
    }, () => accepted || isCurrent()).then((handle) => {
      if (!isCurrent()) {
        handle.destroy();
        return;
      }
      // An accepted handle stays live on its canvas during a spare-canvas
      // render. The slot destroys it when the replacement commits or it leaves.
      accepted = true;
      slot.presentationHandle = handle;
      slot.renderedScale = scale;
      slot.tableExtents = { slide: i, extents: renderExtentsOf(slot.canvas) };
      if (wantOverlay && slot.textLayer) {
        buildPptxTextLayer(slot.textLayer, runs, Math.round(width),
          Math.round(this.hooks.height()), this.hooks.hyperlinkHandler(), i);
      }
      if (wantRuns) this.hooks.refreshFindRuns(i, runs, width);
      this.hooks.commitComments(i, slot);
      this.hooks.redrawHighlights(i, slot);
    }).catch((error: unknown) => {
      if (generation !== slot.presentationGeneration) return;
      if (reportErrors) this.hooks.reportError(error);
      else throw error;
    });
  }

  sync(range = this.hooks.mediaRange()): void {
    if (!this.hooks.mediaEnabled()) return;
    for (const [i, slot] of this.hooks.slots()) {
      const interactive = this.hooks.rangeContains(range, i);
      if (interactive === slot.mediaInteractive) continue;
      if (interactive) {
        slot.mediaInteractive = true;
        this.settleInteractive(i, slot, this.hooks.width(), this.hooks.dpr(),
          this.hooks.scale(), this.hooks.epoch());
      } else {
        slot.mediaInteractive = false;
        slot.presentationGeneration++;
        slot.presentationHandle?.destroy();
        slot.presentationHandle = null;
        if (slot.renderedScale < 0 && this.initialTargets.get(slot) === slot.dispatcher) {
          this.initialTargets.delete(slot);
          this.hooks.renderStatic(i, slot);
        }
      }
    }
  }

  settleInteractive(i: number, slot: Slot, width: number, dpr: number,
    scale: number, epoch: number): void {
    const presentation = this.hooks.presentation();
    if (!presentation) return;
    const generation = ++slot.presentationGeneration;
    const spare = document.createElement('canvas');
    spare.style.cssText = 'display:block;background:#fff;';
    const shadow = this.hooks.shadow();
    if (shadow !== false) spare.style.boxShadow = shadow;
    let accepted = false;
    const isCurrent = () => this.isCurrent(i, slot, generation, epoch);
    const runs: PptxTextRunInfo[] = [];
    const wantOverlay = this.hooks.textSelection() && !!slot.textLayer;
    const wantRuns = wantOverlay || this.hooks.findActive();
    void viewerRenders.presentSlide(presentation, spare, i, {
      width, dpr,
      ...this.errorPlaceholderOption(),
      ...this.dimOption(i),
      onTextRun: wantRuns ? (run) => runs.push(run) : undefined,
      onError: (error) => {
        if (generation === slot.presentationGeneration) this.hooks.reportError(error);
      },
    }, () => accepted || isCurrent()).then((handle) => {
      if (!isCurrent()) {
        handle.destroy();
        return;
      }
      const oldCanvas = slot.canvas;
      const oldHandle = slot.presentationHandle;
      slot.dispatcher.destroy();
      slot.wrapper.insertBefore(spare, oldCanvas);
      oldCanvas.remove();
      slot.canvas = spare;
      slot.dispatcher = new StaticCanvasRenderDispatcher(spare, false);
      accepted = true;
      slot.presentationHandle = handle;
      slot.renderedScale = scale;
      slot.tableExtents = { slide: i, extents: renderExtentsOf(spare) };
      oldHandle?.destroy();
      if (slot.textLayer) {
        this.hooks.clearTextPreview(slot.textLayer);
        if (wantOverlay) {
          buildPptxTextLayer(slot.textLayer, runs, Math.round(width),
            Math.round(this.hooks.height()), this.hooks.hyperlinkHandler(), i);
        }
      }
      if (wantRuns) this.hooks.refreshFindRuns(i, runs, width);
      this.hooks.commitComments(i, slot);
      this.hooks.redrawHighlights(i, slot);
    }).catch((error: unknown) => {
      if (generation === slot.presentationGeneration) this.hooks.reportError(error);
    });
  }

  private isCurrent(i: number, slot: Slot, generation: number, epoch: number): boolean {
    return generation === slot.presentationGeneration && slot.mediaInteractive &&
      epoch === this.hooks.epoch() && this.hooks.slots().get(i) === slot &&
      slot.renderedSlide === i;
  }

  private dimOption(slide: number): { dim?: DimOptions } {
    const dim = this.hooks.dim?.(slide);
    return dim ? { dim } : {};
  }

  private errorPlaceholderOption() {
    const errorPlaceholder = this.hooks.errorPlaceholder?.();
    return errorPlaceholder === undefined ? {} : { errorPlaceholder };
  }

  destroy(): void {
    for (const slot of this.hooks.slots().values()) {
      slot.presentationGeneration++;
      slot.presentationHandle?.destroy();
      slot.presentationHandle = null;
      slot.mediaInteractive = false;
    }
  }
}
