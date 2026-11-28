import type { TablePaintedExtent } from './renderer';

/** Painted grids (EMU) of a slide's tables drawn taller than authored, by
 * element index. */
export type TableExtents = ReadonlyMap<number, TablePaintedExtent>;

/**
 * Table hit extents travel with the render result. A table whose rows grow
 * to their content (renderTable) paints below its authored frame; hit testing
 * adds the painted grid's strip below the frame, from the render the viewer
 * actually shows:
 *
 * - a completed paint attaches its extents to its result: the ImageBitmap
 *   renderSlideToBitmap returns, or the canvas renderSlide painted
 *   (`renderExtentsOf`). Whoever accepts the result keeps its extents: the
 *   Viewer and ScrollViewer store them with the slide or slot they commit
 *   (generation-checked, replaced and recycled with it);
 * - direct PptxPresentation hit tests use `RecentTableExtents`, committed
 *   only once a direct render resolved successfully (its bitmap handed off,
 *   its runs delivered);
 * - text collection never records; a slide not rendered (not on screen) is
 *   hit by its authored frames.
 */
const attached = new WeakMap<object, TableExtents>();

export function attachRenderExtents(result: object, extents: TableExtents): void {
  attached.set(result, extents);
}

export function renderExtentsOf(result: object | null | undefined): TableExtents | undefined {
  return result ? attached.get(result) : undefined;
}

/** The extents of the `limit` most recently rendered slides, for direct hit
 * tests. Every committed render counts toward recency, with or without an
 * extension; clear() (destroy) starts a new generation, so a render begun
 * before it commits nothing. */
export class RecentTableExtents {
  private readonly bySlide = new Map<number, TableExtents | null>();
  private current = 0;

  constructor(private readonly limit: number) {}

  /** Generation a render captures when it starts. */
  get generation(): number {
    return this.current;
  }

  commit(slideIndex: number, extents: TableExtents, generation: number): void {
    if (generation !== this.current) return;
    this.bySlide.delete(slideIndex);
    this.bySlide.set(slideIndex, extents.size === 0 ? null : extents);
    for (const oldest of this.bySlide.keys()) {
      if (this.bySlide.size <= this.limit) break;
      this.bySlide.delete(oldest);
    }
  }

  get(slideIndex: number): TableExtents | undefined {
    return this.bySlide.get(slideIndex) ?? undefined;
  }

  /** Slides with an extension currently kept. */
  get size(): number {
    let n = 0;
    for (const extents of this.bySlide.values()) if (extents) n++;
    return n;
  }

  clear(): void {
    this.current++;
    this.bySlide.clear();
  }
}
