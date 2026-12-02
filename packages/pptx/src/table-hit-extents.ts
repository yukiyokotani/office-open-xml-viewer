import type { TablePaintedExtent } from './renderer';

/** Painted grids (EMU) of a slide's tables whose grid extends below their
 * authored frame, by element index. */
export type TableExtents = ReadonlyMap<number, TablePaintedExtent>;

/**
 * Table hit extents. A table's painted grid (renderTable) can extend below
 * its authored frame: rows grown to their content, or authored row heights
 * summing to more than the frame. Hit testing adds the grid's strip below
 * the frame, from the render the caller shows:
 *
 * - a viewer render (viewerRenders) attaches its completed paint's extents
 *   to its result: the ImageBitmap or the canvas (`renderExtentsOf`). The
 *   Viewer and ScrollViewer keep them with the slide or slot they commit
 *   (generation-checked, replaced and recycled with it);
 * - a direct public render attaches nothing: its extents go only to the
 *   presentation instance's bounded `RecentTableExtents`, committed once the
 *   render resolved successfully (its bitmap handed off, its runs delivered,
 *   a presentSlide's handle created);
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
