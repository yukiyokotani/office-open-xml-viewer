import type { TablePaintedExtent } from './renderer';

/**
 * Painted table extensions for hit testing. A table whose rows grow to their
 * content (renderTable) paints below its authored frame; hit testing adds
 * the painted grid's strip below the frame. Only the latest successful
 * display render of a slide counts:
 *
 * - a render records into its own snapshot and commits it, replacing the
 *   slide's previous one, only once its paint completed (not superseded or
 *   failed) and, in the render worker, its bitmap was handed off; a hit
 *   during the render keeps the previous snapshot;
 * - clear() (destroy, a new parse) starts a new generation: a render begun
 *   before it commits nothing;
 * - text collection and other non-display paints never record;
 * - a slide not rendered (not on screen) is hit tested by its authored frame;
 * - every committed render counts toward recency, with or without an
 *   extension, and extensions are kept only for the `limit` most recently
 *   rendered slides.
 */
export class TableHitExtents {
  /** Recently rendered slides, oldest first; null for no extension. */
  private readonly bySlide = new Map<number, ReadonlyMap<number, TablePaintedExtent> | null>();
  private generation = 0;

  constructor(private readonly limit: number) {}

  /** Recorder for one display render of `slideIndex`. */
  begin(slideIndex: number): {
    record: (elementIndex: number, extent: TablePaintedExtent) => void;
    commit: () => void;
  } {
    const snapshot = new Map<number, TablePaintedExtent>();
    const generation = this.generation;
    return {
      record: (elementIndex, extent) => { snapshot.set(elementIndex, extent); },
      commit: () => {
        if (generation !== this.generation) return;
        this.bySlide.delete(slideIndex);
        this.bySlide.set(slideIndex, snapshot.size === 0 ? null : snapshot);
        for (const oldest of this.bySlide.keys()) {
          if (this.bySlide.size <= this.limit) break;
          this.bySlide.delete(oldest);
        }
      },
    };
  }

  /** The painted grids of the slide's extended tables, by element index. */
  get(slideIndex: number): ReadonlyMap<number, TablePaintedExtent> | undefined {
    return this.bySlide.get(slideIndex) ?? undefined;
  }

  /** Slides with an extension currently kept. */
  get size(): number {
    let n = 0;
    for (const extents of this.bySlide.values()) if (extents) n++;
    return n;
  }

  clear(): void {
    this.generation++;
    this.bySlide.clear();
  }
}
