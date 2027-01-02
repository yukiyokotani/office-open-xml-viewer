/** The two phases of a slide element with images: resolve first, then paint without yielding. */

// ===== Element renderers =====

/**
 * One slide-paint step whose asynchronous inputs (decoded images, posters) are
 * already resolved, so `paint` issues its canvas calls synchronously.
 *
 * Why the slide is painted in one task: Chrome records Canvas2D calls and
 * rasterizes the pending recording when it flushes the canvas, which happens
 * at the end of any task that drew to a displayed canvas (for example when a
 * frame is produced while the renderer awaits a decode). Rasterization of an
 * antialiased path is not independent of that chunking: in Chrome 153's
 * software canvas, an antialiased concave path covers a few edge pixels
 * differently once the same unflushed recording already holds six such
 * "slow" paths or clips (cc's `kMinNumberOfSlowPathsForMSAA` heuristic). A
 * paint that awaits between draw calls therefore rasterizes differently
 * depending on when decodes settle, so an unchanged renderer and document could
 * produce different pixels on a first paint than on a repaint (issue #1580).
 * Resolving every input first and then painting without yielding keeps the
 * whole slide in one task, which also stops a half-painted slide from being
 * presented while decodes are still pending.
 *
 * `failure` carries an error that must propagate (decoded-image budget, TIFF
 * decode). It is rethrown right after `paint`, at this step's position in the
 * slide's paint order, so the canvas holds exactly what the former
 * interleaved paint left before throwing.
 */
export interface PreparedPaint {
  readonly paint: (ctx: CanvasRenderingContext2D) => void;
  readonly failure?: { readonly error: unknown };
}

export const NO_PAINT: PreparedPaint = { paint: () => {} };
