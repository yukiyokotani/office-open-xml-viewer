import {
  viewerRenders,
  type PptxPresentation,
  type RenderSlideToBitmapOptions,
} from './presentation.js';

/**
 * Format-local static paint boundary shared by the focused Canvas Viewer and
 * every virtualized ScrollViewer slot. Presentation handles remain caller-owned
 * because their media lifetime differs between a focused view and a slot pool.
 */
export function renderPptxFocusedSlide(
  presentation: PptxPresentation,
  canvas: HTMLCanvasElement,
  slideIndex: number,
  mode: 'main',
  options: RenderSlideToBitmapOptions,
): Promise<void>;
export function renderPptxFocusedSlide(
  presentation: PptxPresentation,
  canvas: HTMLCanvasElement,
  slideIndex: number,
  mode: 'worker',
  options: RenderSlideToBitmapOptions,
): Promise<ImageBitmap>;
export function renderPptxFocusedSlide(
  presentation: PptxPresentation,
  canvas: HTMLCanvasElement,
  slideIndex: number,
  mode: 'main' | 'worker',
  options: RenderSlideToBitmapOptions,
): Promise<ImageBitmap | void> {
  // Viewer renders keep their table extents with the render they commit,
  // not in the presentation's direct hit-test cache (viewerRenders).
  if (mode === 'worker') return viewerRenders.renderSlideToBitmap(presentation, slideIndex, options);
  return viewerRenders.renderSlide(presentation, canvas, slideIndex, options);
}
