import { describe, expect, it, vi } from 'vitest';
import viewerSource from './viewer.ts?raw';
import scrollViewerSource from './scroll-viewer.ts?raw';
import { renderPptxFocusedSlide } from './focused-view-runtime.js';
import type { PptxPresentation } from './presentation.js';

describe('PPTX focused-view composition boundary', () => {
  it('keeps static engine paint selection out of both public Viewer implementations', () => {
    for (const source of [viewerSource, scrollViewerSource]) {
      expect(source).toContain('renderPptxFocusedSlide');
      expect(source).not.toContain('.renderSlide(');
      expect(source).not.toContain('.renderSlideToBitmap(');
    }
  });

  it('routes main and worker paint through the viewer render operations', async () => {
    // Viewer renders keep their table extents with the render they commit,
    // so they use the non-publishing paths (viewerRenders).
    const bitmap = {} as ImageBitmap;
    const presentation = {
      _renderSlide: vi.fn(() => Promise.resolve()),
      _renderSlideToBitmap: vi.fn(() => Promise.resolve(bitmap)),
    };
    const canvas = {} as HTMLCanvasElement;
    const options = { width: 960, dpr: 2 };
    const pres = presentation as unknown as PptxPresentation;

    await expect(renderPptxFocusedSlide(pres, canvas, 2, 'main', options)).resolves.toBeUndefined();
    await expect(renderPptxFocusedSlide(pres, canvas, 3, 'worker', options)).resolves.toBe(bitmap);
    // The fourth argument receives the paint's extents (attached to the result).
    const [mainCall] = presentation._renderSlide.mock.calls as unknown[][];
    const [workerCall] = presentation._renderSlideToBitmap.mock.calls as unknown[][];
    expect(mainCall.slice(0, 3)).toEqual([canvas, 2, options]);
    expect(typeof mainCall[3]).toBe('function');
    expect(workerCall.slice(0, 2)).toEqual([3, options]);
    expect(typeof workerCall[2]).toBe('function');
  });
});
