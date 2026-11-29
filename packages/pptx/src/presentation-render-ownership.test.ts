import { afterEach, expect, it, vi } from 'vitest';
import { StaticCanvasRenderDispatcher } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import { PptxPresentation } from './presentation';
import { publishPptxLayout } from './presentation-layout-events';
import { PptxScrollMediaController, type MediaSlot } from './scroll-media-controller';
import { installDom, makeEl } from './scroll-viewer-test-dom';
import { PptxViewer } from './viewer';
import type { PptxElementContext } from './element-selection';
import type { MediaElement, Slide } from './types';
import type { RenderWorkerRequest } from './worker-protocol';

const size = 914_400;
const media: MediaElement = {
  type: 'media', mediaPath: 'ppt/media/sound.wav', mimeType: 'audio/wav', mediaKind: 'audio',
  posterPath: '', posterMimeType: '', x: 0, y: 0, width: size, height: size,
  rotation: 0, flipH: false, flipV: false,
};

function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (reason: Error) => void;
  const promise = new Promise<T>((accept, decline) => { resolve = accept; reject = decline; });
  return { promise, resolve, reject };
}

function presentationFor(mode: 'main' | 'worker', firstMedia: MediaElement[] = []) {
  const slides: Slide[] = ['FF0000', '0000FF'].map((color, index) => ({
    index, slideNumber: index + 1, elements: [],
    background: { fillType: 'solid', color },
  }));
  const fonts = { routes: new Map(), installed: new Set() };
  const prepareFonts = vi.fn(async () => fonts);
  const requestBitmap = vi.fn();
  const fetchMedia = vi.fn<() => Promise<Blob>>();
  const presentation: PptxPresentation = Object.assign(Object.create(PptxPresentation.prototype), {
    _mode: mode,
    _availableSlideCount: 2,
    _preflight: {
      slideCount: 2, slideWidth: size, slideHeight: size,
      slides: [{ mediaElements: firstMedia }, { mediaElements: [] }],
    },
    _slides: { withSlide: async (index: number, use: (slide: Slide) => unknown) => use(slides[index]) },
    _officeRoutesForRequests: prepareFonts,
    _bridge: { request: requestBitmap },
    _fetchMedia: fetchMedia,
  });
  return { presentation, prepareFonts, fonts, requestBitmap, fetchMedia };
}

function recordingCanvas() {
  const context = {
    scale: vi.fn(), setTransform: vi.fn(), fillRect: vi.fn(), drawImage: vi.fn(),
  };
  const canvas = {
    width: 0, height: 0, style: {},
    getContext: () => context, addEventListener: vi.fn(), removeEventListener: vi.fn(),
  } as unknown as HTMLCanvasElement;
  return { canvas, context };
}

function mediaDom() {
  vi.stubGlobal('OffscreenCanvas', class {});
  vi.stubGlobal('requestAnimationFrame', vi.fn(() => 1));
  vi.stubGlobal('cancelAnimationFrame', vi.fn());
  vi.stubGlobal('document', {
    createElement: (tag: string) => tag === 'canvas' ? recordingCanvas().canvas : {
      load() {}, pause() {}, removeAttribute() {}, addEventListener() {}, removeEventListener() {},
    },
  });
}

function bitmapResponse(width: number) {
  return { kind: 'slideRendered', runs: [], bitmap: { width, height: width, close: vi.fn() } };
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

function focusedMediaViewer() {
  installDom();
  vi.stubGlobal('OffscreenCanvas', class {});
  const { presentation, requestBitmap, fetchMedia } = presentationFor('worker', [media]);
  Object.assign(presentation, { _layoutLifecycle: { complete: true }, destroy: vi.fn() });
  vi.spyOn(PptxPresentation, 'load').mockResolvedValue(presentation);
  const canvas = makeEl('canvas');
  canvas.clientWidth = canvas.clientHeight = 100;
  const onSlideChange = vi.fn();
  const viewer = new PptxViewer(canvas as unknown as HTMLCanvasElement, {
    mode: 'worker', enableMediaPlayback: true, enableElementSelection: true, onSlideChange,
  });
  const baseFor = (slide: number) => ({
    ...bitmapResponse(100),
    tableExtents: [[0, { width: size, height: size + slide }] as const],
  });
  const renderBase = vi.fn(async (slide: number) => baseFor(slide));
  const hitTest = vi.fn(async (request: Extract<RenderWorkerRequest, { kind: 'hitTestElement' }>) => {
    const context: PptxElementContext = {
      format: 'pptx', kind: 'element', slideIndex: request.slideIndex, elementIndex: 0,
      origin: 'slide', elementType: 'table', point: request.point,
      bounds: { x: 0, y: 0, width: size, height: size, rotation: 0, flipH: false, flipV: false },
      truncated: false, truncationReasons: [], textCharacters: 0, maxTextCharacters: 16_384,
    };
    return { kind: 'elementHit', context };
  });
  requestBitmap.mockImplementation((makeRequest: (id: number) => RenderWorkerRequest) => {
    const request = makeRequest(1);
    if (request.kind === 'renderSlide') return renderBase(request.slideIndex);
    if (request.kind === 'hitTestElement') return hitTest(request);
    throw new Error(`Unexpected worker request: ${request.kind}`);
  });
  const expectClickOn = async (slide: number) => {
    canvas.parentElement!.dispatch('click', { button: 0, clientX: 50, clientY: 50, defaultPrevented: false });
    await vi.waitFor(() => expect(viewer.getSelectionContext()).toMatchObject({ kind: 'element', slideIndex: slide }));
    expect(hitTest).toHaveBeenLastCalledWith(expect.objectContaining({
      slideIndex: slide, tableExtents: baseFor(slide).tableExtents,
    }));
  };
  return { viewer, presentation, fetchMedia, baseFor, renderBase, expectClickOn, onSlideChange };
}

it('hit tests a focused media base after media extraction rejects', async () => {
  const { viewer, fetchMedia, expectClickOn } = focusedMediaViewer();
  fetchMedia.mockRejectedValueOnce(new Error('missing media part'));
  await expect(viewer.load('deck.pptx')).rejects.toThrow(media.mediaPath);
  await expectClickOn(0);
  viewer.destroy();
});

it('hit tests a focused media base while media extraction is pending', async () => {
  const { viewer, presentation, fetchMedia, expectClickOn, onSlideChange } = focusedMediaViewer();
  const extracting = deferred<void>();
  const finish = deferred<Blob>();
  Object.assign(presentation, { _availableSlideCount: 1, _layoutLifecycle: { complete: false } });
  fetchMedia.mockImplementationOnce(() => {
    extracting.resolve();
    return finish.promise;
  });
  const loading = viewer.load('deck.pptx');
  await extracting.promise;
  try {
    await expectClickOn(0);
    Object.assign(presentation, { _availableSlideCount: 2, _layoutLifecycle: { complete: true } });
    publishPptxLayout(presentation, { availableSlides: 2, slideCount: 2, exact: true, complete: true });
    expect(onSlideChange).not.toHaveBeenCalled();
  } finally {
    finish.reject(new Error('missing media part'));
    await expect(loading).rejects.toThrow(media.mediaPath);
    viewer.destroy();
  }
});

it('keeps the focused hit surface when a stale media base finishes late', async () => {
  const { viewer, fetchMedia, baseFor, renderBase, expectClickOn } = focusedMediaViewer();
  const requested = deferred<void>();
  const oldBase = baseFor(0);
  const finish = deferred<typeof oldBase>();
  renderBase.mockImplementationOnce(() => {
    requested.resolve();
    return finish.promise;
  });
  const loading = viewer.load('deck.pptx');
  await requested.promise;
  await viewer.goToSlide(1);
  finish.resolve(oldBase);
  await loading;

  await expectClickOn(1);
  expect(fetchMedia).not.toHaveBeenCalled();
  viewer.destroy();
});

it('keeps a newer main render when an older request is still preparing fonts', async () => {
  const { presentation, prepareFonts, fonts } = presentationFor('main');
  const { canvas, context } = recordingCanvas();
  const started = deferred<void>();
  const finish = deferred<typeof fonts>();
  prepareFonts.mockImplementationOnce(() => {
    started.resolve();
    return finish.promise;
  });
  const older = presentation.renderSlide(canvas, 0, { width: 100, dpr: 1 });
  await started.promise;
  await presentation.renderSlide(canvas, 1, { width: 200, dpr: 1 });
  finish.resolve(fonts);
  await older;

  expect(canvas.width).toBe(200);
  expect(context.fillRect).toHaveBeenCalledTimes(1);
});

it.each(['main', 'worker'] as const)('discards an old media snapshot after a newer base paints (%s)', async (mode) => {
  mediaDom();
  const { presentation, requestBitmap, fetchMedia } = presentationFor(mode, [media]);
  requestBitmap.mockResolvedValueOnce(bitmapResponse(100)).mockResolvedValueOnce(bitmapResponse(200));
  const { canvas, context } = recordingCanvas();
  const extracting = deferred<void>();
  const finish = deferred<Blob>();
  fetchMedia.mockImplementationOnce(() => {
    extracting.resolve();
    return finish.promise;
  });
  const older = presentation.presentSlide(canvas, 0, { width: 100, dpr: 1 });
  await extracting.promise;
  const newer = await presentation.presentSlide(canvas, 1, { width: 200, dpr: 1 });
  context.drawImage.mockClear();
  finish.resolve(new Blob([new Uint8Array([0])], { type: media.mimeType }));
  const stale = await older;
  stale.destroy();
  newer.destroy();

  expect(canvas.width).toBe(200);
  expect(context.drawImage).not.toHaveBeenCalled();
  expect(requestAnimationFrame).not.toHaveBeenCalled();
});

it('stops an already running media frame loop when a static render takes the canvas', async () => {
  mediaDom();
  const { presentation, fetchMedia } = presentationFor('main', [media]);
  const { canvas, context } = recordingCanvas();
  fetchMedia.mockResolvedValue(new Blob([new Uint8Array([0])], { type: media.mimeType }));
  const handle = await presentation.presentSlide(canvas, 0, { width: 100, dpr: 1 });
  const frame = vi.mocked(requestAnimationFrame).mock.calls[0][0];

  await presentation.renderSlide(canvas, 1, { width: 200, dpr: 1 });
  context.drawImage.mockClear();
  frame(0);

  expect(context.drawImage).not.toHaveBeenCalled();
  expect(requestAnimationFrame).toHaveBeenCalledTimes(1);
  handle.destroy();
});

it('closes a late worker media base without blitting it after a newer base', async () => {
  mediaDom();
  const { presentation, requestBitmap } = presentationFor('worker');
  const { canvas, context } = recordingCanvas();
  const requested = deferred<void>();
  const oldResponse = bitmapResponse(100);
  const finish = deferred<typeof oldResponse>();
  const newResponse = bitmapResponse(200);
  requestBitmap.mockImplementationOnce(() => {
    requested.resolve();
    return finish.promise;
  }).mockResolvedValueOnce(newResponse);
  const older = presentation.presentSlide(canvas, 0, { width: 100, dpr: 1 });
  await requested.promise;
  const newer = await presentation.presentSlide(canvas, 1, { width: 200, dpr: 1 });
  finish.resolve(oldResponse);
  (await older).destroy();
  newer.destroy();

  expect(context.drawImage.mock.calls).toEqual([[newResponse.bitmap, 0, 0]]);
  expect(canvas.width).toBe(200);
  expect(oldResponse.bitmap.close).toHaveBeenCalledTimes(1);
  expect(newResponse.bitmap.close).toHaveBeenCalledTimes(1);
});

it('keeps a late worker media base out of a scroll slot that left the media range', async () => {
  mediaDom();
  const { presentation, requestBitmap } = presentationFor('worker');
  const { canvas, context } = recordingCanvas();
  const requested = deferred<void>();
  const response = bitmapResponse(100);
  const finish = deferred<typeof response>();
  requestBitmap.mockImplementationOnce(() => {
    requested.resolve();
    return finish.promise;
  });
  const slot = {
    canvas, renderedScale: -1, dispatcher: new StaticCanvasRenderDispatcher(canvas, false),
    renderedSlide: 0, mediaInteractive: true, presentationGeneration: 0, presentationHandle: null,
  } as MediaSlot;
  const reportError = vi.fn();
  const renderStatic = vi.fn();
  const controller = new PptxScrollMediaController({
    presentation: () => presentation, slots: () => new Map([[0, slot]]),
    epoch: () => 0, scale: () => 1, dpr: () => 1, width: () => 100, height: () => 100,
    imageResources: () => undefined, textSelection: () => false, findActive: () => false,
    mediaEnabled: () => true,
    mediaRange: () => ({ start: 1, end: 1, topIndex: 1, totalHeight: 200 }),
    rangeContains: (range, slide) => slide >= range.start && slide <= range.end,
    shadow: () => false, hyperlinkHandler: () => undefined,
    refreshFindRuns() {}, redrawHighlights() {}, commitComments() {}, clearTextPreview() {}, reportError, renderStatic,
  });
  const rendering = controller.renderInteractive(0, slot, 100, 1, 1, 0);
  await requested.promise;
  controller.sync();
  finish.resolve(response);
  await rendering;

  expect(context.drawImage).not.toHaveBeenCalled();
  expect(canvas.width).toBe(0);
  expect(slot.presentationHandle).toBeNull();
  expect(renderStatic).toHaveBeenCalledWith(0, slot);
  expect(response.bitmap.close).toHaveBeenCalledTimes(1);
  expect(reportError).not.toHaveBeenCalled();
});
