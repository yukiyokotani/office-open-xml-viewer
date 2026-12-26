import { afterEach, describe, expect, it, vi } from 'vitest';
import { PptxScrollViewer } from './scroll-viewer.js';
import { PptxViewer } from './viewer.js';
import { FakePptxEngine, installDom, makeContainer, makeEl, type FakeEl } from './scroll-viewer-test-dom.js';

afterEach(() => {
  vi.unstubAllGlobals();
});

/** Endless animations not cancelled: each keeps its slide's canvas alive. */
function countRunningAnimations(): () => number {
  installDom();
  let running = 0;
  const createElement = document.createElement.bind(document);
  document.createElement = ((tag: string) => Object.assign(createElement(tag), {
    animate: () => {
      running++;
      return { cancel: () => { running--; } };
    },
  })) as unknown as typeof document.createElement;
  return () => running;
}

function loadingEngine(): FakePptxEngine {
  const engine = new FakePptxEngine(3, 9144000, 5143500);
  engine.setLayoutProgress(1, false);
  return engine;
}

describe('the loading rotation', () => {
  it('runs in PptxScrollViewer only for slides that load, and ends with the viewer', () => {
    const running = countRunningAnimations();
    const viewer = PptxScrollViewer.fromPresentation(
      makeContainer() as unknown as HTMLElement, loadingEngine().asPres(), { overscan: 3 },
    );
    expect(running()).toBe(2);
    viewer.destroy();
    expect(running()).toBe(0);
  });

  it('restarts in PptxViewer for each loading slide, and ends with the viewer', async () => {
    const running = countRunningAnimations();
    const parent = makeEl('div');
    const canvas: FakeEl = makeEl('canvas');
    parent.appendChild(canvas);
    const viewer = PptxViewer.fromPresentation(
      canvas as unknown as HTMLCanvasElement, loadingEngine().asPres(),
    );
    void viewer.goToSlide(2).catch(() => {});
    expect(running()).toBe(1);
    await viewer.goToSlide(0);
    expect(running()).toBe(0);
    void viewer.goToSlide(2).catch(() => {});
    expect(running()).toBe(1);
    viewer.destroy();
    expect(running()).toBe(0);
  });
});
