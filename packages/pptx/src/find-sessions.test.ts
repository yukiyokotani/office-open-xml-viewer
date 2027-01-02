import { afterEach, describe, vi } from 'vitest';
import { findSessionContract, type FindSessionFixture } from '@silurus/ooxml-core/testing/find-session-contract';
import { PptxPresentation } from './presentation.js';
import { PptxScrollViewer } from './scroll-viewer.js';
import { PptxViewer } from './viewer.js';
import { FakePptxEngine, installDom, makeContainer, makeEl, type FakeEl } from './scroll-viewer-test-dom.js';

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

/** The fake document with a canvas context that measures text. */
function installFindDom(): void {
  installDom();
  vi.stubGlobal('document', {
    createElement: (tag: string) => {
      const element = makeEl(tag);
      if (tag === 'canvas') {
        const context = element.getContext.bind(element);
        element.getContext = (kind: string) => kind === '2d'
          ? { font: '', measureText: (text: string) => ({ width: text.length * 7 }) } : context(kind);
      }
      return element;
    },
  });
}

const findHighlightColors = { match: 'plain', active: 'active' };
let errors: unknown[] = [];
const onError = (error: unknown): void => { errors.push(error); };

function engine(mode: 'main' | 'worker'): FakePptxEngine {
  const fake = new FakePptxEngine(1, 9525 * 200, 9525 * 120, mode);
  fake.feedTextRuns = [0, 20].map((inShapeY) => ({
    text: 'alpha beta', inShapeX: 0, inShapeY, w: 60, h: 12, fontSize: 12, font: '12px serif',
    shapeX: 0, shapeY: 0, shapeW: 100, shapeH: 50, rotation: 0,
  }));
  return fake;
}

describe.each(['main', 'worker'] as const)('find sessions in %s mode', (mode) => {
  /** Loads `viewer` and names what drops its matches. */
  async function fixture(
    viewer: PptxViewer | PptxScrollViewer,
    layer: () => FakeEl | undefined,
  ): Promise<FindSessionFixture> {
    errors = [];
    let fake = engine(mode);
    const load = async () => {
      fake = engine(mode);
      vi.spyOn(PptxPresentation, 'load').mockResolvedValue(fake.asPres());
      await viewer.load('deck.pptx');
    };
    await load();
    return {
      viewer,
      boxes: () => (layer()?.children ?? []).flatMap((shape) => shape.children.map((box) => box.style.background)),
      drops: {
        'a new load': load,
        'entering skip': () => viewer.setHiddenSlideMode('skip'),
        'leaving skip': () => viewer.setHiddenSlideMode('show'),
      },
      errors,
      engaged: () => (viewer as unknown as { _find: { anyEngaged: boolean } })._find.anyEngaged,
      failLayout: (error) => fake.setLayoutProgress(1, false, error),
      incomplete: () => {
        fake.setLayoutProgress(1, false);
        return () => fake.setLayoutProgress(1, true);
      },
    };
  }

  describe('PptxViewer', () => findSessionContract(async () => {
    installFindDom();
    const canvas = makeEl('canvas');
    const viewer = new PptxViewer(canvas as unknown as HTMLCanvasElement, { mode, findHighlightColors, onError });
    return fixture(viewer, () => (viewer as unknown as { highlightLayer: FakeEl }).highlightLayer);
  }));

  describe('PptxScrollViewer', () => findSessionContract(async () => {
    installFindDom();
    const viewer = new PptxScrollViewer(
      makeContainer(200, 300) as unknown as HTMLElement, { mode, findHighlightColors, onError });
    return fixture(viewer, () => (viewer as unknown as {
      _slots: Map<number, { highlightLayer: FakeEl }>;
    })._slots.get(0)?.highlightLayer);
  }));
});
