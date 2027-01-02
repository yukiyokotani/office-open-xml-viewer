import { afterEach, describe, expect, it, vi } from 'vitest';
import { findSessionContract, type FindSessionFixture } from '@silurus/ooxml-core/testing/find-session-contract';
import { DocxDocument } from './document.js';
import { publishDocxLayout } from './document-layout-events.js';
import { DocxScrollViewer } from './scroll-viewer.js';
import { DocxViewer } from './viewer.js';
import { FakeDocxEngine, installDom, makeContainer, makeEl, type FakeEl } from './scroll-viewer-test-dom.js';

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

function engine(mode: 'main' | 'worker'): FakeDocxEngine {
  const fake = new FakeDocxEngine(1, [{ widthPt: 100, heightPt: 100 }], mode);
  fake.feedTextRuns = [0, 20].map((y) => ({
    text: 'alpha beta', x: 0, y, w: 60, h: 12, fontSize: 12, font: '12px serif',
  }));
  return fake;
}

describe.each(['main', 'worker'] as const)('find sessions in %s mode', (mode) => {
  /** Loads `viewer` and names what drops its matches. */
  async function fixture(
    viewer: DocxViewer | DocxScrollViewer,
    layer: () => FakeEl | undefined,
  ): Promise<FindSessionFixture> {
    errors = [];
    let fake = engine(mode);
    const load = async () => {
      fake = engine(mode);
      vi.spyOn(DocxDocument, 'load').mockResolvedValue(fake.asDoc());
      await viewer.load('document.docx');
    };
    await load();
    const publish = async () => {
      publishDocxLayout(fake.asDoc(), { pageCount: 1, exact: true, complete: true });
      await new Promise((resolve) => setTimeout(resolve));
    };
    return {
      viewer,
      boxes: () => (layer()?.children ?? []).map((box) => box.style.background),
      drops: {
        'a new load': load,
        'a layout publication': publish,
        'the tracked-changes view': () => viewer.setShowTrackedChanges(true),
      },
      errors,
      engaged: () => (viewer as unknown as { _find: { anyEngaged: boolean } })._find.anyEngaged,
      failLayout: (error) => {
        fake.setLayoutFailure(error);
        publishDocxLayout(fake.asDoc(), { pageCount: 1, exact: false, complete: false, error });
      },
      incomplete: () => {
        fake.setLayoutComplete(false);
        return () => {
          fake.setLayoutComplete(true);
          publishDocxLayout(fake.asDoc(), { pageCount: 1, exact: true, complete: true });
        };
      },
    };
  }

  describe('DocxViewer', () => findSessionContract(async () => {
    installFindDom();
    const canvas = makeEl('canvas');
    const viewer = new DocxViewer(canvas as unknown as HTMLCanvasElement, { mode, findHighlightColors, onError });
    return fixture(viewer, () => (viewer as unknown as { _highlightLayer: FakeEl })._highlightLayer);
  }));

  describe('DocxScrollViewer', () => findSessionContract(async () => {
    installFindDom();
    const viewer = new DocxScrollViewer(
      makeContainer(200, 300) as unknown as HTMLElement, { mode, findHighlightColors, onError });
    return fixture(viewer, () => (viewer as unknown as {
      _slots: Map<number, { highlightLayer: FakeEl }>;
    })._slots.get(0)?.highlightLayer);
  }));

  it('draws nothing for a search that the end of the viewer stopped', async () => {
    installFindDom();
    const page = new DocxViewer(makeEl('canvas') as unknown as HTMLCanvasElement, { mode });
    const scroll = new DocxScrollViewer(makeContainer(200, 300) as unknown as HTMLElement, { mode });
    const redraws = [
      vi.spyOn(page as unknown as { _redrawHighlights(): void }, '_redrawHighlights'),
      vi.spyOn((scroll as unknown as { _highlights: { redrawAll(): void } })._highlights, 'redrawAll'),
    ];
    for (const [index, viewer] of [page, scroll].entries()) {
      await fixture(viewer, () => undefined);
      const pending = viewer.findText('alpha');
      viewer.destroy();
      redraws[index].mockClear();
      expect(await pending).toEqual([]);
      expect(redraws[index]).not.toHaveBeenCalled();
    }
  });
});
