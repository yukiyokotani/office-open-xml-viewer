import { afterEach, expect, it, vi } from 'vitest';
import type { FindTerm } from '@silurus/ooxml-core';
import { PptxScrollViewer } from './scroll-viewer.js';
import { PptxViewer } from './viewer.js';
import { FakePptxEngine, installDom, makeContainer, makeEl } from './scroll-viewer-test-dom.js';

afterEach(() => vi.unstubAllGlobals());

it.each(['PptxViewer', 'PptxScrollViewer'] as const)('%s searches for what findText was given, not for a later change', async (name) => {
  installDom();
  vi.stubGlobal('document', { createElement: (tag: string) => Object.assign(makeEl(tag), tag === 'canvas' ? {
    getContext: () => ({ font: '', measureText: (text: string) => ({ width: text.length }), drawImage() {} }),
  } : {}) });
  const engine = new FakePptxEngine(1, 9525 * 200, 9525 * 120);
  engine.feedTextRuns = [{
    text: 'alpha beta', inShapeX: 0, inShapeY: 0, w: 60, h: 12, fontSize: 12, font: '12px serif',
      shapeX: 0, shapeY: 0, shapeW: 100, shapeH: 50, rotation: 0,
  }];
  engine.setLayoutProgress(1, false);
  const viewer = name === 'PptxViewer'
    ? PptxViewer.fromPresentation(makeEl('canvas') as unknown as HTMLCanvasElement, engine.asPres())
    : PptxScrollViewer.fromPresentation(makeContainer(200, 300) as unknown as HTMLElement, engine.asPres());
  const query: FindTerm[] = [{ text: 'alpha' }, { text: 'beta' }];
  const options = { wholeWord: true };
  const pending = viewer.findText(query, options);
  query[0].text = 'alp';
  query.pop();
  options.wholeWord = false;
  engine.setLayoutProgress(1, true);
  expect((await pending).map((match) => match.text)).toEqual(['alpha', 'beta']);
  viewer.destroy();
});
