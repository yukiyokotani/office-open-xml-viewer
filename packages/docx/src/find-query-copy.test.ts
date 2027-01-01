import { afterEach, expect, it, vi } from 'vitest';
import type { FindTerm } from '@silurus/ooxml-core';
import { DocxScrollViewer } from './scroll-viewer.js';
import { DocxViewer } from './viewer.js';
import { FakeDocxEngine, installDom, makeContainer, makeEl } from './scroll-viewer-test-dom.js';

afterEach(() => vi.unstubAllGlobals());

it.each(['DocxViewer', 'DocxScrollViewer'] as const)('%s searches for what findText was given, not for a later change', async (name) => {
  installDom();
  vi.stubGlobal('document', { createElement: (tag: string) => Object.assign(makeEl(tag), tag === 'canvas' ? {
    getContext: () => ({ font: '', measureText: (text: string) => ({ width: text.length }), drawImage() {} }),
  } : {}) });
  const engine = new FakeDocxEngine(1, [{ widthPt: 100, heightPt: 100 }]);
  engine.feedTextRuns = [{
    text: 'alpha beta', x: 0, y: 0, w: 60, h: 12, fontSize: 12, font: '12px serif',
  }];
  engine.setLayoutComplete(false);
  const viewer = name === 'DocxViewer'
    ? DocxViewer.fromDocument(makeEl('canvas') as unknown as HTMLCanvasElement, engine.asDoc())
    : DocxScrollViewer.fromDocument(makeContainer(200, 300) as unknown as HTMLElement, engine.asDoc());
  const query: FindTerm[] = [{ text: 'alpha' }, { text: 'beta' }];
  const options = { wholeWord: true };
  const pending = viewer.findText(query, options);
  query[0].text = 'alp';
  query.pop();
  options.wholeWord = false;
  engine.setLayoutComplete(true);
  expect((await pending).map((match) => match.text)).toEqual(['alpha', 'beta']);
  viewer.destroy();
});
