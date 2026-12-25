import { describe, expect, it, vi } from 'vitest';
import { prepareMathResources } from './math-resources.js';
import type { MathOccurrence } from '../layout/types.js';
import { normalizeInternalDocumentModel } from '../parser-model.js';
import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import type { DocxDocumentModel } from '../types.js';

vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: vi.fn(async () => ({ source: {} })),
}));

// #2674: a caller-signal DOCX load stops calling the application's math engine
// once its signal aborted. prepareMathRuns (renderer.ts) passes the signal's
// throwIfAborted as the checkpoint.

const occurrence = (key: string, text = key) => ({
  nodes: [{ kind: 'run', text, style: 'italic' }], display: false, resourceKey: key, source: {},
}) as unknown as MathOccurrence;
const SVG = { svg: '<svg/>', widthEm: 1, ascentEm: 1, descentEm: 0 };
const checkpointOf = (signal: AbortSignal) => () => {
  if (signal.aborted) throw Object.assign(new Error('aborted'), { name: 'AbortError' });
};

describe('prepareMathResources cancellation', () => {
  it('converts nothing when the signal aborted while the engine initialised', async () => {
    const controller = new AbortController();
    const mathMLToSvg = vi.fn(async () => SVG);
    const preparing = prepareMathResources([occurrence('a'), occurrence('b')], {
      loadMathJax: async () => { controller.abort(); },
      mathMLToSvg,
    }, checkpointOf(controller.signal));
    await expect(preparing).rejects.toMatchObject({ name: 'AbortError' });
    expect(mathMLToSvg).not.toHaveBeenCalled();
  });

  it('stops between conversions once the signal aborted', async () => {
    const controller = new AbortController();
    const mathMLToSvg = vi.fn(async () => { controller.abort(); return SVG; });
    await expect(prepareMathResources([occurrence('a'), occurrence('b')], {
      loadMathJax: async () => {},
      mathMLToSvg,
    }, checkpointOf(controller.signal))).rejects.toMatchObject({ name: 'AbortError' });
    expect(mathMLToSvg).toHaveBeenCalledTimes(1);
  });

  it('converts every equation without a signal', async () => {
    const mathMLToSvg = vi.fn(async () => SVG);
    const prepared = await prepareMathResources([occurrence('a'), occurrence('b')], {
      loadMathJax: async () => {},
      mathMLToSvg,
    });
    expect(mathMLToSvg).toHaveBeenCalledTimes(2);
    expect(prepared.records).toHaveLength(2);
  });
});

it('shares the conversion and the picture of equal equations', async () => {
  const mathMLToSvg = vi.fn(async () => SVG);
  const { records, drawables } = await prepareMathResources(
    [occurrence('a', 'x'), occurrence('b', 'y'), occurrence('c', 'x')],
    { loadMathJax: async () => {}, mathMLToSvg },
  );
  expect(mathMLToSvg).toHaveBeenCalledTimes(2);
  expect(records.map((record) => record.resourceKey)).toEqual(['a', 'b', 'c']);
  expect(drawables.get('c')).toBe(drawables.get('a'));
  expect(drawables.get('b')).not.toBe(drawables.get('a'));
});

describe('an equation with a manual break (m:brk)', () => {
  const layoutAt = async (pageWidth: number, display = true, wrapIndent = 0) => {
    const nodes = [{ kind: 'run', text: 'a', style: 'italic' }, { kind: 'run', text: '+b', style: 'italic', __break: wrapIndent }];
    const paragraph = { type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs: [{ type: 'math', nodes, display, fontSize: 10 }] };
    const none = { default: null, first: null, even: null };
    const { document, mathOccurrences } = normalizeInternalDocumentModel({
      section: { pageWidth, pageHeight: 200, marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
        headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
      body: [paragraph], headers: none, footers: none, fontFamilyClasses: {},
    } as unknown as DocxDocumentModel);
    const { records, drawables } = await prepareMathResources(mathOccurrences, {
      loadMathJax: async () => {},
      mathMLToSvg: async (mathml) => ({ ...SVG, ...(mathml.includes('<mtable')
        ? { widthEm: mathml.includes('<mspace width="0.1em"/>') ? 6.1 : 6, ascentEm: 2 } : { widthEm: 10 }) }),
    });
    const measureContext = { font: '', measureText: () => ({ width: 5 }) } as unknown as CanvasRenderingContext2D;
    const services = createLayoutServices(document, { measureContext, mathResources: records, mathDrawables: drawables });
    const [node] = layoutDocument(document, services, { currentDateMs: 0 }).pages[0].layers.body;
    const placement = node.kind === 'paragraph' ? node.lines[0].placements[0] : undefined;
    return placement?.kind === 'resource' ? [placement.bounds.widthPt, placement.bounds.heightPt] : undefined;
  };

  it('stays on one line where it fits, and breaks where it does not', async () => {
    expect(await layoutAt(100)).toEqual([100, 10]);
    expect(await layoutAt(99)).toEqual([60, 20]);
  });

  it('starts the further lines at the wrap indent where they have room for it', async () => {
    // 20 twips at 10 pt: 0.1 em more than without the indent.
    expect(await layoutAt(99, true, 20)).toEqual([61, 20]);
    expect(await layoutAt(60, true, 20)).toEqual([60, 20]);
  });

  it('is not broken in a line of text', async () => {
    expect(await layoutAt(99, false)).toEqual([100, 10]);
  });
});
