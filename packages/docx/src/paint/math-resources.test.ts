import { describe, expect, it, vi } from 'vitest';
import { prepareMathResources } from './math-resources.js';
import type { MathOccurrence } from '../layout/types.js';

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
