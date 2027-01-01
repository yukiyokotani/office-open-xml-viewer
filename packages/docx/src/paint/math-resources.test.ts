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

/** The equations of a paragraph as `[x, width, height]`, by page. */
async function layoutEquations(runs: object[], pageWidth: number, widthEm: (mathml: string) => number, tabStops: object[] = [], more = {}, before: object[] = []) {
  const paragraph = { type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops, runs, ...more };
  const none = { default: null, first: null, even: null };
  const { document, mathOccurrences } = normalizeInternalDocumentModel({
    section: { pageWidth, pageHeight: 200, marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
    body: [...before.map((runs) => ({ ...paragraph, indentLeft: 0, indentFirst: 0, runs })), paragraph], headers: none, footers: none, fontFamilyClasses: {},
  } as unknown as DocxDocumentModel);
  const { records, drawables } = await prepareMathResources(mathOccurrences, {
    loadMathJax: async () => {},
    mathMLToSvg: async (mathml) => ({ ...SVG, widthEm: widthEm(mathml), ...(mathml.includes('<mtable') ? { ascentEm: 2 } : {}) }),
  });
  const measureContext = { font: '', measureText: () => ({ width: 5 }) } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(document, { measureContext, mathResources: records, mathDrawables: drawables });
  return layoutDocument(document, services, { currentDateMs: 0 }).pages.map(({ layers }) => layers.body
    .flatMap((node) => (node.kind === 'paragraph' ? node.lines : []))
    .flatMap(({ placements }) => placements.flatMap((placed) => (placed.kind === 'resource'
      ? [[placed.bounds.xPt, placed.bounds.widthPt, placed.bounds.heightPt]] : []))));
}

const equation = (text: string, more = {}) => (
  { type: 'math', nodes: [{ kind: 'run', text, style: 'italic' }], display: true, fontSize: 10, ...more });

describe('the lines of an equation (w:br)', () => {
  const widthEm = (mathml: string) => (mathml.includes('<mi>w</mi>') ? 6 : 2);
  const lines = (texts: string[], jc?: string) => texts.flatMap((text, index) => [
    ...(index ? [{ type: 'break', breakType: 'line' }] : []), equation(text, { jc })]);

  it('stand as one centred group, or each by itself', async () => {
    expect(await layoutEquations(lines(['x', 'w']), 100, widthEm)).toEqual([[[20, 20, 10], [20, 60, 10]]]);
    expect(await layoutEquations(lines(['x', 'w'], 'center'), 100, widthEm)).toEqual([[[40, 20, 10], [20, 60, 10]]]);
    expect(await layoutEquations(lines(['x', 'w'], 'right'), 100, widthEm)).toEqual([[[80, 20, 10], [40, 60, 10]]]);
  });

  it('continue on the next page', async () => {
    const pages = await layoutEquations(lines(Array.from({ length: 40 }, () => 'x')), 100, widthEm);
    expect(pages.length).toBeGreaterThan(1);
    expect(pages.flat()).toHaveLength(40);
  });
});

describe('a display equation in a paragraph with a first-line or hanging indent (WORD_EQUATION_NO_FIRST_LINE_INDENT)', () => {
  const hanging = { indentLeft: 20, indentFirst: -20 };
  const at = async (jc: string, more: object, widthEm: number, pageWidth = 100, before: object[] = []) => (
    await layoutEquations([equation('x', { jc })], pageWidth, () => widthEm, [], more, before))[0]![0]!.slice(0, 2);

  it('stands between the left and right indents', async () => {
    expect(await at('left', hanging, 7)).toEqual([20, 70]);
    expect(await at('center', hanging, 7)).toEqual([25, 70]);
    expect(await at('right', hanging, 7)).toEqual([30, 70]);
    expect(await at('left', { indentFirst: 20 }, 7)).toEqual([0, 70]);
    expect(await at('center', { indentFirst: 20 }, 9)).toEqual([5, 90]);
  });

  it('keeps the hanging indent where it is wider than that', async () => {
    expect(await at('left', hanging, 9)).toEqual([0, 90]);
    expect(await at('center', hanging, 9)).toEqual([5, 90]);
  });

  it('takes the drawing with the manual breaks by that width', async () => {
    const nodes = [{ kind: 'run', text: 'a', style: 'italic' }, { kind: 'run', text: '+b', style: 'italic', __break: 0 }];
    const drawn = async (more: object) => (await layoutEquations([equation('', { nodes, jc: 'left' })], 100,
      (mathml) => (mathml.includes('<mtable') ? 6 : 9), [], more))[0]![0];
    expect(await drawn(hanging)).toEqual([20, 60, 20]);
    expect(await drawn({ indentFirst: 20 })).toEqual([0, 90, 10]);
  });

  it('starts at the edge of a float beside it', async () => {
    const picture = { type: 'image', imagePath: 'a', mimeType: 'image/png', widthPt: 40, heightPt: 60, anchor: true,
      anchorXPt: 0, anchorYPt: 0, anchorXRelativeFrom: 'column', anchorYRelativeFrom: 'paragraph',
      anchorXFromMargin: true, anchorYFromPara: true, wrapMode: 'square', wrapSide: 'bothSides' };
    for (const more of [{}, hanging, { indentFirst: 20 }]) {
      expect(await at('left', more, 7, 200, [[picture]])).toEqual([40, 70]);
      expect(await at('center', more, 7, 200, [[picture]])).toEqual([85, 70]);
    }
  });
});

describe('an equation behind an aligned tab', () => {
  it('has its width and stands at the stop', async () => {
    const at = async (alignment: string) => {
      const run = { type: 'text', text: '\t', fontSize: 10, bold: false, italic: false, underline: false, strikethrough: false };
      const [[placed]] = await layoutEquations([run, equation('x', { display: false })], 100, () => 2, [{ pos: 50, alignment, leader: 'none' }]);
      return placed!.slice(0, 2);
    };
    expect(await at('left')).toEqual([50, 20]);
    expect(await at('center')).toEqual([40, 20]);
    expect(await at('right')).toEqual([30, 20]);
    expect(await at('decimal')).toEqual([30, 20]);
  });
});

describe('an equation with a manual break (m:brk)', () => {
  const layoutAt = async (pageWidth: number, display = true, wrapIndent = 0) => {
    const nodes = [{ kind: 'run', text: 'a', style: 'italic' }, { kind: 'run', text: '+b', style: 'italic', __break: wrapIndent }];
    const [[placed]] = await layoutEquations([equation('', { nodes, display })], pageWidth, (mathml) => (
      !mathml.includes('<mtable') ? 10 : mathml.includes('<mspace width="0.1em"/>') ? 6.1 : 6));
    return placed!.slice(1);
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

  it('starts at the left where nothing makes it fit', async () => {
    for (const jc of [undefined, 'center', 'right']) {
      expect(await layoutEquations([equation('x', { jc })], 100, () => 12)).toEqual([[[0, 120, 10]]]);
    }
  });

  it('is converted once where every line has room for it', async () => {
    const conversions = async (pageWidth: number, more = {}, widthEm = 10) => {
      let count = 0;
      const nodes = [{ kind: 'run', text: 'a', style: 'italic' }, { kind: 'run', text: '+b', style: 'italic', __break: 20 }];
      await layoutEquations([equation('', { nodes }), ...(more as { runs?: object[] }).runs ?? []], pageWidth, (mathml) => {
        count += 1;
        return mathml.includes('<mtable') ? 5 : widthEm;
      });
      return count;
    };
    expect(await conversions(200)).toBe(1);
    // Broken with the indent it fits, so the drawing without it is not needed.
    expect(await conversions(80)).toBe(2);
    expect(await conversions(40)).toBe(3);
    // A picture beside the equation can narrow its line.
    const picture = { type: 'image', imagePath: 'a', mimeType: 'image/png', widthPt: 10, heightPt: 10, anchor: true, wrapMode: 'square' };
    expect(await conversions(200, { runs: [picture] })).toBe(3);
  });

  it('is not broken in a line of text', async () => {
    expect(await layoutAt(99, false)).toEqual([100, 10]);
  });
});
