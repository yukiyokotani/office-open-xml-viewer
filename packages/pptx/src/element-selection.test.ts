import { describe, expect, it } from 'vitest';
import {
  collectPptxSlideElementContexts,
  hitTestPptxElement,
  hitTestPptxSlideContext,
  limitPptxElementContext,
} from './element-selection.js';
import type { ChartElement, ShapeElement, Slide, SlideElement } from './types.js';

function shape(overrides: Partial<ShapeElement> = {}): ShapeElement {
  return {
    type: 'shape', x: 0, y: 0, width: 100, height: 50,
    rotation: 0, flipH: false, flipV: false, geometry: 'rect',
    fill: null, stroke: null, textBody: null, defaultTextColor: null,
    custGeom: null, adj: null, adj2: null, adj3: null, adj4: null,
    adj5: null, adj6: null, adj7: null, adj8: null, shadow: null,
    ...overrides,
  };
}

function slide(elements: SlideElement[]): Slide {
  return {
    index: 0,
    slideNumber: 1,
    background: null,
    elements,
    elementSources: elements.map((_, index) => ({ origin: index === 0 ? 'master' : 'slide' })),
  };
}

describe('PPTX element selection context', () => {
  it('returns the topmost compact context without archive paths or mutable elements', () => {
    const back = shape({ id: '1', name: 'Back' });
    const front = shape({ id: '2', name: 'Front', geometry: 'roundRect' });

    expect(hitTestPptxSlideContext(0, slide([back, front]), { x: 20, y: 20 })).toEqual({
      format: 'pptx', kind: 'element', slideIndex: 0, elementIndex: 1,
      origin: 'slide', elementType: 'shape', point: { x: 20, y: 20 },
      bounds: { x: 0, y: 0, width: 100, height: 50, rotation: 0, flipH: false, flipV: false },
      shapeId: '2', name: 'Front', geometry: 'roundRect', truncated: false,
      truncationReasons: [], textCharacters: 0, maxTextCharacters: 16_384,
    });
  });

  it('inverts rotation and uses an explicit tolerance for line-like shapes', () => {
    const rotated = shape({ x: 25, y: 0, width: 50, height: 100, rotation: 90 });
    expect(hitTestPptxElement(rotated, { x: 0, y: 25 })).toBe(true);

    const line = shape({ width: 100, height: 0, geometry: 'line' });
    expect(hitTestPptxElement(line, { x: 50, y: 4 }, 3)).toBe(false);
    expect(hitTestPptxElement(line, { x: 50, y: 4 }, 5)).toBe(true);
  });

  it('streams bounded element text without splitting Unicode', () => {
    const textShape = shape({
      textBody: {
        verticalAnchor: 't',
        paragraphs: [{
          alignment: 'l', marL: 0, marR: 0, indent: 0,
          spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
          bullet: { type: 'inherit' }, defFontSize: null, defColor: null,
          defBold: null, defItalic: null, defFontFamily: null, tabStops: [], eaLnBrk: true,
          runs: [{
            type: 'text', text: '\ud83d\ude00x', bold: null, italic: null, underline: false,
            strikethrough: false, fontSize: null, color: null, fontFamily: null,
          }],
        }],
        defaultFontSize: null, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
      },
    });

    expect(hitTestPptxSlideContext(
      0, slide([textShape]), { x: 10, y: 10 }, { maxTextCharacters: 1 },
    )).toMatchObject({ text: '', truncated: true });
    expect(hitTestPptxSlideContext(
      0, slide([textShape]), { x: 10, y: 10 }, { maxTextCharacters: 2 },
    )).toMatchObject({ text: '\ud83d\ude00', truncated: true });
  });

  it('can apply a smaller on-demand text budget to a retained context', () => {
    const full = hitTestPptxSlideContext(0, slide([shape({
      textBody: {
        verticalAnchor: 't', paragraphs: [{
          alignment: 'l', marL: 0, marR: 0, indent: 0, spaceBefore: null,
          spaceAfter: null, spaceLine: null, lvl: 0, bullet: { type: 'inherit' },
          defFontSize: null, defColor: null, defBold: null, defItalic: null,
          defFontFamily: null, tabStops: [], eaLnBrk: true,
          runs: [{ type: 'text', text: '\ud83d\ude00x', bold: null, italic: null,
            underline: false, strikethrough: false, fontSize: null, color: null,
            fontFamily: null }],
        }], defaultFontSize: null, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
      },
    })]), { x: 10, y: 10 }, { maxTextCharacters: 65_536 })!;

    expect(limitPptxElementContext(full, 1)).toMatchObject({
      text: '', textCharacters: 0, maxTextCharacters: 1,
      truncated: true, truncationReasons: ['text'],
    });
  });

  it('streams chart labels and values into bounded AI-readable text', () => {
    const chart = {
      type: 'chart', x: 0, y: 0, width: 100, height: 50,
      rotation: 0, flipH: false, flipV: false,
      chart: {
        chartType: 'bar', title: 'Revenue', categories: ['Q1', 'Q2'],
        series: [{ name: 'FY26', values: [10, 12] }],
      },
    } as unknown as ChartElement;

    expect(hitTestPptxSlideContext(0, slide([chart]), { x: 10, y: 10 })).toMatchObject({
      elementType: 'chart', seriesCount: 1,
      text: 'Chart type: bar\nTitle: Revenue\nCategories: Q1, Q2\nSeries FY26: 10, 12',
      truncated: false,
    });
  });
});

describe('hitTestPptxElement for a grown table', () => {
  const EMU = 12700;
  const table = {
    type: 'table', x: 0, y: 0, width: 100 * EMU, height: 20 * EMU, rotation: 0, flipH: false, flipV: false,
    cols: [60 * EMU], rows: [{ height: 20 * EMU, cells: [] }],
  } as unknown as Parameters<typeof hitTestPptxElement>[0];
  // A 60pt grid in a 100pt frame grew to 24pt: the strip below the frame is
  // the painted grid's width, the authored frame keeps its own.
  const painted = { height: 24 * EMU, width: 60 * EMU };
  const at = (x: number, y: number) => hitTestPptxElement(table, { x: x * EMU, y: y * EMU }, 0, painted);

  it('adds the painted strip at the grid width only', () => {
    expect(at(50, 22)).toBe(true);
    expect(at(80, 22)).toBe(false);
    expect(at(80, 10)).toBe(true);
    expect(at(50, 25)).toBe(false);
    expect(hitTestPptxElement(table, { x: 50 * EMU, y: 22 * EMU })).toBe(false);
  });

  it('keeps the authored pivot under rotation', () => {
    // Rotated 180° about the authored centre (50, 10): the strip lies above.
    const rotated = { ...table, rotation: 180 } as typeof table;
    expect(hitTestPptxElement(rotated, { x: 50 * EMU, y: -2 * EMU }, 0, painted)).toBe(true);
    expect(hitTestPptxElement(rotated, { x: 20 * EMU, y: -2 * EMU }, 0, painted)).toBe(false);
  });
});

describe('collectPptxSlideElementContexts', () => {
  const titled = (text: string): ShapeElement['textBody'] => ({
    verticalAnchor: 't',
    paragraphs: [{
      alignment: 'l', marL: 0, marR: 0, indent: 0,
      spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
      bullet: { type: 'inherit' }, defFontSize: null, defColor: null,
      defBold: null, defItalic: null, defFontFamily: null, tabStops: [], eaLnBrk: true,
      runs: [{
        type: 'text', text, bold: null, italic: null, underline: false,
        strikethrough: false, fontSize: null, color: null, fontFamily: null,
      }],
    }],
    defaultFontSize: null, defaultBold: null, defaultItalic: null,
    lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
  });

  it('lists every element in paint order, covered ones included, as hit testing reports each', () => {
    const back = shape({ id: '1', name: 'Back', textBody: titled('Background') });
    const front = shape({ id: '2', name: 'Front', geometry: 'roundRect' });
    const target = slide([back, front]);
    const contexts = collectPptxSlideElementContexts(0, target);

    expect(contexts.map(({ elementIndex, shapeId, origin }) => [elementIndex, shapeId, origin]))
      .toEqual([[0, '1', 'master'], [1, '2', 'slide']]);
    // The covered element has no point that hit testing reaches; it is listed
    // with the context hit testing would report for it.
    expect(contexts[0]).toEqual({
      format: 'pptx', kind: 'element', slideIndex: 0, elementIndex: 0,
      origin: 'master', elementType: 'shape', point: { x: 50, y: 25 },
      bounds: { x: 0, y: 0, width: 100, height: 50, rotation: 0, flipH: false, flipV: false },
      shapeId: '1', name: 'Back', geometry: 'rect', text: 'Background', truncated: false,
      truncationReasons: [], textCharacters: 10, maxTextCharacters: 16_384,
    });
    expect(contexts[1]).toEqual(hitTestPptxSlideContext(0, target, contexts[1].point));
    expect(collectPptxSlideElementContexts(0, slide([]))).toEqual([]);
  });

  it('reports rotation and flips in bounds and centres the point on the frame', () => {
    const turned = shape({ x: 25, y: 0, width: 50, height: 100, rotation: 90, flipH: true });
    const [context] = collectPptxSlideElementContexts(3, slide([turned]));
    expect(context).toMatchObject({
      slideIndex: 3,
      point: { x: 50, y: 50 },
      bounds: { x: 25, y: 0, width: 50, height: 100, rotation: 90, flipH: true, flipV: false },
    });
    expect(hitTestPptxSlideContext(3, slide([turned]), context.point)).toEqual(context);
  });

  it('lists the children of a group as separate elements, as hit testing does', () => {
    // The parser flattens p:grpSp: each child is a slide element with its
    // frame in slide coordinates; the group itself is not an element.
    const childA = shape({ id: '11', name: 'Child A', x: 0, width: 40 });
    const childB = shape({ id: '12', name: 'Child B', x: 60, width: 40, rotation: 30 });
    const target = slide([shape({ id: '1' }), childA, childB]);
    const contexts = collectPptxSlideElementContexts(0, target);
    expect(contexts.map(({ shapeId }) => shapeId)).toEqual(['1', '11', '12']);
    expect(contexts[1]).toEqual(hitTestPptxSlideContext(0, target, contexts[1].point));
    expect(contexts[2]).toEqual(hitTestPptxSlideContext(0, target, contexts[2].point));
  });

  it('lists the authored equation branch, never its recovery preview, as hit testing does', () => {
    // A render paints `preview` in place of all three authored shapes only
    // when the equation fails to convert; collection does not convert math.
    const preview = shape({ id: '90', name: 'Preview' });
    const equation = shape({ id: '2', mathFallback: { before: 1, after: 1, elements: [preview] } });
    const target = slide([shape({ id: '1' }), equation, shape({ id: '3' })]);
    const contexts = collectPptxSlideElementContexts(0, target);
    expect(contexts.map(({ shapeId }) => shapeId)).toEqual(['1', '2', '3']);
    expect(contexts[2]).toEqual(hitTestPptxSlideContext(0, target, contexts[2].point));
  });

  it('bounds the text of every context and returns detached results', () => {
    const target = slide([shape({ textBody: titled('\ud83d\ude00x') }), shape({ textBody: titled('abc') })]);
    const contexts = collectPptxSlideElementContexts(0, target, { maxTextCharacters: 1 });
    expect(contexts.map(({ text, truncated, maxTextCharacters }) => [text, truncated, maxTextCharacters]))
      .toEqual([['', true, 1], ['a', true, 1]]);
    expect(structuredClone(contexts)).toEqual(contexts);
    Reflect.set(contexts[0].bounds, 'x', 99);
    expect(target.elements[0].x).toBe(0);
    expect(() => collectPptxSlideElementContexts(0, target, { maxTextCharacters: -1 })).toThrow(RangeError);
  });
});
