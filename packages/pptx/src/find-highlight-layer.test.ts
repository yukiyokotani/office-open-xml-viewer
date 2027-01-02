import { describe, it, expect, vi, afterEach } from 'vitest';
import {
  buildPptxHighlightLayer,
  sliceRects,
  DEFAULT_FIND_HIGHLIGHT,
  DEFAULT_FIND_ACTIVE_HIGHLIGHT,
  type PptxHighlightMatch,
} from './find-highlight-layer.js';
import type { PptxTextRunInfo } from './renderer';

// node env: recording DOM stub (same as text-layer.test.ts). Highlights are
// grouped into one rotated <div> per shape frame; each box sits inside its
// shape div at inShapeX + slice-x.
interface FakeEl {
  tag: string;
  innerHTML: string;
  style: Record<string, string> & { cssText: string };
  children: FakeEl[];
  appendChild(c: FakeEl): void;
}
function makeEl(tag: string): FakeEl {
  const style: Record<string, string> = {};
  const el: FakeEl = {
    tag,
    innerHTML: '',
    children: [],
    style: new Proxy(style as Record<string, string> & { cssText: string }, {
      set(target, prop: string, value: string) {
        if (prop === 'cssText') {
          for (const decl of value.split(';')) {
            const i = decl.indexOf(':');
            if (i > 0) target[decl.slice(0, i).trim()] = decl.slice(i + 1).trim();
          }
          target.cssText = value;
        } else {
          target[prop] = value;
        }
        return true;
      },
    }),
    appendChild(c: FakeEl) {
      this.children.push(c);
    },
  };
  return el;
}
afterEach(() => vi.unstubAllGlobals());

function run(p: Partial<PptxTextRunInfo>): PptxTextRunInfo {
  return {
    text: 'X',
    inShapeX: 0,
    inShapeY: 0,
    w: 10,
    h: 12,
    fontSize: 12,
    font: '12px serif',
    shapeX: 0,
    shapeY: 0,
    shapeW: 100,
    shapeH: 50,
    rotation: 0,
    ...p,
  };
}

const W = 7;
const measureForFont = () => (s: string) => s.length * W;

describe('buildPptxHighlightLayer', () => {
  it('gives a match in a frame without height the height of its line, unclipped', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    // Two lines hanging from a rule: the second begins below the first.
    const runs = [0, 12].map((inShapeY) => run({ inShapeY, shapeY: 200, shapeH: 0 }));
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs,
      runs.map((_, runIndex) => ({ slices: [{ runIndex, start: 0, end: 1 }], active: false })) as PptxHighlightMatch[],
      400, 400, () => (text) => text.length * 10);
    const [frame] = layer.children;
    expect(frame.style).toMatchObject({ top: '48.5%', height: '3%', overflow: 'visible' });
    expect(frame.children.map((box) => [box.style.top, box.style.height])).toEqual([['50%', '100%'], ['150%', '100%']]);
  });

  it('places a box inside the shape div at inShapeX + slice extent', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const runs = [run({ text: 'the quick', inShapeX: 5, inShapeY: 8, h: 16 })];
    const matches: PptxHighlightMatch[] = [
      { slices: [{ runIndex: 0, start: 4, end: 9 }], active: false }, // "quick"
    ];
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs, matches, 960, 540, measureForFont);
    // The overlay container must NOT be pinned to a literal px size — it keeps
    // its `width:100%;height:100%` so it tracks the canvas's actual rendered box.
    expect(layer.style.width ?? '').toBe('');
    expect(layer.style.height ?? '').toBe('');
    // One shape div, containing one box.
    expect(layer.children).toHaveLength(1);
    const shapeDiv = layer.children[0];
    expect(shapeDiv.children).toHaveLength(1);
    const box = shapeDiv.children[0];
    // Box is placed as a PERCENTAGE of the shape frame (shapeW=100, shapeH=50)
    // so it scales with the (percentage-sized, rotatable) group.
    // left = (inShapeX 5 + "the " 28) / 100; top = inShapeY 8 / 50;
    // width = 35 / 100; height = 16 / 50.
    expect(box.style.left).toBe(`${(33 / 100) * 100}%`);
    expect(box.style.top).toBe(`${(8 / 50) * 100}%`);
    expect(box.style.width).toBe(`${(35 / 100) * 100}%`);
    expect(box.style.height).toBe(`${(16 / 50) * 100}%`);
    expect(box.style.background).toBe(DEFAULT_FIND_HIGHLIGHT);
  });

  it('measures each part of a run in its own direction', () => {
    const rects = (text: string, rtl: boolean, part: string) => sliceRects(
      { ...run({ text }), ...(rtl ? { __rtl: true } : {}) }, { start: text.indexOf(part), end: text.indexOf(part) + part.length }, measureForFont,
    ).map(({ x, w }) => [x / W, w / W]);
    expect(rects('\u05d0\u05d1\u05d2', true, '\u05d0')).toEqual([[2, 1]]);
    expect(rects(' ab 12 ', true, 'ab')).toEqual([[1, 2]]);
    expect(rects(' ab 12 ', true, '12')).toEqual([[4, 2]]);
    expect(rects('12 \u05d0\u05d1', true, '12')).toEqual([[3, 2]]);
    expect(rects('\u05d0\u05d1 12', false, '12')).toEqual([[0, 2]]);
    expect(rects('ab \u05d0\u05d1 cd', false, '\u05d0')).toEqual([[4, 1]]);
    // In reading order: a letter with the space after it, then a part of the number.
    expect(rects('\u05d0\u05d1 12', true, '\u05d1 1')).toEqual([[2, 2], [0, 1]]);
    expect(rects('ab \u05d0\u05d1 cd', false, 'ab \u05d0\u05d1 cd')).toEqual([[0, 8]]);
  });

  it('applies the shape rotation to the group div', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const runs = [run({ text: 'abc', rotation: 30, textBodyRotation: 90 })];
    const matches: PptxHighlightMatch[] = [
      { slices: [{ runIndex: 0, start: 0, end: 3 }], active: true },
    ];
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs, matches, 100, 100, measureForFont);
    const shapeDiv = layer.children[0];
    expect(shapeDiv.style.transform).toBe('rotate(120deg)'); // 30 + 90
    expect(shapeDiv.children[0].style.background).toBe(DEFAULT_FIND_ACTIVE_HIGHLIGHT);
  });

  it("paints a match in its term's colour, but the active match in the active colour", () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const runs = [run({ text: 'abc def' })];
    const matches: PptxHighlightMatch[] = [
      { slices: [{ runIndex: 0, start: 0, end: 3 }], active: false, color: 'rgba(255, 0, 0, 0.4)' },
      { slices: [{ runIndex: 0, start: 4, end: 7 }], active: true, color: 'rgba(255, 0, 0, 0.4)' },
    ];
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs, matches, 100, 100, measureForFont);
    const boxes = layer.children[0].children;
    expect(boxes.map((box) => box.style.background)).toEqual(['rgba(255, 0, 0, 0.4)', DEFAULT_FIND_ACTIVE_HIGHLIGHT]);
  });

  it('takes no further declarations from a colour', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const color = 'red;position:fixed;inset:0';
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, [run({ text: 'abc' })],
      [false, true].map((active) => ({ slices: [{ runIndex: 0, start: 0, end: 3 }], active, color })),
      100, 100, measureForFont, { active: color });
    for (const box of layer.children[0].children) expect([box.style.position, box.style.inset]).toEqual(['absolute', undefined]);
  });

  it('composes frame flips with shape and text-body rotation', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const runs = [run({
      text: 'abc', rotation: 30, textBodyRotation: 90, shapeFlipH: true,
    })];
    const matches: PptxHighlightMatch[] = [
      { slices: [{ runIndex: 0, start: 0, end: 3 }], active: false },
    ];

    buildPptxHighlightLayer(
      layer as unknown as HTMLDivElement,
      runs,
      matches,
      100,
      100,
      measureForFont,
    );

    expect(layer.children[0].style.transform).toBe(
      'rotate(30deg) scale(-1, 1) rotate(90deg)',
    );
  });

  it('groups boxes from the same shape under one div', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const runs = [
      run({ text: 'a', shapeX: 10, shapeY: 20 }),
      run({ text: 'b', shapeX: 10, shapeY: 20 }),
    ];
    const matches: PptxHighlightMatch[] = [
      { slices: [{ runIndex: 0, start: 0, end: 1 }], active: false },
      { slices: [{ runIndex: 1, start: 0, end: 1 }], active: false },
    ];
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs, matches, 100, 100, measureForFont);
    expect(layer.children).toHaveLength(1); // one shape group
    expect(layer.children[0].children).toHaveLength(2); // two boxes
  });

  it('clears the layer on rebuild', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    layer.innerHTML = 'STALE';
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, [], [], 100, 100, measureForFont);
    expect(layer.innerHTML).toBe('');
    expect(layer.children).toHaveLength(0);
  });
});


describe('physical table-cell horizontal clipping in find highlights', () => {
  // The renderer clips neither the text of a shape nor that of a vertical cell.
  it('clips no box at the frame of a flat shape or of turned text', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const runs = [run({ shapeH: 2 }), run({ textBodyRotation: 90, tableCell: { row: 0, column: 0 } })];
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs,
      runs.map((_, runIndex) => ({ slices: [{ runIndex, start: 0, end: 1 }], active: false })),
      720, 540, () => (s) => s.length * 10);
    expect(layer.children.map((frame) => frame.style.overflow)).toEqual(['visible', 'visible']);
  });

  it('gives upright digits their advance and shares the line between the two', () => {
    vi.stubGlobal('document', { createElement: (t: string) => makeEl(t) });
    const layer = makeEl('div');
    const digits = { ...run({ text: '12', inShapeX: 20, inShapeY: 10, w: 40, h: 30, shapeW: 100, shapeH: 100 }), __upright: true };
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, [digits],
      [[0, 2], [0, 1], [1, 2]].map(([start, end]) => ({ slices: [{ runIndex: 0, start, end }], active: false })),
      720, 540, () => (s) => s.length * 10);
    // The first digit stands left on the slide, which is below in turned text.
    expect(layer.children[0].children.map(({ style }) => [style.left, style.width, style.top, style.height])).toEqual([
      ['20%', '40%', '10%', '30%'], ['20%', '40%', '25%', '15%'], ['20%', '40%', '10%', '15%'],
    ]);
  });

  it('clips the cell x axis inside the frame transform and preserves vertical overflow', () => {
    vi.stubGlobal('document', { createElement: makeEl });
    const layer = makeEl('div');
    const runs = [run({ text: 'AAAAAAAA', shapeW: 60, shapeH: 80,
      cellHorzOverflow: 'clip', rotation: 30, shapeFlipH: true })];
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs,
      [{ slices: [{ runIndex: 0, start: 0, end: 8 }], active: true }],
      720, 540, measureForFont);
    const frame = layer.children[0];
    expect(frame.style.overflowX).toBe('clip');
    expect(frame.style.overflowY).toBe('visible');
    expect(frame.style.transform).toBe('rotate(30deg) scale(-1, 1)');
    expect(frame.children[0].style.width).toBe(`${56 / 60 * 100}%`);
  });

  it('separates clip and overflow cells even when their frame geometry matches', () => {
    vi.stubGlobal('document', { createElement: makeEl });
    const layer = makeEl('div');
    const runs = [run({ cellHorzOverflow: 'clip' }), run({ cellHorzOverflow: 'overflow' })];
    buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs,
      [{ slices: [{ runIndex: 0, start: 0, end: 1 }, { runIndex: 1, start: 0, end: 1 }], active: false }],
      720, 540, measureForFont);
    expect(layer.children).toHaveLength(2);
    expect(layer.children[0].style.overflowX).toBe('clip');
    expect(layer.children[1].style.overflow).toBe('visible');
  });
});
