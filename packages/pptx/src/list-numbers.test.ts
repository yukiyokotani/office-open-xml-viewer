import { describe, expect, it } from 'vitest';
import { renderTable, renderTextBody } from './renderer.js';
import type { Paragraph, TableElement, TextBody } from './types';

// Where the numbers of a list go on and where they begin anew, as painted.
// The order of the cases is that of PowerPoint's PDF of the numbering control.

const PT = 12700;

function recorder() {
  const drawn: { text: string; x: number }[] = [];
  const state: Record<string, unknown> = {
    canvas: { width: 1000, height: 1000 }, globalAlpha: 1, lineWidth: 1, direction: 'ltr',
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
    measureText: (text: string) => ({
      width: [...text].length * 5, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    }),
    fillText: (text: string, x: number) => { if (text.trim()) drawn.push({ text, x }); },
  };
  const ctx = new Proxy(state, { get: (target, key) => (key in target ? target[key as string] : () => {}) });
  return { ctx: ctx as unknown as CanvasRenderingContext2D, drawn };
}

type Item = [lvl: number, marker: 'one' | 'dot' | 'plain' | { numType?: string; startAt?: number }];
const bullet = (marker: Item[1]) => marker === 'plain' ? { type: 'none' }
  : marker === 'dot' ? { type: 'char', char: '•', color: null, sizePct: null, fontFamily: null }
  : { type: 'autoNum', numType: 'arabicPeriod', startAt: null, color: null, ...(marker === 'one' ? {} : marker) };
const body = (items: Item[], more: object = {}) => ({
  verticalAnchor: 't', defaultFontSize: 10, defaultBold: null, defaultItalic: null,
  lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
  paragraphs: items.map(([lvl, marker]) => ({
    alignment: 'l', marL: 40 * PT, marR: 0, indent: -40 * PT, lvl, spaceBefore: null, spaceAfter: null, spaceLine: null,
    bullet: bullet(marker), tabStops: [], runs: [{ type: 'text', text: 'x', fontSize: 10, fontFamily: 'Test' }],
  } as unknown as Paragraph)),
  ...more,
}) as unknown as TextBody;
const paint = (ctx: CanvasRenderingContext2D, text: TextBody, height = 400) =>
  renderTextBody(ctx, text, 0, 0, 400, height, 1 / PT, null, 0, false, false, '#000000');
const markers = (drawn: { text: string }[]) => drawn.map(({ text }) => text.trim()).filter((text) => text !== 'x');

describe('list numbers of a slide', () => {
  it.each<[string, Item[], string[]]>([
    ['go on after an indented bullet or plain paragraph', [[0, 'one'], [1, 'dot'], [0, 'one'], [1, 'plain'], [0, 'one']],
      ['1.', '•', '2.', '3.']],
    ['begin anew after one of their own level', [[0, 'one'], [0, 'dot'], [0, 'one'], [0, 'plain'], [0, 'one']],
      ['1.', '•', '1.', '1.']],
    ['begin anew on a second visit to a level', [[0, 'one'], [1, 'one'], [1, 'one'], [0, 'one'], [1, 'one']],
      ['1.', '1.', '2.', '2.', '1.']],
    ['begin anew on another scheme or start',
      [[0, 'one'], [0, { numType: 'alphaLcParenR' }], [0, 'one'], [0, { startAt: 5 }], [0, { startAt: 5 }], [0, 'one']],
      ['1.', 'a)', '1.', '5.', '6.', '1.']],
  ])('%s', (_, items, expected) => {
    const { ctx, drawn } = recorder();
    paint(ctx, body(items));
    expect(markers(drawn)).toEqual(expected);
  });

  it('go on from one text column to the next', () => {
    const { ctx, drawn } = recorder();
    paint(ctx, body([[0, 'one'], [1, 'dot'], [0, 'one'], [0, 'one'], [0, 'one'], [0, 'one']], { numCol: 2 }), 40);
    expect(markers(drawn)).toEqual(['1.', '•', '2.', '3.', '4.', '5.']);
    // The numbers stand in both columns.
    expect(new Set(drawn.filter(({ text }) => /\d/.test(text)).map(({ x }) => x)).size).toBe(2);
  });

  it('belong to one shape or placeholder', () => {
    const { ctx, drawn } = recorder();
    for (let shape = 0; shape < 2; shape++) paint(ctx, body([[0, 'one'], [0, 'one']]));
    expect(markers(drawn)).toEqual(['1.', '2.', '1.', '2.']);
  });

  it('belong to one table cell', () => {
    const { ctx, drawn } = recorder();
    const cell = () => ({ textBody: body([[0, 'one'], [1, 'dot'], [0, 'one']]), fill: null,
      borderL: null, borderR: null, borderT: null, borderB: null, gridSpan: 1, rowSpan: 1, hMerge: false, vMerge: false });
    renderTable(ctx, { type: 'table', x: 0, y: 0, width: 400 * PT, height: 60 * PT, cols: [200 * PT, 200 * PT],
      rows: [{ height: 60 * PT, cells: [cell(), cell()] }] } as unknown as TableElement, 1 / PT);
    expect(markers(drawn)).toEqual(['1.', '•', '2.', '1.', '•', '2.']);
  });

  it('leave numbers that a file states as characters alone', () => {
    const { ctx, drawn } = recorder();
    const stated = body([[0, 'dot'], [1, 'dot'], [0, 'dot']]);
    stated.paragraphs.forEach((para, i) => Object.assign(para.bullet, { char: ['4.', 'b)', '9.'][i] }));
    paint(ctx, stated);
    expect(markers(drawn)).toEqual(['4.', 'b)', '9.']);
  });
});
