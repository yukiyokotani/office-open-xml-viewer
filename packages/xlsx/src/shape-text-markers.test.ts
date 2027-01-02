import { describe, expect, it } from 'vitest';
import { drawShapeText } from './render/shape-text.js';
import type { ShapeParagraph, ShapeText, ShapeTextRun } from './types.js';

const PX = 9525;
const run = (text: string, more = {}): ShapeTextRun => ({ type: 'text', text, size: 7.5, bold: false, italic: false, ...more });

/** Every glyph is as wide as its em: 10 px for text of 7.5 pt. */
function paint(paragraphs: (Partial<ShapeParagraph> & Pick<ShapeParagraph, 'runs'>)[], width = 300) {
  const calls: { text: string; x: number; y: number; font: string; color: string; dir: string }[] = [];
  const px = (font: string) => Number(/([\d.]+)px/u.exec(font)?.[1] ?? 0);
  const ctx = {
    font: '', direction: 'inherit', textAlign: 'start', textBaseline: 'alphabetic', fillStyle: '',
    measureText(text: string) {
      return { width: [...text.replace(/\u200E/gu, '')].length * px(this.font), actualBoundingBoxAscent: px(this.font) * 0.8 };
    },
    fillText(text: string, x: number, y: number) {
      calls.push({ text, x: Math.round(x * 100) / 100, y, font: this.font, color: String(this.fillStyle), dir: this.direction });
    },
    save() {}, restore() {},
  };
  drawShapeText(ctx as unknown as CanvasRenderingContext2D, {
    anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
    paragraphs: paragraphs.map((p) => ({ align: 'l', ...p })),
  } as ShapeText, width, 900, 1);
  return calls;
}
const char = (more = {}) => ({ type: 'char' as const, char: '\u2022', color: null, sizePct: null, fontFamily: null, ...more });
const number = (more = {}) => ({ type: 'autoNum' as const, numType: 'arabicPeriod', startAt: null, color: null, ...more });
const H = { marL: 40 * PX, indent: -40 * PX };

// The expected places, looks and numbers are those of Excel's PDFs.
describe('list markers of shape text', () => {
  it('stands at the indent, the text at the margin or behind a wide marker', () => {
    const calls = paint([
      { ...H, bullet: char(), runs: [run('ab cd')] },
      { marL: 10 * PX, indent: -10 * PX, bullet: number({ startAt: 1000 }), runs: [run('x')] },
    ], 70);
    expect(calls.map(({ text, x }) => [text, x])).toEqual([
      ['ab ', 40], ['\u2022', 0], ['cd', 40], ['x', 50], ['1000.', 0],
    ]);
  });

  it('takes the look of the first run unless it states its own, a bullet not its weight', () => {
    const look = (bullet: ShapeParagraph['bullet']) => {
      const marker = paint([{ ...H, bullet, runs: [run('ab', { bold: true, italic: true, color: '#C00000', fontFace: 'Arial' })] }])[1];
      return [marker.font.split(',')[0], marker.color];
    };
    expect(look(char())).toEqual([expect.stringMatching(/^10px .*Arial/u), '#C00000']);
    expect(look(char({ sizePct: 150, color: '#00B050' }))).toEqual([expect.stringMatching(/^15px /u), '#00B050']);
    expect(look(number({ sizePts: 6, fontFamily: 'Georgia' }))).toEqual([expect.stringMatching(/^italic bold 8px .*Georgia/u), '#C00000']);
  });

  it('leads the fallbacks with the region of the charset of the face, for the text and an inherited marker', () => {
    const families = (fontCharset?: number, more = {}) =>
      paint([{ ...H, bullet: char(more), runs: [run('\u76f4', { fontFace: 'SimSun', fontCharset })] }])
        .map(({ font }) => /"Noto Sans (?:SC|TC|JP)"/u.exec(font)?.[0]);
    expect(families(-122)).toEqual(['"Noto Sans SC"', '"Noto Sans SC"']);
    expect(families(-120)).toEqual(['"Noto Sans TC"', '"Noto Sans TC"']);
    // The marker's own face has no such record.
    expect(families(-122, { fontFamily: 'Georgia' })[1]).not.toBe('"Noto Sans SC"');
  });

  it('moves with a positive indent, the text directly behind it', () => {
    const calls = paint([{ marL: 20 * PX, indent: 10 * PX, bullet: char(), runs: [run('ab cd')] }], 60);
    expect(calls.map(({ text, x }) => [text.trim(), x])).toEqual([['ab', 40], ['\u2022', 30], ['cd', 20]]);
  });

  it('does not raise the line', () => {
    const y = (sizePct: number) => paint([{ ...H, bullet: char({ sizePct }), runs: [run('a')] }, { runs: [run('b')] }]).at(-1)!.y;
    expect(y(300)).toBe(y(100));
  });

  it('counts each level, and starts anew after another list or a plain paragraph', () => {
    const labels = (...paragraphs: Parameters<typeof paint>[0]) =>
      paint(paragraphs).map(({ text }) => text).filter((text) => text !== 'x' && text !== '');
    const item = (more = {}, text = 'x') => ({ bullet: number(more), runs: [run(text)] });
    expect(labels(item(), item({}, ''), item(), item({ lvl: 1 }), item({ lvl: 1 }), item(), item({ lvl: 1 })))
      .toEqual(['1.', '2.', '1.', '2.', '3.', '1.']);
    expect(labels(item(), { runs: [run('x')] }, item(), { bullet: char(), runs: [run('x')] }, item(),
      item({ numType: 'alphaLcParenR' }), item({ startAt: 5 }), item({ startAt: 5 })))
      .toEqual(['1.', '1.', '\u2022', '1.', 'a)', '5.', '6.']);
    // A bullet or a plain paragraph of a deeper level does not end the list.
    expect(labels(item(), item({ lvl: 1 }), { bullet: char({ lvl: 1 }), runs: [run('x')] }, item({ lvl: 1 }), item(),
      { bullet: { type: 'none', lvl: 1 }, runs: [run('x')] }, item()))
      .toEqual(['1.', '1.', '\u2022', '1.', '2.', '3.']);
  });

  it('stands at the right of a right-to-left paragraph', () => {
    const calls = paint([{ ...H, align: 'r', rtl: true, bullet: number(), runs: [run('\u05d0\u05d1')] }]);
    expect(calls.map(({ text, x, dir }) => [text, x, dir])).toEqual([['\u05d0\u05d1', 240, 'rtl'], ['1.', 280, 'rtl']]);
  });
});

describe('a number before Latin text in a right-to-left paragraph', () => {
  const order = (...texts: string[]) => paint([{ align: 'r', rtl: true, runs: texts.map((t, i) => run(t, { bold: i % 2 === 1 })) }])
    .sort((a, b) => a.x - b.x).map((call) => call.text.replace(/\u200E/gu, '')).join('|');

  it('reads with the Latin text, also across runs', () => {
    expect(order('\u05d0 12 abc')).toBe('12 abc|\u05d0 ');
    expect(order('\u05d0 12', ' abc')).toBe('12| abc|\u05d0 ');
    expect(order('\u05d0 12 \u05d1')).toBe(' \u05d1|12|\u05d0 ');
    expect(order('\u05d0 $12 abc')).toBe('$12 abc|\u05d0 ');
    expect(order('\u05d0 abc 12')).toBe('abc 12|\u05d0 ');
  });
});
