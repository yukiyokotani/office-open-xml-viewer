import { describe, expect, it } from 'vitest';
import { renderTextBody } from './renderer.js';
import type { Paragraph, TextBody } from './types';

// PowerPoint's PDFs of paragraphs in 176 pt text boxes. Every glyph is 10 px
// wide and one point is one pixel here, so the positions follow from the rule
// alone: where a line starts, which spaces it counts, and where its tabs stop.

const PT = 12700;
const BOX = 200;

function paint(para: Partial<Paragraph> & { text: string | object[] }, body: Partial<TextBody> = {}, rc = {}, height = 100) {
  const drawn: { text: string; x: number; y: number; shadowBlur?: number }[] = [];
  let font = '';
  const ctx = {
    get font() { return font; }, set font(v: string) { font = v; },
    fillStyle: '', strokeStyle: '', lineWidth: 1, direction: 'ltr', textAlign: 'left', globalAlpha: 1,
    measureText: (s: string) => ({
      width: [...s].length * 10, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    }),
    fillText: (text: string, x: number, y: number) => {
      if (text.trim()) drawn.push({ text, x: Math.round(x * 100) / 100, y: Math.round(y * 100) / 100,
        ...(ctx.shadowBlur ? { shadowBlur: ctx.shadowBlur } : {}) });
    },
    save() {}, restore() {}, translate() {}, rotate() {}, scale() {}, beginPath() {}, moveTo() {}, lineTo() {},
    stroke() {}, fill() {}, clip() {}, rect() {}, fillRect() {}, setLineDash() {}, closePath() {},
  } as unknown as CanvasRenderingContext2D;
  const { text, marL = 0, marR = 0, indent = 0, ...rest } = para;
  const runs = typeof text === 'string' ? [{ text }] : text;
  const paragraph = {
    alignment: 'l', marL: marL * PT, marR: marR * PT, indent: indent * PT, lvl: 0,
    spaceBefore: null, spaceAfter: null, spaceLine: null, bullet: { type: 'none' },
    defFontSize: null, defColor: null, defBold: null, defItalic: null, defFontFamily: null, tabStops: [],
    runs: runs.map((run) => 'text' in run
      ? { type: 'text', bold: null, italic: null, underline: false, strikethrough: false, fontSize: 10,
          color: '000000', fontFamily: 'Test', ...run }
      : run),
    ...rest,
  } as unknown as Paragraph;
  renderTextBody(ctx, {
    verticalAnchor: 't', paragraphs: [paragraph], defaultFontSize: 10, defaultBold: null, defaultItalic: null,
    lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none', ...body,
  } as unknown as TextBody, 0, 0, BOX, height, 1 / PT, null, 0, false, false, '#000000', undefined, {
    themeMajorFont: null, themeMinorFont: null, dpr: 1, loneTabAtLeftStop: true, ...rc,
  });
  return drawn;
}
const xs = (drawn: { text: string; x: number }[]) => drawn.map(({ text, x }) => [text.trimEnd(), x]);
const char = { type: 'char', char: '*', color: null, sizePct: null, fontFamily: null } as const;
const number = { type: 'autoNum', numType: 'arabicPeriod', startAt: 100, color: null } as const; // "100." = 40

describe('first line of a list paragraph (a:pPr marL and indent, §21.1.2.2.7)', () => {
  it.each([
    // marker hangs, text at marL
    [char, 40, -40, 0, 40], [char, 60, -40, 20, 60],
    // the marker never starts before the text edge, and keeps its gutter
    [char, 0, -40, 0, 40], [char, 20, -40, 0, 40],
    // a positive indent moves the text and not the marker
    [char, 20, 30, 20, 50],
    // the text follows a marker wider than the gutter
    [number, 20, -20, 0, 40], [char, 0, 0, 0, 10],
  ])('%o marL %i indent %i: marker at %i, text at %i', (bullet, marL, indent, marker, text) => {
    expect(paint({ text: 'ab', bullet, marL, indent }).map(({ x }) => x)).toEqual([marker, text]);
  });

  it('wraps the first line at the room its marker leaves', () => {
    // 200 - 40 leaves 16 glyphs; the continuation line starts at marL.
    expect(xs(paint({ text: 'aaaaaaaa bbbbbbb cc', bullet: number, marL: 20, indent: -20 })))
      .toEqual([['100.', 0], ['aaaaaaaa bbbbbbb', 40], ['cc', 20]]);
    expect(xs(paint({ text: 'aaaaaaaa bbbbbbbb cc', bullet: number, marL: 20, indent: -20 })))
      .toEqual([['100.', 0], ['aaaaaaaa', 40], ['bbbbbbbb cc', 20]]);
  });

  it.each([['ctr', 75, 95], ['r', 150, 170]] as const)('keeps the marker beside %s text', (alignment, marker, text) => {
    expect(xs(paint({ text: 'abc', bullet: char, marL: 20, indent: -20, alignment })))
      .toEqual([['*', marker], ['abc', text]]);
  });

  it('measures the margins and the gutter of an rtl paragraph from the right', () => {
    const rtl = { rtl: true, alignment: 'r' as const, text: 'abc' };
    expect(xs(paint({ ...rtl, marL: 40 }))).toEqual([['abc', 130]]);
    expect(xs(paint({ ...rtl, marL: 40, marR: 20, alignment: 'l' }))).toEqual([['abc', 20]]);
    expect(xs(paint({ ...rtl, indent: 30 }))).toEqual([['abc', 140]]);
    expect(xs(paint({ ...rtl, marL: 40, indent: -40, bullet: char }))).toEqual([['*', 190], ['abc', 130]]);
  });
});

describe('spaces that end an aligned line', () => {
  it('hang past the edge at a wrap, before a line break and at the paragraph end', () => {
    const text = [{ text: 'aaaa bbbb   cccccccccccc  ' }, { type: 'break' }, { text: 'dd   ' }];
    expect(xs(paint({ text, alignment: 'ctr' }))).toEqual([['aaaa bbbb', 55], ['cccccccccccc', 40], ['dd', 90]]);
    expect(xs(paint({ text, alignment: 'r' }))).toEqual([['aaaa bbbb', 110], ['cccccccccccc', 80], ['dd', 180]]);
  });

  it('leave the last glyph of a justified line on the edge', () => {
    const line = paint({ text: 'aaaa bbbb cccccc dddddddddd', alignment: 'just' }).filter(({ y }, _, all) => y === all[0].y);
    const last = line.at(-1)!;
    expect(last.x + last.text.trimEnd().length * 10).toBe(BOX);
  });

  it('count when they are no-break spaces, or the body does not wrap', () => {
    expect(xs(paint({ text: 'ab\u00a0\u00a0', alignment: 'r' }))[0][1]).toBe(160);
    expect(xs(paint({ text: 'ab  ', alignment: 'r' }, { wrap: 'none' }))).toEqual([['ab', 160]]);
    expect(xs(paint({ text: 'ab  ', alignment: 'ctr' }, { wrap: 'none' }))).toEqual([['ab', 80]]);
  });

  it('count before a line break in a source with its own row rule', () => {
    const text = [{ text: 'ab  ' }, { type: 'break' }, { text: 'cd' }];
    expect(xs(paint({ text, alignment: 'r' }, {}, { tableRowHeightRule: 'fixedUnlessSlack' })))
      .toEqual([['ab', 160], ['cd', 180]]);
  });
});

describe('letter spacing after the last glyph of an aligned line (rPr@spc, §21.1.2.3.9)', () => {
  // 'aaaa bbbb' is 9 glyphs and 8 spaces of 5: 130. 'cccccccccccc' is 175, 'dd' 25.
  const spaced = (text: string) => ({ text, letterSpacing: 5 });
  const text = [spaced('aaaa bbbb cccccccccccc')];
  // Glyphs are painted one by one here: the first of each line.
  const starts = (drawn: { x: number; y: number }[]) =>
    drawn.filter(({ y }, i) => y !== drawn[i - 1]?.y).map(({ x }) => x);
  it('moves the line off the edge at a wrap and at the paragraph end', () => {
    expect(starts(paint({ text, alignment: 'r' }))).toEqual([65, 20]);
    expect(starts(paint({ text, alignment: 'ctr' }))).toEqual([32.5, 10]);
    expect(starts(paint({ text, alignment: 'l' }))).toEqual([0, 0]);
  });

  it('takes the spacing of the run that ends the line', () => {
    expect(xs(paint({ text: [spaced('ab'), { text: 'cd' }], alignment: 'r' })).at(-1)).toEqual(['cd', 180]);
  });

  // PowerPoint's PDF: a right-aligned 'H' of 13 pt with 6 pt spacing in 16 pt.
  it('does not push a right-aligned line past the left edge of a wrapping body', () => {
    const word = [spaced('a'.repeat(13))]; // 190 without the last spacing, 195 with it
    const x = (alignment: Paragraph['alignment'], rIns: number, body = {}) =>
      starts(paint({ text: word, alignment }, { rIns: rIns * PT, ...body }))[0];
    expect(x('r', 0)).toBe(5);
    expect(x('r', 8)).toBe(0);
    expect(x('ctr', 8)).toBe(-1.5);
    expect(x('r', 8, { wrap: 'none' })).toBe(-3);
  });

  it('counts at a wrap only in a source with its own row rule', () => {
    expect(starts(paint({ text, alignment: 'r' }, {}, { tableRowHeightRule: 'fixedUnlessSlack' }))).toEqual([65, 25]);
  });
});

// PowerPoint's PDF: 'W' of 17 pt in a box of 10 pt, 'HH' after a marker in 30 pt
// with a hanging indent of 20 pt, 'H' behind a left margin of 30 pt in 20 pt.
describe('a line wider than its region', () => {
  const at = (para: object, width: number, body = {}) =>
    paint({ text: 'a', ...para }, { rIns: (200 - width) * PT, ...body }).map(({ x }) => x);
  it.each([['l', 0, 0], ['ctr', -2, -2], ['r', 0, -4]] as const)('aligned %s', (alignment, wraps, free) => {
    expect(at({ alignment }, 6)).toEqual([wraps]);
    expect(at({ alignment }, 6, { wrap: 'none' })).toEqual([free]);
  });

  it('keeps a list marker of a right-aligned one inside as well', () => {
    const list = { marL: 50, indent: -50, bullet: number };
    expect(at({ ...list, alignment: 'r' }, 56)).toEqual([0, 50]);
    expect(at({ ...list, alignment: 'ctr' }, 56)).toEqual([-2, 48]);
    expect(at({ ...list, alignment: 'r' }, 56, { wrap: 'none' })).toEqual([-4, 46]);
  });

  it('starts at a left margin past the box when right-aligned', () => {
    expect(at({ marL: 30, alignment: 'r' }, 20)).toEqual([30]);
    expect(at({ marL: 30, alignment: 'r' }, 20, { wrap: 'none' })).toEqual([10]);
  });
});

describe('tab stops beside a:tabLst (§21.1.2.2.13)', () => {
  const stop = (pos: number, algn: string) => ({ pos: pos * PT, algn });
  it('stops at marL as well', () => {
    expect(xs(paint({ text: 'a\tb\tc', marL: 50, indent: -50, tabStops: [stop(30, 'l'), stop(120, 'l')] })))
      .toEqual([['a', 0], ['b', 30], ['c', 50]]);
  });

  it('starts from the text of a list paragraph', () => {
    expect(xs(paint({ text: 'a\tb', marL: 20, indent: -20, bullet: number, tabStops: [stop(30, 'l'), stop(90, 'l')] })))
      .toEqual([['100.', 0], ['a', 40], ['b', 90]]);
  });

  it('keeps the physical side of an authored stop in an rtl paragraph', () => {
    const rtl = { rtl: true, alignment: 'r' as const, text: 'a\tbb' };
    // The stop is 100 px from the right edge: x = 100.
    expect(xs(paint({ ...rtl, tabStops: [stop(100, 'l')] }))).toContainEqual(['bb', 100]);
    expect(xs(paint({ ...rtl, tabStops: [stop(100, 'r')] }))).toContainEqual(['bb', 80]);
  });
});

describe('insets larger than the box', () => {
  it.each(['t', 'ctr', 'b'])('put %s-anchored text at the middle of the crossed edges', (verticalAnchor) => {
    const at = (tIns: number, bIns: number) =>
      paint({ text: 'ab' }, { verticalAnchor, tIns: tIns * PT, bIns: bIns * PT })[0].y;
    // Both pairs cross at 60: (90 + 100 - 70) / 2 and (100 + 100 - 80) / 2.
    expect(at(90, 70)).toBe(at(100, 80));
    expect(at(90, 70) - at(80, 80)).toBeCloseTo(10, 5);
  });

  it.each(['none', 'sp'])('anchor the text there in a box of no height (autofit %s)', (autoFit) => {
    const at = (verticalAnchor: string, tIns: number, bIns: number) =>
      paint({ text: 'ab' }, { verticalAnchor, autoFit, tIns: tIns * PT, bIns: bIns * PT }, {}, 0)[0].y;
    for (const anchor of ['t', 'ctr', 'b']) {
      expect(at(anchor, 0, 0) - at(anchor, 10, 10)).toBeCloseTo(0, 5);
      expect(at(anchor, 0, 0) - at(anchor, 4, 30)).toBeCloseTo(13, 5);
    }
    // One line hangs from the edge, is centred on it or stands on it.
    const line = at('t', 0, 0) - at('b', 0, 0);
    expect(line).toBeGreaterThan(10);
    expect(at('t', 0, 0) - at('ctr', 0, 0)).toBeCloseTo(line / 2, 5);
  });

  it('start the text there for every alignment', () => {
    const at = (alignment: Paragraph['alignment']) =>
      paint({ text: 'ab', alignment }, { wrap: 'none', lIns: 150 * PT, rIns: 90 * PT })[0].x;
    expect([at('l'), at('ctr'), at('r')]).toEqual([130, 120, 110]);
  });
});

it('ends the blur of a run shadow at its blurRad (§20.1.8.45)', () => {
  // Three deviations reach 6 pt and Canvas shadowBlur is two of them.
  const shadow = { color: '000000', alpha: 1, blur: 6 * PT, dist: 0, dir: 0 };
  const blur = (dpr: number) => paint({ text: [{ text: 'ab', shadow }] }, {}, { dpr }).map(({ shadowBlur }) => shadowBlur);
  expect(blur(1)).toEqual([4]);
  expect(blur(2)).toEqual([8]); // device pixels
});
