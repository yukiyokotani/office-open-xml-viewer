import { describe, it, expect } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';
import { SegmentQueue } from './line-breaker/segment-queue.js';

// A word whose runs (formatting seams) together are wider than the line is
// broken between graphemes at the line edge, as a single-run word is: a seam
// offers no break, but the word has none left to offer either.

/** Stub glyph advance: every character 0.5 em (10 pt at 20 pt), plus
 * `kerning[pair]` px for each kerned pair in the measured text. */
let kerning: Record<string, number> = {};

/** Queued segments read for input size 4n over those for n: about 4 when
 * lookahead is linear in the word, 16 when every line reads its rest. The
 * paragraph stays on one page: pagination lays out a paragraph's rest again
 * on each page it reaches, for every paragraph alike. */
function measuredGrowth(layout: (n: number) => void, n: number): number {
  const saved = section;
  section = { ...section, pageHeight: 1_000_000 };
  let visits = 0;
  const iterator = SegmentQueue.prototype[Symbol.iterator];
  SegmentQueue.prototype[Symbol.iterator] = function* counted(this: SegmentQueue) {
    for (const item of iterator.call(this)) { visits += 1; yield item; }
  };
  try {
    layout(n);
    const small = visits;
    visits = 0;
    layout(n * 4);
    return visits / small;
  } finally {
    SegmentQueue.prototype[Symbol.iterator] = iterator;
    section = saved;
  }
}
function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p * 0.5
          + Object.entries(kerning).reduce((sum, [pair, px]) => sum + (s.split(pair).length - 1) * px, 0),
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

// A 200 pt band: twenty characters per line.
let section: SectionProps = {
  pageWidth: 240, pageHeight: 4000,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

function lines(runs: readonly (string | Record<string, unknown>)[], pageWidth = 240,
  paragraphProps: Partial<DocParagraph> = {}, compatibilityMode?: number): string[] {
  const paragraph: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
    ...paragraphProps,
    runs: runs.map((run, index) => ({
      ...(typeof run === 'string' ? { text: run } : run), type: 'text', bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null,
    })) as DocParagraph['runs'],
  };
  const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement], { ...section, pageWidth }, makeCtx(),
    {}, compatibilityMode === undefined ? undefined : { compatibilityMode } as never);
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) => {
    if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
    return node.lines.map((line: LineLayout) => line.placements
      .filter((p): p is TextPlacement => p.kind === 'text').map((p) => p.text).join(''));
  }));
}

const visible = (line: string) => line.replace(/ +$/u, '');
const widest = (result: readonly string[]) => Math.max(...result.map((line) => visible(line).length));

describe('words of several runs wider than the line', () => {
  // A 80 pt band: eight characters per line.
  const narrow = 120;

  it('breaks a word that does not lead its line between graphemes', () => {
    const result = lines(['xx inter', 'con', 'nectedness', 'ofthings'], narrow);
    expect(result.join('')).toBe('xx interconnectednessofthings');
    expect(widest(result)).toBeLessThanOrEqual(8);
    expect(result[0]).toBe('xx ');
  });

  it('breaks a word that leads its line at an exact seam', () => {
    expect(lines(['abcdefgh', 'ij'], narrow)).toEqual(['abcdefgh', 'ij']);
  });

  it('breaks a one-grapheme follower onto the next line', () => {
    expect(lines(['abcdefgh', 'i', 'j'], narrow)).toEqual(['abcdefgh', 'ij']);
  });

  it('takes no grapheme the remaining band cannot hold', () => {
    // An 85 pt band: half a character is left after eight.
    const result = lines(['abcdefgh', 'ij'], 125);
    expect(result).toEqual(['abcdefgh', 'ij']);
  });

  it('keeps a word of several runs that fits its line whole', () => {
    expect(lines(['xx ab', 'cd', 'ef'], narrow)).toEqual(['xx ', 'abcdef']);
  });

  it('still breaks at a hyphen inside the word', () => {
    const result = lines(['an e', 'l', 'ectromagnetically-i', 'ntercon', 'nected'], narrow);
    expect(result.join('')).toBe('an electromagnetically-interconnected');
    expect(widest(result)).toBeLessThanOrEqual(8);
  });

  it('lays out a long word of many runs in linear time', () => {
    const pieces = (n: number) => Array.from({ length: n }, (_, index) => 'abcdefg'.slice(0, 1 + index % 7));
    const result = lines(['xx ', ...pieces(1024)], narrow);
    expect(result.join('')).toBe(`xx ${pieces(1024).join('')}`);
    expect(widest(result)).toBeLessThanOrEqual(8);
    expect(measuredGrowth((n) => lines(['xx ', ...pieces(n)], narrow), 1024)).toBeLessThan(6);
  }, 60_000);

  it('never splits a note reference mark wider than the line', () => {
    const result = lines(['ab', { text: '123456789', noteRef: { kind: 'footnote', id: '' } }], narrow);
    expect(result).toEqual(['ab', '123456789']);
  });

  it('keeps justified compression linear in a long word of many runs', () => {
    const pieces = (n: number) => Array.from({ length: n }, (_, index) => 'ab'[index % 2]!);
    const result = lines(['xx ', ...pieces(2048)], 80, { alignment: 'both' }, 15);
    expect(result.join('')).toBe(`xx ${pieces(2048).join('')}`);
    expect(measuredGrowth((n) => lines(['xx ', ...pieces(n)], 80, { alignment: 'both' }, 15), 1024)).toBeLessThan(6);
  }, 60_000);

  it('keeps an optional hyphen word of many runs linear', () => {
    const pieces = (n: number) => {
      const runs: (string | Record<string, unknown>)[] = Array.from({ length: n }, (_, index) => 'ab'[index % 2]!);
      runs.splice(n - 100, 0, { text: '', __optionalHyphen: true });
      return runs;
    };
    const text = pieces(2048).filter((piece) => typeof piece === 'string').join('');
    expect(lines(['xx ', ...pieces(2048)], narrow).join('').replace(/-/gu, '')).toBe(`xx ${text}`);
    expect(measuredGrowth((n) => lines(['xx ', ...pieces(n)], narrow), 1024)).toBeLessThan(6);
  }, 60_000);

  it('breaks a long joined member within the work quota', () => {
    const tail = 'b'.repeat(16384);
    const result = lines(['abcdefgh', tail], narrow);
    expect(result.join('')).toBe(`abcdefgh${tail}`);
    expect(widest(result)).toBeLessThanOrEqual(8);
  }, 30_000);

  it('measures a word of runs each wider than the line once per line', () => {
    const pieces = Array.from({ length: 2048 }, () => 'abcdefghijklmnopq');
    const result = lines(pieces, narrow);
    expect(result.join('')).toBe(pieces.join(''));
    expect(widest(result)).toBeLessThanOrEqual(8);
  }, 30_000);

  it('admits the rest of a split member by its own advance', () => {
    // A positively kerned pair across the split: the whole member overflows,
    // its prefix and rest together fit, and the glued ')' does not.
    kerning = { gj: 2 };
    try {
      expect(lines(['aaaaaagj', ')'], 121)).toEqual(['aaaaaag', 'j)']);
    } finally {
      kerning = {};
    }
  });

  it('reaches a distant hyphen of a long joined member within the work quota', () => {
    const tail = 'b'.repeat(16384);
    expect(lines(['abcdefgh', `${tail}-c`, 'd'], narrow).join('')).toBe(`abcdefgh${tail}-cd`);
    const optional = lines(['abcdefgh', tail, { text: '', __optionalHyphen: true }, 'c'], narrow);
    expect(optional.join('').replace(/-/gu, '')).toBe(`abcdefgh${tail}c`);
  }, 60_000);

  it('keeps justified compression linear in a word of runs each wider than the line', () => {
    const pieces = (n: number) => Array.from({ length: n }, () => 'abcdefghijklmnopq');
    expect(lines(pieces(256), narrow, { alignment: 'both' }, 15).join('')).toBe(pieces(256).join(''));
    expect(measuredGrowth((n) => lines(pieces(n), narrow, { alignment: 'both' }, 15), 128)).toBeLessThan(6);
  }, 60_000);

  it('never ends a forced grapheme inside a long cluster', () => {
    const cluster = `a${'\u0301'.repeat(300)}`;
    const result = lines(['abcdefgh', `${cluster}b`], narrow);
    expect(result.join('')).toBe(`abcdefgh${cluster}b`);
    for (const line of result) expect(line.startsWith('\u0301')).toBe(false);
  }, 60_000);

  it('reaches a distant hyphen of a long joined member on a character grid', () => {
    const saved = section;
    section = { ...section, docGridType: 'snapToChars', docGridLinePitch: 20, docGridCharSpace: 0 } as SectionProps;
    try {
      const tail = 'b'.repeat(16384);
      expect(lines(['abcdefgh', `${tail}-c`, 'd'], narrow).join('')).toBe(`abcdefgh${tail}-cd`);
      const optional = lines(['abcdefgh', tail.slice(8192), { text: '', __optionalHyphen: true }, 'c'], narrow);
      expect(optional.join('').replace(/-/gu, '')).toBe(`abcdefgh${tail.slice(8192)}c`);
    } finally {
      section = saved;
    }
  }, 60_000);

  it('reaches a distant hyphen of a long joined member in vertical text', () => {
    const saved = section;
    section = { ...section, textDirection: 'tbRl', pageHeight: 120 } as SectionProps;
    try {
      const tail = 'b'.repeat(16384);
      // A page wide enough for every line: pagination lays out a
      // paragraph's rest again on each page it reaches.
      expect(lines(['abcdefgh', `${tail}-c`], 100_000).join('')).toBe(`abcdefgh${tail}-c`);
      const optional = lines(['abcdefgh', tail.slice(8192), { text: '', __optionalHyphen: true }, 'c'], 100_000);
      expect(optional.join('').replace(/-/gu, '')).toBe(`abcdefgh${tail.slice(8192)}c`);
    } finally {
      section = saved;
    }
  }, 60_000);

  it('bounds lookahead without measuring a space-stripped string', () => {
    // A condensed run measures only contiguous ranges of its text.
    const result = lines([{ text: '\u7532\u3000\uff09', charSpacing: -1 }], 240, { alignment: 'both' }, 15);
    expect(result.join('')).toBe('\u7532\u3000\uff09');
  });

  it('keeps a tate-chu-yoko cell whole on one line', () => {
    const saved = section;
    section = { ...section, textDirection: 'tbRl', pageHeight: 50 } as SectionProps;
    try {
      expect(lines(['a', { text: '12', eastAsianVert: true }])).toEqual(['a12']);
    } finally {
      section = saved;
    }
  });

  it('bisects condensed text whose pitch a grid outweighs', () => {
    const saved = section;
    section = { ...section, docGridType: 'linesAndChars', docGridLinePitch: 20, docGridCharSpace: 16384 } as SectionProps;
    try {
      const tail = 'b'.repeat(4096);
      expect(lines(['abcdefgh', { text: tail, charSpacing: -2 }], 152).join('')).toBe(`abcdefgh${tail}`);
    } finally {
      section = saved;
    }
  }, 60_000);

  it('cuts a word before the closing mark that does not fit, in any runs', () => {
    // Ten characters per line. A closing quotation mark is a segment of its
    // own even in one run.
    const cut = (...runs: string[]) => lines(runs, 140, {}, 15);
    expect(cut('zz aaaaaaaaa\u201d)bbbb nn')).toEqual(['zz ', 'aaaaaaaaa\u201d', ')bbbb nn']);
    expect(cut('zz aaaaaaaaaa\u201d nn')).toEqual(['zz ', 'aaaaaaaaaa', '\u201d nn']);
    expect(cut('aaaaaaaaaa', ')bbbb')).toEqual(['aaaaaaaaaa', ')bbbb']);
    expect(cut('aaaaaaaaaa', '. nn')).toEqual(['aaaaaaaaaa', '. nn']);
    // An earlier break opportunity takes the word down whole.
    expect(cut('zz-aaaaaaa\u201d nn')).toEqual(['zz-', 'aaaaaaa\u201d ', 'nn']);
    // A mark that ends CJK text moves down with the character before it.
    const han = '\u6f22'.repeat(10);
    expect(cut(han, ')')).toEqual([han.slice(1), '\u6f22)']);
    expect(cut(`${han.slice(1)})`, '\u201d')).toEqual([han.slice(2), '\u6f22)\u201d']);
    expect(cut(`${'\u{20BB7}'.repeat(9)})`, '\u201d')).toEqual(['\u{20BB7}'.repeat(8), '\u{20BB7})\u201d']);
  });
});
