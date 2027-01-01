import { describe, it, expect, vi } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';
import { slicedNoBreakRanges, slicedTextMetadata } from './line-breaker/advance.js';
import type { LayoutTextSeg } from './line-breaker/model.js';
import { SegmentQueue } from './line-breaker/segment-queue.js';

// A text segment far wider than its line is read through a window
// (line-breaker/overlong-window.ts), so breaking it over many lines costs
// work linear in its length and decides every line as reading it whole did.

const work = vi.hoisted(() => ({ used: 0, measured: 0 }));
vi.mock('./line-breaker/prefix-work-budget.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./line-breaker/prefix-work-budget.js')>();
  return {
    ...original,
    createPrefixWorkBudget: (limit?: number) => {
      const reserve = original.createPrefixWorkBudget(limit);
      return (units: number) => {
        work.used += units;
        reserve(units);
      };
    },
  };
});

/** Stub glyph advance in em: every character 0.5 em (10 pt at 20 pt)
 * unless a test widens some. */
let advanceEm = (_character: string): number => 0.5;

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      work.measured += s.length;
      const p = px();
      return {
        width: [...s].reduce((sum, character) => sum + advanceEm(character) * p, 0),
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

// One tall page, so the cost measured is the line breaker's, not pagination's.
let section: SectionProps = {
  pageWidth: 120, pageHeight: 1_000_000,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

/** Line texts of one paragraph in an 80 pt band (eight characters). */
function lines(runs: readonly (string | Record<string, unknown>)[],
  paragraphProps: Partial<DocParagraph> = {}, settings?: number | Record<string, unknown>): string[] {
  const paragraph: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
    ...paragraphProps,
    runs: runs.map((run, index) => ({
      ...(typeof run === 'string' ? { text: run } : run), type: 'text', bold: index % 2 === 1, italic: false,
      underline: false, strikethrough: false, fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false,
      background: null, vertAlign: null, hyperlink: null,
    })) as DocParagraph['runs'],
  };
  const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement], section, makeCtx(),
    {}, settings === undefined ? undefined : (typeof settings === 'number' ? { compatibilityMode: settings } : settings) as never);
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) => {
    if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
    return node.lines.map((line: LineLayout) => line.placements
      .filter((p): p is TextPlacement => p.kind === 'text').map((p) => p.text).join(''));
  }));
}

/** The prefix work and the characters measured laying out `runs`, with its
 * line texts. */
function measured(runs: readonly (string | Record<string, unknown>)[],
  paragraphProps?: Partial<DocParagraph>, settings?: number | Record<string, unknown>,
): Readonly<{ work: number; measuredCharacters: number; lines: string[] }> {
  work.used = 0;
  work.measured = 0;
  const result = lines(runs, paragraphProps, settings);
  return { work: work.used, measuredCharacters: work.measured, lines: result };
}

const ideographs = (n: number) => Array.from({ length: n }, (_, i) => (i % 10 === 9 ? '\u3001' : '\u7532')).join('');

// The cases lay out 16k-character paragraphs and judge counted work, not
// time; a slow runner only needs longer.
describe('overlong text windows', { timeout: 60_000 }, () => {
  const scaling: readonly (readonly [string, (n: number) => readonly [readonly (string | Record<string, unknown>)[], Partial<DocParagraph>?, (number | Record<string, unknown>)?]])[] = [
    ['a single-run word', (n) => [['b'.repeat(n)]]],
    ['a word with a distant hyphen', (n) => [[`${'b'.repeat(n)}-c`]]],
    ['a word with a distant optional hyphen', (n) => [['b'.repeat(n), { text: '', __optionalHyphen: true }, 'c']]],
    ['a justified word (mode 15)', (n) => [['b'.repeat(n)], { alignment: 'both' }, 15]],
    ['a run of ideographs', (n) => [[ideographs(n)]]],
    ['a run of Thai', (n) => [['\u0e20\u0e32\u0e29\u0e32\u0e44\u0e17\u0e22'.repeat(Math.ceil(n / 7))]]],
    ['a word with a distant optional hyphen before a formatting seam',
      // The hyphen fits after the word's last line (a joined follower that
      // overflows a full line whole is the joined-word emergency split's).
      (n) => [['b'.repeat(n + 4), { text: '', __optionalHyphen: true }, { text: 'c'.repeat(n), cs: true }]]],
    ['a run of ideographs ending the paragraph in an ideographic space', (n) => [[`${'\u7532'.repeat(n)}\u3000`]]],
  ];
  for (const [name, input] of scaling) {
    it(`breaks ${name} with work linear in its length`, () => {
      const small = measured(...input(4096));
      const large = measured(...input(16384));
      // A selected optional hyphen draws its glyph at the line end.
      const runs = input(16384)[0];
      const drawn = runs.some((run) => typeof run !== 'string' && run.__optionalHyphen)
        ? large.lines.map((line) => line.replace(/-$/u, '')) : large.lines;
      expect(drawn.join('')).toBe(runs.map((run) => (typeof run === 'string' ? run : String(run.text ?? ''))).join(''));
      // Linear work grows about 4x; re-reading the rest on every line, 16x.
      expect(large.work).toBeLessThanOrEqual(small.work * 6);
      expect(large.measuredCharacters).toBeLessThan(small.measuredCharacters * 6);
    }, 60_000);
  }

  it('fills every line of a long word', () => {
    const word = 'b'.repeat(3000);
    const result = lines([`aa ${word} cc`]);
    expect(result[0]).toBe('aa ');
    expect(result.slice(1, -1).every((line) => line.trimEnd() === 'bbbbbbbb')).toBe(true);
    expect(result.at(-1)).toBe('cc');
    expect(result.join('')).toBe(`aa ${word} cc`);
  });

  it('keeps clusters whole across window ends', () => {
    const family = '\u{1F468}\u200D\u{1F469}\u200D\u{1F467}';
    const text = `${'e\u0301'.repeat(600)}${family.repeat(200)}`;
    const result = lines([text]);
    expect(result.join('')).toBe(text);
    for (const line of result) {
      expect(line.startsWith('\u0301')).toBe(false);
      expect(line.startsWith('\u200D')).toBe(false);
    }
  });

  it('holds line-start-forbidden marks at the end of a long run of ideographs', () => {
    const text = `${'\u7532'.repeat(3000)}\u3002\u3002`;
    const result = lines([text]);
    expect(result.join('')).toBe(text);
    expect(result.some((line) => line.startsWith('\u3002'))).toBe(false);
  });

  it('keeps the rest of a window that a joined overflow places whole', () => {
    // The second run joins the first with no break and, on a full line,
    // overflows whole: the window placed whole hands its rest on.
    const result = lines(['b'.repeat(300), 'c'.repeat(3000)]);
    expect(result.join('')).toBe(`${'b'.repeat(300)}${'c'.repeat(3000)}`);
  });

  it('reads the rest once when a retraction requeues a piece of a window placed whole', () => {
    // The joined follower overflows whole; the closing mark later retracts
    // the character before it into the queue.
    const runs = [{ text: 'aaaaaaaa', cs: true }, { text: `)${'b'.repeat(255)}\u3002${'b'.repeat(300)}`, cs: true }];
    expect(lines(runs, { overflowPunct: false } as Partial<DocParagraph>).join('')).toBe(runs.map((run) => run.text).join(''));
  });

  it('counts no hanging ideographic space as ink', () => {
    const text = `\u7532${'\u3000'.repeat(300)}\u4e59`;
    expect(lines([text, ' '], { alignment: 'both' }, 15).join('')).toBe(`${text} `);
    expect(lines([`${'\u7532'.repeat(8)}${'\u3000'.repeat(300)}\u4e59`]).map((line) => line.length)).toEqual([308, 1]);
  });

  it('reads only the marks of a slice from a long run\'s deferred compression', () => {
    // Every window slices its source's capacities: reading them all each
    // time is quadratic down a run of marks.
    let reads = 0;
    const entries = Array.from({ length: 10_000 }, (_, index) => Object.freeze({ end: index + 1, adjustmentPt: -5 }));
    const capacities = new Proxy(entries, {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/u.test(key)) reads += 1;
        return Reflect.get(target, key, receiver);
      },
    });
    const segment = { text: '\u3001'.repeat(10_000), punctuationCompressionCapacities: capacities } as unknown as LayoutTextSeg;
    const sliced = slicedTextMetadata(segment, 9_000, 9_010).punctuationCompressionCapacities;
    expect(sliced?.map((entry) => entry.end)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(reads).toBeLessThan(100);
  });

  it('counts the advance of the spaces it leaves out, not of other characters', () => {
    // An ideographic space a full em wide among half-em characters.
    advanceEm = (character) => (character === '\u3000' ? 1 : 0.5);
    try {
      expect(lines([`\u7532${'\u3000'.repeat(300)}\u4e59`]).map((line) => line.length)).toEqual([301, 1]);
    } finally {
      advanceEm = () => 0.5;
    }
  });

  it('searches a run of paragraph-final ideographic spaces for a window once', () => {
    const text = `\u7532${'\u3000'.repeat(8192)}`;
    expect(lines([text]).join('')).toBe(text);
  });

  it('reads only the no-break ranges of a slice', () => {
    let reads = 0;
    const entries = Array.from({ length: 10_000 }, (_, index) => Object.freeze({ start: index * 2, end: index * 2 + 1 }));
    const ranges = new Proxy(entries, {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/u.test(key)) reads += 1;
        return Reflect.get(target, key, receiver);
      },
    });
    const segment = { text: '\u2011a'.repeat(10_000), noBreakRanges: ranges } as unknown as LayoutTextSeg;
    expect(slicedNoBreakRanges(segment, 18_000, 18_006)).toEqual([{ start: 0, end: 1 }, { start: 2, end: 3 }, { start: 4, end: 5 }]);
    expect(reads).toBeLessThan(100);
  });

  it('ends a window one cluster past more than its ink bound', () => {
    // 2 pt available: the first ideograph alone is wider than four lines.
    const text = `${'\u7532\u3000'.repeat(150)}\u4e59`;
    expect(lines([text], { indentLeft: 78 })).toEqual([...Array<string>(150).fill('\u7532\u3000'), '\u4e59']);
  });

  it('does not measure a joined follower once per window', () => {
    const small = measured(['b'.repeat(4096 + 4), { text: 'c'.repeat(4096), cs: true }]);
    const large = measured(['b'.repeat(16384 + 4), { text: 'c'.repeat(16384), cs: true }]);
    expect(large.lines.join('')).toBe(`${'b'.repeat(16384 + 4)}${'c'.repeat(16384)}`);
    expect(large.work).toBeLessThan(small.work * 6);
  });

  it('searches again for a window when the lines narrow', () => {
    // The first line is 1001 pt wide; the others 1 pt.
    const saved = section;
    section = { ...section, pageWidth: 1200 };
    try {
      // Both fit the first line's bound (4004 pt of 0.5 pt characters); the
      // first line takes 2002 characters, leaving 2998 and 5998 for the
      // narrow lines.
      const small = measured([{ text: 'b'.repeat(5000), charScale: 0.05 }], { indentLeft: 1159, indentFirst: -1000 });
      const large = measured([{ text: 'b'.repeat(8000), charScale: 0.05 }], { indentLeft: 1159, indentFirst: -1000 });
      expect(large.lines.join('')).toBe('b'.repeat(8000));
      // Linear work about doubles; reading the rest on every line, 4x.
      expect(large.work).toBeLessThan(small.work * 3);
    } finally {
      section = saved;
    }
  });

  it('takes a window\'s minimal unit past its end', () => {
    // 2 pt available: the ideograph and its hanging spaces are one unit.
    expect(lines([`\u7532${'\u3000'.repeat(255)}\u4e59`], { indentLeft: 78 }).map((line) => line.length)).toEqual([256, 1]);
    expect(lines([`\u7532${'\u3000'.repeat(1000)}\u4e59`], { indentLeft: 78 }).map((line) => line.length)).toEqual([1001, 1]);
    expect(lines([`\u7532${'\u3000'.repeat(256)}`], { indentLeft: 78 }).join('')).toBe(`\u7532${'\u3000'.repeat(256)}`);
  });

  it('measures a joined follower after explicit breaks once', () => {
    const input = (n: number) => ['bbbbbbb-'.repeat(n / 8) + 'b', { text: 'c'.repeat(n), cs: true }];
    const small = measured(input(4096));
    const large = measured(input(16384));
    expect(large.lines.join('')).toBe(`${'bbbbbbb-'.repeat(2048)}b${'c'.repeat(16384)}`);
    expect(large.work).toBeLessThan(small.work * 6);
  });

  it('collects a justified unit up to a window\'s unread text', () => {
    const input = (n: number) => measured(['b'.repeat(n + 4), { text: 'c'.repeat(n), cs: true }], { alignment: 'both' }, 15);
    const small = input(2048);
    const large = input(8192);
    expect(large.lines.join('')).toBe(`${'b'.repeat(8196)}${'c'.repeat(8192)}`);
    expect(large.measuredCharacters).toBeLessThan(small.measuredCharacters * 6);
    expect(large.work).toBeLessThan(small.work * 6);
  });

  it('reads the cell after a tab through a window\'s unread text', () => {
    // A decimal separator, and an explicit hyphen, past the first window.
    const decimal = lines(['\t', `${'1'.repeat(300)}.55`], { tabStops: [{ pos: 40, alignment: 'decimal', leader: 'none' }] } as Partial<DocParagraph>, 15);
    expect(decimal[0]!.length).toBe(8);
    expect(decimal).toHaveLength(38);
    const hyphen = lines(['\t', `${'a'.repeat(300)}-b`], { tabStops: [{ pos: 40, alignment: 'left', leader: 'none' }] } as Partial<DocParagraph>, 15);
    expect(hyphen[0]).toBe('');
  });

  it('windows block-snapped grid text by its natural advance', () => {
    const saved = section;
    section = { ...section, docGridType: 'snapToChars', docGridLinePitch: 20, docGridCharSpace: 0 } as SectionProps;
    try {
      advanceEm = (character) => (character === 'i' ? 0.25 : 0.5);
      const result = lines([{ text: `${'i'.repeat(3000)}${'W'.repeat(100)}`, charSpacing: -6 }], { indentLeft: 60 });
      expect(result).toHaveLength(20);
      advanceEm = (character) => (character === 'i' ? 0.1 : 0.5);
      expect(lines([{ text: `i ${'i'.repeat(4096)}`, charScale: 0.01 }], { indentLeft: 60 }).join('')).toBe(`i ${'i'.repeat(4096)}`);
    } finally {
      section = saved;
      advanceEm = () => 0.5;
    }
  });

  it('charges no queue scan for the final spaces after a window', () => {
    let visits = 0;
    const input = (n: number) => [{ text: 'b'.repeat(n), rtl: false }, { text: `c ${'x '.repeat(n / 8)}`, rtl: false }];
    const iterator = SegmentQueue.prototype[Symbol.iterator];
    SegmentQueue.prototype[Symbol.iterator] = function* counted(this: SegmentQueue) {
      for (const item of iterator.call(this)) { visits += 1; yield item; }
    };
    try {
      visits = 0;
      measured(input(2048), {}, 15);
      const small = visits;
      visits = 0;
      measured(input(8192), {}, 15);
      expect(visits).toBeLessThan(small * 6);
    } finally {
      SegmentQueue.prototype[Symbol.iterator] = iterator;
    }
  });
});
