import { describe, it, expect } from 'vitest';
import { seaWordBreakOffsets } from '@silurus/ooxml-core';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { splitTextForLayout } from './line-breaker/text-runs.js';
import { layoutLines, type LayoutTextSeg } from './line-layout.js';
import { SegmentQueue } from './line-breaker/segment-queue.js';
import { buildSegments } from './line-breaker/segment-builder.js';
import type { LineLayoutEnvironment } from './line-breaker/model.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';

// WORD_GLUE_CHARACTER_NO_BREAK: Word never breaks beside U+00A0, U+202F,
// U+2007, U+2011 (UAX #14 GL), U+2060 or U+FEFF (WJ), nor at an ordinary
// space beside one.

/** Stub glyph advance: every character 0.5 em (10 pt at 20 pt); a
 * default-ignorable code point none while `ignorablesHaveNoAdvance`. */
let ignorablesHaveNoAdvance = false;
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
        width: [...s].filter((c) => !ignorablesHaveNoAdvance || !/\p{Default_Ignorable_Code_Point}/u.test(c)).length * p * 0.5,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

// A 200 pt band: twenty characters per line.
const section: SectionProps = {
  pageWidth: 240, pageHeight: 4000,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

function lines(
  runs: readonly string[], pageWidth = 240, pageHeight = section.pageHeight, extra: object = {}, paragraphExtra: object = {},
): string[] {
  const paragraph: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
    runs: runs.map((text, index) => ({
      type: 'text', text, bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null, ...extra,
    })) as DocParagraph['runs'],
    ...paragraphExtra,
  };
  const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement], { ...section, pageWidth, pageHeight }, makeCtx());
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) => {
    if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
    return node.lines.map((line: LineLayout) => line.placements
      .filter((p): p is TextPlacement => p.kind === 'text').map((p) => p.text).join(''));
  }));
}

const LEAD = 'x'.repeat(13) + ' ';
const GLUE = ['\u00a0', '\u202f', '\u2007', '\u2011', '\u2060', '\ufeff'];

describe('glue characters across the line end', () => {
  it.each(GLUE.map((glue) => [glue.codePointAt(0)!.toString(16), glue]))(
    'moves abcd + U+%s + efgh to the next line whole',
    (_name, glue) => {
      // The nine-character token from column 15 crosses the 20-character line.
      const expected = [LEAD, `abcd${glue}efgh`];
      expect(lines([`${LEAD}abcd${glue}efgh`])).toEqual(expected);
      expect(lines([`${LEAD}abcd`, `${glue}efgh`])).toEqual(expected);
      expect(lines([`${LEAD}abcd${glue}`, 'efgh'])).toEqual(expected);
      expect(lines([`${LEAD}abcd`, glue, 'efgh'])).toEqual(expected);
    },
  );

  it('keeps an ordinary space beside a no-break space from breaking', () => {
    for (const token of ['abcd \u00a0efgh', 'abcd\u00a0 efgh']) {
      expect(lines([`${LEAD}${token}`])).toEqual([LEAD, token]);
    }
    expect(lines([`${LEAD}abcd\u00a0`, ' efgh'])).toEqual([LEAD, 'abcd\u00a0 efgh']);
    expect(lines([`${LEAD}abcd `, '\u00a0efgh'])).toEqual([LEAD, 'abcd \u00a0efgh']);
  });

  it('breaks a joined chain wider than the line at a letter on a new line', () => {
    for (const glue of ['\u00a0', '\u2060']) {
      const chain = Array(8).fill('abcdefg').join(glue);
      const result = lines([`xxxxx ${chain} nnnn`]);
      expect(result.join('')).toBe(`xxxxx ${chain} nnnn`);
      expect(result.slice(0, 2)).toEqual(['xxxxx ', `abcdefg${glue}abcdefg${glue}abcd`]);
      // Broken between letters within twenty characters, never beside the
      // joiner: a line full at a joiner ends at the letter before it.
      expect(result.map((line) => line.replace(/ +$/u, '').length)).toEqual([5, 20, 18, 20, 10]);
      for (const [index, line] of result.entries()) {
        expect(line.startsWith(glue) || line.trimEnd().endsWith(glue) && index < result.length - 1).toBe(false);
      }
    }
  });

  it('keeps an ideograph glued to the word after a no-break space', () => {
    // 中 may end the line; 文 stays with the word the no-break space holds.
    expect(lines([`${'x'.repeat(17)} 中文\u00a0English`]))
      .toEqual([`${'x'.repeat(17)} 中`, '文\u00a0English']);
    expect(lines([`${'x'.repeat(17)} 中文`, '\u00a0English']))
      .toEqual([`${'x'.repeat(17)} 中`, '文\u00a0English']);
  });

  it('lays out a long glued chain in linear time', () => {
    const chain = Array(4096).fill('abcd').join('\u00a0');
    const started = performance.now();
    const result = lines([`xxxxx ${chain} nnnn`]);
    expect(result.join('')).toBe(`xxxxx ${chain} nnnn`);
    expect(performance.now() - started).toBeLessThan(10_000);
  }, 30_000);
});

describe('splitTextForLayout', () => {
  it('keeps a space sequence beside a glue character inside its word', () => {
    expect(splitTextForLayout('a \u00a0b c')).toEqual(['a \u00a0b ', 'c']);
    expect(splitTextForLayout('a\u2060  b c')).toEqual(['a\u2060  b ', 'c']);
    expect(splitTextForLayout('a b')).toEqual(['a ', 'b']);
  });
});

describe('glued units that do not lead their line', () => {
  it('moves a unit led by CJK text whose Latin member fills the line', () => {
    expect(lines([`ab 中\u00a0${'a'.repeat(15)}\u00a0b`]))
      .toEqual(['ab ', `中\u00a0${'a'.repeat(15)}\u00a0b`]);
  });

  it('breaks a long chain led by CJK text on every line', () => {
    const text = `ab 中${'\u00a0abc'.repeat(128)}`;
    const result = lines([text]);
    expect(result.join('')).toBe(text);
    expect(Math.max(...result.map((line) => line.length))).toBeLessThanOrEqual(20);
  });

  it('breaks a chain glued to CJK text with spaces after a list label', () => {
    const text = `中${'\u00a0 '.repeat(256)}b`;
    const started = performance.now();
    const result = lines(['1.', ' ', text]);
    expect(result.join('')).toBe(`1. ${text}`);
    expect(Math.max(...result.map((line) => line.replace(/ +$/u, '').length))).toBeLessThanOrEqual(20);
    expect(performance.now() - started).toBeLessThan(10_000);
  });
});

describe('overlong glued units', () => {
  const widest = (result: readonly string[]) => Math.max(...result.map((line) => line.replace(/ +$/u, '').length));

  it('starts a fresh line where no grapheme of the member fits', () => {
    // A 205 pt band: half a character is left beside the twentieth.
    const result = lines(['1234567890123456789\u00a0kg'], 245);
    // The unit is wider than the line: it breaks at the last letter that
    // leaves the no-break space unbroken on either side.
    expect(result).toEqual(['123456789012345678', '9\u00a0kg']);
  });

  it('breaks at a formatting seam inside the unit', () => {
    expect(lines(['123456789012345678\u00a0k', 'g'])).toEqual(['123456789012345678\u00a0k', 'g']);
  });

  it('lays out a long chain of seven-letter words in linear time', () => {
    const chain = Array(2048).fill('abcdefg').join('\u00a0');
    const started = performance.now();
    const result = lines([`xxxxx ${chain} nnnn`]);
    expect(result.join('')).toBe(`xxxxx ${chain} nnnn`);
    expect(widest(result)).toBeLessThanOrEqual(20);
    expect(performance.now() - started).toBeLessThan(10_000);
  }, 30_000);

  it('keeps a space beside a no-break space when it takes a unit down', () => {
    expect(lines(['xxxxxx 中\u00a0abcd\u00a0 efgh\u00a0j']))
      .toEqual(['xxxxxx ', '中\u00a0abcd\u00a0 efgh\u00a0j']);
  });

  it('moves an opening bracket down with an overlong hyphenated word', () => {
    // §17.3.1.16: the bracket fits beside the word's first hyphen piece.
    const result = lines(['functionName(anti-inflammatory-medicat', 'ion'], 170);
    expect(result).toEqual(['functionName', '(anti-', 'inflammatory-', 'medication']);
  });

  it('hangs the spaces after a glue character when its unit breaks there', () => {
    // U+0020 hangs past a line end: the visible text stays inside the band.
    expect(lines(['a\u00a0     bc'], 90)).toEqual(['a\u00a0     ', 'bc']);
    // Across a page boundary the rest continues after the run.
    expect(lines(['a\u00a0     bc'], 90, 70)).toEqual(['a\u00a0     ', 'bc']);
    // A complex-script run keeps the run in one segment: its emergency split
    // ends the line after the run too.
    expect(lines(['a\u00a0     bc'], 90, section.pageHeight, { cs: true })).toEqual(['a\u00a0     ', 'bc']);
    expect(lines(['a\u00a0     bc'], 90, 70, { cs: true })).toEqual(['a\u00a0     ', 'bc']);
    // wordWrap off charges a line-end space (lineEndSpaceCharged): the run
    // ends the line only when it fits with it.
    for (const cs of [false, true]) {
      expect(lines(['a\u00a0     bc'], 100, section.pageHeight, { cs }, { wordWrap: false })).toEqual(['a\u00a0     ', 'bc']);
    }
  });

  it('keeps charged spaces of an emergency break inside the band', () => {
    // wordWrap off on a right-to-left line charges a line-end space
    // (lineEndSpaceCharged): spaces that do not fit begin the next line.
    for (const band of [1, 2, 3, 4, 5, 7]) {
      for (const cs of [false, true]) {
        const result = lines(['b    c    de'], 40 + band * 10, section.pageHeight, { cs },
          { wordWrap: false, bidi: true, alignment: 'right' });
        expect(Math.max(...result.map((line) => line.length))).toBeLessThanOrEqual(band);
        expect([...result.join('')].sort().join('')).toBe('        bcde');
      }
    }
  });

  it('leaves no opening bracket at the end of an emergency break', () => {
    const result = lines(['漢字（文', '\u00a0英語表記'], 80);
    expect(result.join('')).toBe('漢字（文\u00a0英語表記');
    expect(result.some((line) => line.endsWith('（'))).toBe(false);
  });

  it('never cuts a Latin word in kinsoku retraction', () => {
    // 、 may not begin a line (WORD_KINSOKU_TABLES; ー may). A 190 pt band
    // holds the line before コ, with 200 pt 、 hangs.
    expect(lines(['Introduction Tokyo\u00a0コ', '、ト'], 230)).toEqual(['Introduction ', 'Tokyo\u00a0コ、ト']);
    expect(lines(['Introduction Tokyo\u00a0コ', '、ト'])).toEqual(['Introduction Tokyo\u00a0コ、', 'ト']);
  });
});

describe('glued units broken between graphemes', () => {
  it('keeps a split unit glued at its next formatting seam', () => {
    const result = lines(['ProductX\u00a0Internation', 'al'], 140);
    expect(result.join('')).toBe('ProductX\u00a0International');
    expect(Math.max(...result.map((line) => line.replace(/ +$/u, '').length))).toBeLessThanOrEqual(10);
  });
});

describe('glue characters between South-East Asian words', () => {
  // A band of ten characters. No line fits the two words and the glue between
  // them, so each word is broken at its own dictionary break.
  const WORD = 'ภาษาไทย';
  const joined = (glue: string) => {
    const ends = seaWordBreakOffsets(WORD);
    const inner = ends.filter((offset) => offset > 0 && offset < WORD.length);
    expect(inner.length).toBeGreaterThan(0);
    const cut = inner.at(-1)!;
    return [WORD.slice(0, cut), `${WORD.slice(cut)}${glue}${WORD.slice(0, cut)}`, WORD.slice(cut)];
  };

  it.each([['a no-break space', '\u00a0'], ['a space before one', ' \u00a0'], ['a word joiner', '\u2060']])(
    'breaks at a dictionary break beside %s, however the runs are cut', (_name, glue) => {
      const expected = joined(glue);
      for (const runs of [[`${WORD}${glue}${WORD}`], [WORD, `${glue}${WORD}`], [`${WORD}${glue}`, WORD],
        [WORD, glue, WORD], [`${WORD}${glue.slice(0, -1)}`, `${glue.slice(-1)}${WORD}`]]) {
        expect(lines(runs, 140)).toEqual(expected);
      }
    },
  );

  it('moves the last word of a line down with the unit it is glued to', () => {
    const [head, , tail] = joined('') as [string, string, string];
    for (const runs of [[`${WORD} \u00a0${tail}`], [`${WORD} `, `\u00a0${tail}`]]) {
      expect(lines(runs, 130)).toEqual([head, `${tail} \u00a0${tail}`]);
    }
  });
});

describe('glued units and hyphen breaks', () => {
  const widest = (result: readonly string[]) => Math.max(...result.map((line) => line.replace(/ +$/u, '').length));

  it('offers a hyphen break after a glued group moves to a fresh line', () => {
    const result = lines(['Draw a\u00a0five', '-point', 'ed star'], 100);
    expect(result.join('')).toBe('Draw a\u00a0five-pointed star');
    expect(widest(result)).toBeLessThanOrEqual(6);
  });

  it('breaks the rest of an overlong word at its hyphen', () => {
    // No glue character: the rest of a word broken between letters is judged
    // again on its fresh line, where its hyphen break fits.
    expect(lines(['magnetically-shield', 'ed'], 140)).toEqual(['magnetical', 'ly-', 'shielded']);
  });

  it('breaks ordinary hyphenated text at its hyphen on a fresh line', () => {
    // No glue character: the word moves down and breaks at its hyphen there
    // rather than between letters. The full stop does not fit there, nor does
    // it hang (WORD_LATIN_LINE_END_ROOM).
    expect(lines(['lead non-s', 'entence', '.'], 120)).toEqual(['lead ', 'non-', 'sentence', '.']);
  });

  it('ends a glued unit split at its hyphen there', () => {
    // Seven characters per line: the unit breaks at a letter, then at its
    // hyphen, and the word after it, wider than a line, at a letter.
    expect(lines(['hello\u00a0world-shielde', 'd'], 110)).toEqual(['hello\u00a0w', 'orld-', 'shielde', 'd']);
  });

  it('ends a split glued unit at its hyphen', () => {
    const result = lines(['an\u00a0electromagnetically-shield', 'ed'], 140);
    expect(result.join('')).toBe('an\u00a0electromagnetically-shielded');
    expect(result.at(-1)).toBe('shielded');
  });
});

describe('glue protection work bounds', () => {
  it('bounds the lookahead of a unit whose every piece holds a space', () => {
    // Glue protects the spaces beside it, so the whole paragraph is one unit
    // whose pieces all hold a space; their words' ink still bounds the scan.
    let visits = 0;
    const iterator = SegmentQueue.prototype[Symbol.iterator];
    SegmentQueue.prototype[Symbol.iterator] = function* counted(this: SegmentQueue) {
      for (const item of iterator.call(this)) { visits += 1; yield item; }
    };
    try {
      const read = (n: number) => {
        visits = 0;
        const result = lines(Array(n).fill('abc\u00a0 '), 240, 1_000_000, { cs: true });
        expect(Math.max(...result.map((line) => line.trimEnd().length))).toBeLessThanOrEqual(20);
        return visits;
      };
      const small = read(128);
      expect(read(512) / small).toBeLessThan(6);
      // The spaces may lead each piece too.
      const leading = (n: number) => {
        visits = 0;
        lines(Array(n).fill(' \u00a0abc'), 240, 1_000_000, { cs: true });
        return visits;
      };
      const smallLeading = leading(128);
      expect(leading(512) / smallLeading).toBeLessThan(6);
      // A word joiner before the space has no advance, as in real fonts.
      ignorablesHaveNoAdvance = true;
      try {
        const joined = (n: number) => {
          visits = 0;
          lines(Array(n).fill('\u2060 abc'), 240, 1_000_000, { cs: true });
          return visits;
        };
        const smallJoined = joined(128);
        expect(joined(512) / smallJoined).toBeLessThan(6);
      } finally {
        ignorablesHaveNoAdvance = false;
      }
    } finally {
      SegmentQueue.prototype[Symbol.iterator] = iterator;
    }
  }, 60_000);

  it('reads a chain with no legal boundary once per member', () => {
    // Members `a-` of authored noBreakHyphens in runs of their own: no line
    // may end anywhere in the chain, and every member overflows the line.
    const read = (n: number) => {
      let reads = 0;
      const edge = { get start() { reads += 1; return 1; }, end: 2 };
      const chain = Array.from({ length: n }, (_, index) => ({
        text: 'a-', bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
        fontSize: 10, color: null, fontFamily: 'T', vertAlign: null, measuredWidth: 0,
        ...(index > 0 ? { joinPrev: true, hardJoinPrev: true } : {}), noBreakRanges: [edge],
      }) as unknown as LayoutTextSeg);
      const result = layoutLines(makeCtx(), chain, 50, 0, 1, [], undefined, {}, 0);
      expect(result).toHaveLength(1);
      expect(result[0]!.segments).toHaveLength(n);
      return reads;
    };
    expect(read(1024) / read(256)).toBeLessThan(5);
  });

  it('projects protected offsets onto external link tokens in linear time', () => {
    const run = (text: string) => ({
      type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: true, background: null,
      vertAlign: null, hyperlink: { kind: 'external', url: 'https://example.com/' },
    }) as unknown as Parameters<typeof buildSegments>[0][number];
    const time = (n: number) => {
      const started = performance.now();
      buildSegments([run('12\u00a0kg '.repeat(n))], {} as LineLayoutEnvironment);
      return performance.now() - started;
    };
    time(500);
    // Quadratic projection took seconds here; linear takes milliseconds.
    expect(time(32_000)).toBeLessThan(5_000);
  }, 60_000);
});
