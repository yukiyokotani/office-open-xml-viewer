import { describe, it, expect } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxTextRun, SectionProps } from './types';

// canBisectPrefixFit: long condensed runs (negative w:spacing, §17.3.2.35,
// under WORD_CONDENSED_SPACING_ADVANCE_FLOOR) are fitted by bracketing and
// bisecting their legal offsets, not by measuring every legal offset of the
// remaining run on every line (cubic work that exhausted the prefix-search
// quota on a few thousand characters). Where this library's measure makes a
// longer prefix narrower, the line ends within its band, possibly early.

/** Stub glyph advance: 'i' is 0.2 em, every other character 0.5 em. */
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
        width: [...s].reduce((sum, ch) => sum + p * (ch === 'i' ? 0.2 : 0.5), 0),
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

// A 360 pt text band on tall pages.
const section: SectionProps = {
  pageWidth: 400, pageHeight: 40000,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

function run(text: string, charSpacing: number): DocParagraph['runs'][number] {
  const textRun: DocxTextRun & { charSpacing: number } = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null, charSpacing,
  };
  return { type: 'text', ...textRun } as DocParagraph['runs'][number];
}

function linesOf(text: string, charSpacing: number): LineLayout[] {
  const paragraph: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [run(text, charSpacing)], defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
  };
  const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement], section, makeCtx());
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) => {
    if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
    return [...node.lines];
  }));
}

const lineText = (line: LineLayout): string => line.placements
  .filter((p): p is TextPlacement => p.kind === 'text').map((p) => p.text).join('');

describe('prefix search under a floored negative pitch', () => {
  it('fills every line of a long unbroken condensed word', () => {
    // 10 pt glyphs at -1 pt pitch advance 9 pt: 40 per 360 pt line.
    const lines = linesOf('a'.repeat(3000), -1);
    expect(lines).toHaveLength(75);
    for (const line of lines) expect(lineText(line)).toHaveLength(40);
  });

  it('takes the last fitting hyphen of a dense condensed chain on every line', () => {
    // A break follows every hyphen between letters; 40 characters end at a hyphen.
    const lines = linesOf(`${'a-'.repeat(1500)}a`, -1);
    expect(lines).toHaveLength(76);
    for (const line of lines.slice(0, -1)) expect(lineText(line)).toBe('a-'.repeat(20));
    expect(lineText(lines.at(-1)!)).toBe('a');
  });

  it('keeps the floored advances where some characters reach the floor', () => {
    // At -6 pt pitch 'a' advances 4 pt and 'i' (4 pt) floors at zero: 90 pairs
    // per line, and a floored 'i' never makes room for a later 'a'.
    const lines = linesOf('ai'.repeat(1800), -6);
    expect(lines).toHaveLength(20);
    for (const line of lines) expect(lineText(line)).toBe('ai'.repeat(90));
  });
});

/** A stub whose whole-string measurement disagrees with its bounded-context
 * cluster advances: eight consecutive `long` characters measure `extraEm`
 * wider together (as a shaping rule spanning more than a cluster's
 * context can), and `narrow` is 0.2 em, every other character `em`. */
function makeContextualCtx(long: string, narrow: string, extraEm: number, em = 0.5): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = px();
      const base = [...s].reduce((sum, ch) => sum + p * (ch === narrow ? 0.2 : em), 0);
      return {
        width: base + (s.includes(long.repeat(8)) ? p * extraEm : 0),
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

function firstLineAt(text: string, charSpacing: number, bandPt: number, ctx: CanvasRenderingContext2D): string {
  const paragraph: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [run(text, charSpacing)], defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
  };
  const layout = layoutBodyModel(
    [{ type: 'paragraph', ...paragraph } as BodyElement],
    { ...section, pageWidth: bandPt + 40 },
    ctx,
  );
  const node = layout.pages[0]!.layers.body[0]!;
  if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
  return lineText(node.lines[0]!);
}

describe('prefix search across the condensed floor boundary', () => {
  // 20 pt glyphs at -6 pt pitch: the 0.5 em characters advance 4 pt and the
  // 0.2 em one floors. Eight leading characters measure 32 pt + 4 pt as one
  // string, but the prefix reaching the floored ninth sums its units: 32 pt.
  // Within 33 pt the line ends at a prefix measured to fit.
  it('ends a line within its band where a longer prefix measures narrower', () => {
    expect(firstLineAt(`${'f'.repeat(8)}i${'f'.repeat(8)}`, -6, 33, makeContextualCtx('f', 'i', 0.2)))
      .toBe('f'.repeat(7));
  });

  it('keeps every character where an earlier hyphen overflows and a later one fits', () => {
    const text = `${'a'.repeat(4100)}ffffffff-ii-aaa`;
    const paragraph: DocParagraph = {
      alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs: [{ ...run(text, -0.8), fontSize: 2 } as DocParagraph['runs'][number]],
      defaultFontSize: 2, defaultFontFamily: 'NotInMetrics',
    };
    const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement],
      { ...section, pageWidth: 862.1 }, makeContextualCtx('f', 'i', 0.6));
    const lines = layout.pages.flatMap((page) => page.layers.body.flatMap((node) => {
      if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
      return [...node.lines];
    }));
    expect(lines.map(lineText).join('')).toBe(text);
  }, 30_000);

  it('fills a line of floored prefixes', () => {
    // Without the excess the signed prefixes all fit, and the floored ones
    // (4 pt per letter, 0 for each 'i') fill 33 pt with eight letters.
    expect(firstLineAt(`${'fi'.repeat(30)}`, -6, 33, makeContextualCtx('f', 'i', 0)))
      .toBe('fi'.repeat(8));
  });

  it('finds the longest fitting prefix of a grapheme-fill run', () => {
    // Kinsoku keeps U+104A off a line start, so the break before it is not a
    // candidate: prefixes of eight to eleven letters overflow by the 60 pt
    // whole-string excess, and the twelve letters with the floored sign fit
    // 48 pt of a 48.5 pt band.
    expect(firstLineAt(`${'\u1000'.repeat(12)}\u104a${'\u1000'.repeat(8)}`, -6, 48.5,
      makeContextualCtx('\u1000', '\u104a', 3)))
      .toBe(`${'\u1000'.repeat(12)}\u104a`);
  });

  it('admits a grapheme-fill prefix exactly as wide as its band', () => {
    // Three 0.39 em glyphs sum to 23.400000000000002 pt in binary64: the
    // round-off of a 23.4 pt band's exact fit.
    expect(firstLineAt('\u1047'.repeat(6), 0, 23.4, makeContextualCtx('\u1047', '\u104a', 0, 0.39)))
      .toBe('\u1047'.repeat(3));
  });
});

describe('prefix search under a negative grid delta alone', () => {
  it('keeps bisecting a dense hyphen chain', () => {
    // A -1 pt linesAndChars delta with no run spacing: 'a' and '-' advance
    // 9 pt, and a 36 pt band holds 'a-a-' before each break.
    const paragraph: DocParagraph = {
      alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs: [run(`${'a-'.repeat(1640)}a`, 0)], defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
    };
    const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement], {
      ...section, pageWidth: 76, docGridType: 'linesAndChars', docGridLinePitch: 24, docGridCharSpace: -4096,
    } as SectionProps, makeCtx());
    const lines = layout.pages.flatMap((page) => page.layers.body.flatMap((node) => {
      if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
      return [...node.lines];
    }));
    expect(lines).toHaveLength(821);
  }, 30_000);
});

describe('prefix search work where only the whole run overflows', () => {
  it('measures no more than every legal prefix once per line', () => {
    // 2 pt glyphs at -0.8 pt pitch advance 0.2 pt: every hyphen offset of the
    // chain fits a 1155.7 pt band but the whole run does not.
    const paragraph: DocParagraph = {
      alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs: [{ ...run(`${'a-'.repeat(2889)}${'a'.repeat(20)}`, -0.8), fontSize: 2 } as DocParagraph['runs'][number]],
      defaultFontSize: 2, defaultFontFamily: 'NotInMetrics',
    };
    const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement], {
      ...section, pageWidth: 1195.7,
    }, makeCtx());
    const lines = layout.pages.flatMap((page) => page.layers.body.flatMap((node) => {
      if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
      return [...node.lines];
    }));
    expect(lines).toHaveLength(2);
  }, 30_000);
});
