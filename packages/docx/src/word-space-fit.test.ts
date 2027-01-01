import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import {
  mixedSpaceSummaryWork,
  setMixedSpaceSummaryAssertions,
} from './test-support/mixed-space-fit.test-support.js';
import {
  BAND_DEFICIT_PT, FONTS, VARIANTS, advancePt, buildStubSegments, layoutStubParagraph, stubMeasurements, type Variant,
} from './test-support/word-space-fit.test-support.js';
import type { LayoutTextSeg } from './line-layout.js';
import type { DocxTextRun } from './types.js';

// WORD_COMPRESSED_SPACE_LINE_FIT. Every case is a synthetic Word control
// (issue #1660: 576 coarse, 595 fine and 602 round-3 cells) exported by Word
// for Mac 16.113.3 with Save As PDF; `wordWraps` is read from Word's own glyph
// origins. The stub measures each character with the hmtx advance of the face
// Word embedded (fonts[*].advances) and exposes that face's OS/2 xAvgCharWidth,
// so no Word value is restated as a renderer constant.
//
// Table geometry is not part of this rule. The controls' half-point bordered
// fixed cells end Word's line 1pt inside the authored content width (measured
// by the no-space anchors: wrap at C=85.95, fit at 86.00 for an 85pt natural
// line) and borderless cells end at the content width; the stub line width is
// that measured band. Cells authored with automatic East Asian spacing on
// also exercise WORD_EAST_ASIAN_AUTO_SPACE (its gap joins the shrinkable gaps).

function sourceChunks(variant: Variant): string[] {
  if (variant.sourceRuns === 'single') return [variant.text];
  return variant.text.match(/[　-鿿＀-￯]+|[^　-鿿＀-￯]+/gu) ?? [];
}

function kerning(variant: Variant): number | undefined {
  if (variant.kern === 'on') return 0;
  if (variant.kern === 'off') return variant.sizePt + 0.5;
  return undefined;
}

function lineCount(variant: Variant, widthTwips: number) {
  return layoutStubParagraph({
    runs: sourceChunks(variant).map((text) => ({
      text, ascii: variant.ascii, eastAsia: variant.eastAsia, sizePt: variant.sizePt,
      bold: variant.bold, kerning: kerning(variant),
    })),
    environment: {
      __eastAsianDefaultFont: true, compatibilityMode: variant.compatibilityMode,
      ...(variant.characterSpacingControl
        ? { characterSpacingControl: variant.characterSpacingControl } : {}),
      enableOpenTypeFeatures: variant.enableOpenTypeFeatures,
      lineWrapLikeWord6: false,
      autoSpaceDE: variant.autoSpaceDE,
      autoSpaceDN: variant.autoSpaceDN,
    },
    bandPt: widthTwips / 20 - BAND_DEFICIT_PT[variant.borderEighths]!,
    justification: variant.justification,
  });
}

const inScope = VARIANTS.filter((variant) => variant.outOfScope === null);

// Every query and finalization compares the running line summary with a full
// recomputation from the committed items (throws on drift).
beforeAll(() => setMixedSpaceSummaryAssertions(true));
afterAll(() => setMixedSpaceSummaryAssertions(false));
const BIZ = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 8.5, bold: true } as const;
const MODE_14 = { __eastAsianDefaultFont: true, compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' } as const;

describe('WORD_COMPRESSED_SPACE_LINE_FIT controls', () => {
  it('covers every measured cell exactly once', () => {
    expect(VARIANTS.reduce((sum, variant) => sum + variant.widthsTwips.length, 0)).toBe(1773);
    expect(inScope.reduce((sum, variant) => sum + variant.widthsTwips.length, 0)).toBe(1571);
    // Every excluded class names a measured cause outside this rule.
    expect(new Set(VARIANTS.flatMap((variant) => variant.outOfScope
      ? [variant.outOfScope.split(':')[0]] : []))).toEqual(new Set([
      'kerning', 'geometry', 'latin-only', 'unexplained',
    ]));
  });

  it.each(inScope.map((variant) => [
    `${variant.stage} ${variant.document} ${variant.variant}`, variant,
  ] as const))('%s matches every Word wrap outcome', (_label, variant) => {
    const actual = variant.widthsTwips
      .map((width) => (lineCount(variant, width).length > 1 ? '1' : '0'))
      .join('');
    expect(actual).toBe(variant.wordWraps);
  });

  it('fits the issue #1660 cell on one line with 3.5pt spaces', () => {
    // sample-36 A12 equivalent: 107.5pt band, OpenType features on; Word
    // paints four 3.5pt spaces.
    const [line, ...rest] = layoutStubParagraph({
      runs: [{ ...BIZ, text: '甲甲甲甲 + 乙乙 + 丙丙丙丙' }],
      environment: { ...MODE_14, enableOpenTypeFeatures: true },
      bandPt: 107.5,
      justification: 'left',
    });
    expect(rest).toHaveLength(0);
    const spaces = line!.filter((segment) => segment.text.endsWith(' '))
      .map((segment) => segment.width - advancePt(FONTS['BIZ UDGothic|700']!,
        segment.text.trimEnd(), 8.5));
    expect(spaces).toHaveLength(4);
    for (const space of spaces) expect(space).toBeCloseTo(3.5, 6);
  });

  it('narrows the spaces on a linesAndChars grid, each keeping the pitch', () => {
    // The cell above; each of its 16 characters takes the pitch.
    const spaces = (charSpacePt: number, overflow: number) => {
      const lines = layoutStubParagraph({
        runs: [{ ...BIZ, text: '甲甲甲甲 + 乙乙 + 丙丙丙丙' }], environment: MODE_14, justification: 'left',
        bandPt: 110.5 + 16 * charSpacePt - overflow,
        characterGrid: { type: 'linesAndChars', linePitchPt: 18, charSpacePt },
      });
      return lines.length > 1 ? undefined : lines[0]!.filter((segment) => segment.text.endsWith(' '))
        .map((segment) => segment.width - segment.text.length * charSpacePt
          - advancePt(FONTS['BIZ UDGothic|700']!, segment.text.trimEnd(), 8.5));
    };
    for (const pitch of [0, 0.5, -0.25]) {
      const fitted = spaces(pitch, 3);
      expect(fitted, String(pitch)).toHaveLength(4);
      for (const space of fitted!) expect(space).toBeCloseTo(3.5, 6);
      // Half the size of the last ideograph.
      expect(spaces(pitch, 4.5 + Math.abs(pitch))).toBeUndefined();
    }
  });

  it('fits identically when a source run starts inside the terminal cluster', () => {
    // Review probe: round-3 kana + closing-parenthesis class at its first fit
    // (102pt band). Splitting the run before the parenthesis, or before the
    // kana, must not change the partition or the retained space advances.
    const text = '甲甲甲甲  + 乙乙 +  丙丙ｱ）';
    const layout = (chunks: readonly string[]) => layoutStubParagraph({
      runs: chunks.map((chunk) => ({ ...BIZ, text: chunk })),
      environment: MODE_14,
      bandPt: 102,
      justification: 'left',
    });
    const joined = layout([text]);
    expect(joined).toHaveLength(1);
    const visible = (lines: ReturnType<typeof layout>) => lines.map((line) =>
      line.map((segment) => segment.text).join(''));
    const total = (lines: ReturnType<typeof layout>) => lines.map((line) =>
      line.reduce((sum, segment) => sum + segment.width, 0));
    for (const split of [[text.slice(0, -1), text.slice(-1)], [text.slice(0, -2), text.slice(-2)]]) {
      const lines = layout(split);
      expect(visible(lines)).toEqual(visible(joined));
      expect(total(lines)[0]).toBeCloseTo(total(joined)[0]!, 9);
    }
    // One pt narrower Word wraps; joined and split agree there too.
    const narrow = (chunks: readonly string[]) => layoutStubParagraph({
      runs: chunks.map((chunk) => ({ ...BIZ, text: chunk })),
      environment: MODE_14, bandPt: 101, justification: 'left',
    }).map((line) => line.map((segment) => segment.text).join(''));
    expect(narrow([text.slice(0, -1), text.slice(-1)])).toEqual(narrow([text]));
  });

  it('shrinks the spaces for a closing mark before letting it hang', () => {
    const spaces = (chunks: readonly string[], bandPt: number, justification: 'left' | 'both') => {
      const [line] = layoutStubParagraph({
        runs: chunks.map((text) => ({ ...BIZ, text })), environment: MODE_14, bandPt, justification,
        overflowPunct: true,
      });
      expect(line!.map((segment) => segment.text).join('').trimEnd().endsWith('。')).toBe(true);
      return line!.filter((segment) => segment.text.endsWith(' '))
        .map((segment) => segment.width - advancePt(FONTS['BIZ UDGothic|700']!, segment.text.trimEnd(), 8.5));
    };
    for (const justification of ['left', 'both'] as const) {
      // Nine ideographs, three spaces and the half-wide mark: 3.5 pt over the
      // band, of the 6.375 pt the spaces can give up; the same across a seam.
      for (const chunks of [['甲甲甲 甲甲 甲甲 甲甲。乙乙乙'], ['甲甲甲 甲甲 甲甲 甲甲', '。乙乙乙']]) {
        const fitted = spaces(chunks, 90, justification);
        expect(fitted).toHaveLength(3);
        for (const space of fitted) expect(space).toBeCloseTo(4.25 - 3.5 / 3, 6);
      }
      // One space can give up 2.125 of the 4 pt: the mark hangs.
      expect(spaces(['甲甲甲甲甲 甲甲甲甲。乙乙乙'], 81, justification)).toEqual([4.25]);
    }
  });
});

describe('WORD_LINE_END_PUNCTUATION_OVERHANG on mixed lines', () => {
  // BIZ UDGothic 8.5pt: cells of 8.5pt, U+0020 of 4.25pt that narrow to
  // 2.125, marks that give 4.25. Widths of the first line's segments.
  type Run = string | Partial<typeof BIZ> & { text: string } | { text: string; ascii: string; eastAsia: string };
  const first = (runs: readonly Run[], bandPt: number) => layoutStubParagraph({
    runs: runs.map((run) => typeof run === 'string' ? { ...BIZ, text: run } : { ...BIZ, ...run }),
    environment: MODE_14, bandPt, justification: 'left',
  })[0]!;
  const widths = (runs: readonly Run[], bandPt: number) =>
    first(runs, bandPt).map((segment) => [segment.text, segment.width]);

  it('narrows the spaces to their floor before the marks give way', () => {
    const at = (overflow: number) => widths(['甲、甲 乙乙 丙一一一'], 59.5 - overflow);
    const line = (mark: number, space: number) => [['甲、甲', mark], [' ', space], ['乙乙', 17], [' ', space], ['丙', 8.5]];
    expect(at(0)).toEqual(line(25.5, 4.25));
    expect(at(3)).toEqual(line(25.5, 2.75));
    expect(at(4.25)).toEqual(line(25.5, 2.125));
    expect(at(6)).toEqual(line(23.75, 2.125));
    // 丙 stands directly after a space: more than half its size may be over.
    expect(at(8.5)).toEqual(line(21.25, 2.125));
    expect(at(8.6).map(([text]) => text).join('')).toBe('甲、甲 乙乙 ');
  });

  it('narrows each space of a run to the floor of its own face', () => {
    const arial = { text: ' ', ascii: 'Arial', eastAsia: 'Meiryo' };
    const space = advancePt(FONTS['Arial|700']!, ' ', 8.5);
    const floor = 8.5 * FONTS['Arial|700']!.xAvgCharWidth / FONTS['Arial|700']!.unitsPerEm / 2;
    const natural = 17 + 4.25 + space + 8.5;
    const at = (overflow: number) => first(['甲甲 ', arial, '乙一一'], natural - overflow);
    // The wider room gives way first.
    expect(at(1).map((segment) => segment.width)).toEqual([17, 3.25, space, 8.5].map((width) => expect.closeTo(width, 5)));
    const all = 2.125 + space - floor;
    expect(at(all).map((segment) => segment.width)).toEqual([17, 2.125, floor, 8.5].map((width) => expect.closeTo(width, 5)));
    expect(at(all + 0.05).map((segment) => segment.text)).not.toContain('乙');
  });

  it('takes the half of a mark that may hang whole or not at all', () => {
    const total = (text: string, overflow: number, overflowPunct: boolean) => {
      const natural = text.replace(/一+$/u, '').length * 8.5;
      const line = layoutStubParagraph({
        runs: [{ ...BIZ, text }], environment: MODE_14, bandPt: natural - overflow, justification: 'both', overflowPunct,
      })[0]!;
      expect(line.map((segment) => segment.text).join('')).toBe(text.replace(/一+$/u, ''));
      return line.reduce((sum, segment) => sum + segment.width, 0);
    };
    // Up to its half it gives all of it, and the line ends short of its band;
    // one that may not hang gives what is needed.
    for (const overflow of [1, 3, 4.25]) {
      expect(total('甲、甲甲。一一一', overflow, true)).toBe(38.25);
      expect(total('甲、甲甲。一一一', overflow, false)).toBe(42.5 - overflow);
    }
    for (const overflowPunct of [true, false]) {
      // Two marks inside take 8.5 together and leave the last one its cell.
      expect(total('甲、甲、甲甲。一一一', 6, overflowPunct)).toBe(53.5);
      expect(total('甲、甲、甲甲。一一一', 8.5, overflowPunct)).toBe(51);
      // One mark inside takes 4.25: the last one gives way as well.
      expect(total('甲、甲甲。一一一', 6, overflowPunct)).toBe(36.5);
      expect(total('甲、甲甲。一一一', 8.5, overflowPunct)).toBe(34);
    }
  });

  it('hangs the last mark only where the line cannot take it', () => {
    // 甲、甲、甲甲。 is 59.5pt: 8.5 of room inside and 4.25 of the last mark.
    const line = (overflow: number, overflowPunct: boolean) => {
      const [segments] = layoutStubParagraph({
        runs: [{ ...BIZ, text: '甲、甲、甲甲。一一一' }], environment: MODE_14,
        bandPt: 59.5 - overflow, justification: 'both', overflowPunct,
      });
      return [segments!.map((segment) => segment.text).join(''),
        Math.round(segments!.reduce((sum, segment) => sum + segment.width, 0) * 100) / 100];
    };
    for (const overflowPunct of [true, false]) {
      expect(line(8.6, overflowPunct)).toEqual(['甲、甲、甲甲。', 50.9]);
      expect(line(12.7, overflowPunct)).toEqual(['甲、甲、甲甲。', 46.8]);
    }
    // One mark inside: from 8.5pt over the last mark stands past the 29.7pt
    // band with its whole cell, or, where it may not hang, leaves the line.
    const one = (overflowPunct: boolean) => layoutStubParagraph({
      runs: [{ ...BIZ, text: '甲、甲甲。一一一' }], environment: MODE_14, bandPt: 42.5 - 12.6, justification: 'both', overflowPunct,
    })[0]!;
    expect(one(true).reduce((sum, segment) => sum + segment.width, 0)).toBeCloseTo(42.5 - 12.6 + 8.5, 5);
    expect(one(true).map((segment) => segment.text).join('')).toBe('甲、甲甲。');
    expect(one(false).map((segment) => segment.text).join('')).not.toContain('。');
    // Where it may not hang, it gives its half before the marks inside do.
    const inner = (overflowPunct: boolean) => layoutStubParagraph({
      runs: [{ ...BIZ, text: '甲、', ascii: 'Arial' }, { ...BIZ, text: '甲甲。一一一' }], environment: MODE_14,
      bandPt: 42.5 - 6, justification: 'both', overflowPunct,
    })[0]!.map((segment) => segment.width);
    expect(inner(false)[0]).toBeCloseTo(17 - 1.75, 5);
    const two = (overflowPunct: boolean) => layoutStubParagraph({
      runs: [{ ...BIZ, text: '甲、甲、', ascii: 'Arial' }, { ...BIZ, text: '甲甲。一一一' }], environment: MODE_14,
      bandPt: 59.5 - 6, justification: 'both', overflowPunct,
    })[0]!.map((segment) => segment.width);
    expect(two(true)[0]).toBeCloseTo(34 - 6, 5);
    expect(two(false)[0]).toBeCloseTo(34 - 1.75, 5);
  });

  it('keeps balanced spaces and narrows the marks', () => {
    // WORD_BALANCED_SPACE_CELL: the two spaces are 4.25pt and give nothing.
    const at = (overflow: number) => layoutStubParagraph({
      runs: [{ ...BIZ, text: '甲、甲 乙乙 丙一一一' }],
      environment: { ...MODE_14, balanceSingleByteDoubleByteWidth: true }, bandPt: 59.5 - overflow, justification: 'left',
    })[0]!.map((segment) => [segment.text, segment.width]);
    expect(at(3)).toEqual([['甲、甲', 22.5], [' ', 4.25], ['乙乙', 17], [' ', 4.25], ['丙', 8.5]]);
    // 丙 follows a space: more than half its size may be over the end.
    expect(at(4.25).at(-1)![0]).toBe('丙');
    expect(at(4.3).at(-1)![0]).not.toBe('丙');
  });

  it('narrows the single spaces of a Latin line but no balanced pair', () => {
    const line = (text: string, bandPt: number, balance: boolean) => layoutStubParagraph({
      runs: [{ ascii: 'Arial', eastAsia: 'Meiryo', sizePt: 10, bold: true, text }],
      environment: { ...MODE_14, balanceSingleByteDoubleByteWidth: balance }, bandPt, justification: 'left',
    })[0]!;
    /** Whether `text` stays on the line when it is `overflow` too wide. */
    const keeps = (text: string, overflow: number, balance = true) => {
      const width = line(text, 1000, balance).reduce((sum, segment) => sum + segment.width, 0);
      return line(`${text} o o o o`, width - overflow, balance).map((segment) => segment.text).join('').trimEnd() === text;
    };
    // WORD_BALANCED_SPACE_CELL: two spaces of 5pt give nothing.
    expect(keeps('o  o  o  o', -0.01)).toBe(true);
    expect(keeps('o  o  o  o', 0.1)).toBe(false);
    expect(keeps('o  o  o  o', 0.1, false)).toBe(true);
    // The two single spaces give 0.28pt each.
    expect(keeps('o o  o o', 0.5)).toBe(true);
    expect(keeps('o o  o o', 0.6)).toBe(false);
  });

  // WORD_LATIN_LINE_END_ROOM
  it('narrows the spaces of a Latin line only with an East Asian default font or w:wpJustification', () => {
    const line = (environment: object, bandPt: number) => layoutStubParagraph({
      runs: [{ ascii: 'Arial', eastAsia: 'Meiryo', sizePt: 10, bold: true, text: 'o o o o o' }],
      environment: { ...MODE_14, ...environment }, bandPt, justification: 'left',
    })[0]!.map((segment) => segment.text).join('').trimEnd();
    const natural = layoutStubParagraph({
      runs: [{ ascii: 'Arial', eastAsia: 'Meiryo', sizePt: 10, bold: true, text: 'o o o o o' }],
      environment: MODE_14, bandPt: 1000, justification: 'left',
    })[0]!.reduce((sum, segment) => sum + segment.width, 0);
    expect(line({}, natural - 0.5)).toBe('o o o o o');
    expect(line({ __eastAsianDefaultFont: false }, natural - 0.5)).toBe('o o o o');
    expect(line({ __eastAsianDefaultFont: false }, natural)).toBe('o o o o o');
    expect(line({ __eastAsianDefaultFont: false, __wpJustification: true }, natural - 0.5)).toBe('o o o o o');
  });

  it('gives an accented word the same room as a plain one', () => {
    // No control face has these characters; the accented letter takes the
    // high-ANSI slot and parts the word into pieces.
    const key = 'Arial|700';
    const face = FONTS[key]!;
    const fonts = FONTS as Record<string, typeof face>;
    fonts[key] = {
      ...face,
      advances: { ...face.advances, '.': face.advances[' ']!, é: face.advances.o! },
      ink: { ...face.ink, '.': face.ink.o!, é: face.ink.o! },
    };
    try {
      const line = (text: string, bandPt: number, characterSpacingControl: string) => layoutStubParagraph({
        runs: [{ ascii: 'Arial', eastAsia: 'Meiryo', sizePt: 10, bold: true, text }],
        environment: { ...MODE_14, characterSpacingControl }, bandPt, justification: 'left', overflowPunct: true,
      })[0]!;
      const kept = (text: string, rest: string, overflow: number, spacing = 'compressPunctuation') => {
        const natural = line(text, 1000, spacing).reduce((sum, segment) => sum + segment.width, 0);
        return line(text + rest, natural - overflow, spacing).map((segment) => segment.text).join('').trimEnd() === text;
      };
      // Seven spaces give 2.7pt and the mark 2.8pt.
      for (const word of ['oooo', 'oéoo', 'éooo', 'oooé']) {
        const text = `oo oo oo oo oo oo oo ${word}`;
        for (const [overflow, marked, plain] of [[2.5, true, true], [5.4, true, false], [5.6, false, false]] as const) {
          expect(kept(`${text}.`, ' oo oo', overflow), `${word}. ${overflow}`).toBe(marked);
          expect(kept(text, ' oo oo', overflow), `${word} ${overflow}`).toBe(plain);
          // The mark that ends the paragraph stays inside.
          expect(kept(`${text}.`, '', overflow), `${word}. at the end ${overflow}`).toBe(plain);
        }
        expect(kept(`${text}.`, '', 2.7, 'doNotCompress'), `${word}. alone`).toBe(true);
        expect(kept(`${text}.`, '', 2.9, 'doNotCompress'), `${word}. alone`).toBe(false);
      }
    } finally {
      fonts[key] = face;
    }
  });

  it('offers the spaces of every horizontal Latin run', () => {
    const offered = (properties: Partial<DocxTextRun>, environment = {}) => buildStubSegments({
      runs: [{ ascii: 'Arial', eastAsia: 'Meiryo', sizePt: 10, bold: true, text: 'o o', properties }],
      environment: { ...MODE_14, ...environment }, bandPt: 100, justification: 'left',
    }).filter((segment): segment is LayoutTextSeg => 'text' in segment && segment.text.includes(' '))
      .map((segment) => segment.latinSpaceCompressionEligible === true && segment.latinSpaceFloorRatio! > 0);
    for (const properties of [{}, { charSpacing: 1 }, { charSpacing: -0.5 }, { charScale: 0.9 }, { vertAlign: 'super' },
      { vertAlign: 'sub' }] as const) expect(offered(properties), JSON.stringify(properties)).toEqual([true]);
    expect(offered({}, { compatibilityMode: 15 })).toEqual([false]);
    // Upright cells are allocated in another way.
    for (const environment of [{ verticalCJK: true }, { verticalFrameLines: 'upright' }]) {
      expect(offered({}, environment), JSON.stringify(environment)).toEqual([false]);
    }
  });

  it('keeps a Latin word directly after an ideograph while its first letter is inside', () => {
    const last = (overflow: number) => first(['甲、甲、甲 乙11 一一一'], 4 * 8.5 + 8.5 + 4.25 + 17 - overflow)
      .map((segment) => segment.text).join('').trimEnd();
    // 63.75pt with digits of 4.25pt.
    expect(last(4.2)).toBe('甲、甲、甲 乙11');
    expect(last(4.3)).toBe('甲、甲、甲 乙');
    // A mark after the word is not text before it: the spaces and marks take 10.
    expect(first(['甲、甲、甲 11、一一一'], 63.75 - 10).map((segment) => segment.text).join('')).toBe('甲、甲、甲 11、');
  });

  it('breaks spaces of two runs like those of one', () => {
    // Forty spaces give more than the last space and word are wide. The other
    // East Asian face keeps the second space before that word a run of its own.
    const arial = { ascii: 'Arial', eastAsia: 'Meiryo', sizePt: 10, bold: true };
    const wraps = (face: object, bandPt: number) => layoutStubParagraph({
      runs: [{ ...arial, text: 'o '.repeat(40) }, { ...arial, ...face, text: ' ' }, { ...arial, text: 'o o' }],
      environment: MODE_14, bandPt, justification: 'left',
    }).map((line) => line.map((segment) => segment.text).join(''));
    for (let bandPt = 335; bandPt <= 365; bandPt += 0.5) {
      expect(wraps({ eastAsia: 'BIZ UDGothic' }, bandPt), `${bandPt}`).toEqual(wraps({}, bandPt));
    }
  });
});

// Deterministic PRNG (mulberry32) so property cases are reproducible.
function random(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let value = state;
    value = Math.imul(value ^ (value >>> 15), value | 1);
    value ^= value + Math.imul(value ^ (value >>> 7), value | 61);
    return ((value ^ (value >>> 14)) >>> 0) / 4294967296;
  };
}

/** Split points inside visible text only: a U+0020 at a source-run boundary
 * has its own registered seam rule (WORD_SOURCE_RUN_SPACE_SEQUENCE). */
function randomChunks(text: string, next: () => number): string[] {
  const characters = [...text];
  const legal = characters.flatMap((character, index) => index > 0
    && character !== ' ' && characters[index - 1] !== ' ' ? [index] : []);
  const cuts = [...new Set(Array.from({ length: 1 + Math.floor(next() * 3) },
    () => legal[Math.floor(next() * legal.length)]!))].sort((a, b) => a - b);
  return [0, ...cuts].map((start, index) =>
    characters.slice(start, cuts[index] ?? characters.length).join(''));
}

describe('WORD_COMPRESSED_SPACE_LINE_FIT properties', () => {
  const mixed = inScope.filter((variant) => variant.sourceRuns === 'single'
    && /[　-鿿＀-￯]/u.test(variant.text));
  const paragraph = (variant: Variant, chunks: readonly string[], widthTwips: number) =>
    layoutStubParagraph({
      runs: chunks.map((text) => ({
        text, ascii: variant.ascii, eastAsia: variant.eastAsia, sizePt: variant.sizePt,
        bold: variant.bold, kerning: kerning(variant),
      })),
      environment: {
        compatibilityMode: variant.compatibilityMode,
        ...(variant.characterSpacingControl
          ? { characterSpacingControl: variant.characterSpacingControl } : {}),
        enableOpenTypeFeatures: variant.enableOpenTypeFeatures,
        autoSpaceDE: variant.autoSpaceDE,
        autoSpaceDN: variant.autoSpaceDN,
      },
      bandPt: widthTwips / 20 - BAND_DEFICIT_PT[variant.borderEighths]!,
      justification: variant.justification,
    });
  const summary = (lines: ReturnType<typeof paragraph>) => lines.map((line) => ({
    text: line.map((segment) => segment.text).join(''),
    // Per-segment widths are rounded to 1e-6pt by the stub; compare sums at 1e-4.
    width: Number(line.reduce((sum, segment) => sum + segment.width, 0).toFixed(4)),
    compression: Number(line.reduce((sum, segment) => sum + segment.compression, 0).toFixed(4)),
  }));

  it('is invariant under source-run seams inside visible text', () => {
    const next = random(1660);
    let compared = 0;
    for (const variant of mixed) {
      for (const width of variant.widthsTwips) {
        const joined = summary(paragraph(variant, [variant.text], width));
        for (let trial = 0; trial < 3; trial += 1) {
          const chunks = randomChunks(variant.text, next);
          expect(summary(paragraph(variant, chunks, width)), `${variant.variant} ${width} ${chunks.join('|')}`)
            .toEqual(joined);
          compared += 1;
        }
      }
    }
    expect(compared).toBeGreaterThan(3000);
  }, 120_000);

  it('is invariant under seams between and beside terminal closing marks', () => {
    // Review round 5: the terminal cluster (closing marks after the final
    // core character) is excluded alike whether committed or in the candidate.
    const run = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 8.5, bold: true } as const;
    const lines = (chunks: readonly string[], bandPt: number) => layoutStubParagraph({
      runs: chunks.map((text) => ({ ...run, text })),
      environment: { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' },
      bandPt, justification: 'left',
    });
    const view = (result: ReturnType<typeof lines>) => result.map((line) => ({
      text: line.map((segment) => segment.text).join(''),
      width: Number(line.reduce((sum, segment) => sum + segment.width, 0).toFixed(4)),
    }));
    let compared = 0;
    for (const tail of ['ｱ）', 'ｱ））', 'ｱ）））', '丙）', '丙））', '丙）））']) {
      const text = `甲甲甲甲  + 乙乙 +  丙丙${tail}`;
      const characters = [...text];
      for (let bandPt = 94; bandPt <= 112; bandPt += 0.25) {
        const joined = view(lines([text], bandPt));
        for (let cut = characters.length - tail.length - 1; cut < characters.length; cut += 1) {
          const split = [characters.slice(0, cut).join(''), characters.slice(cut).join('')];
          expect(view(lines(split, bandPt)), `${tail} ${bandPt} ${split.join('|')}`).toEqual(joined);
          compared += 1;
        }
      }
    }
    expect(compared).toBeGreaterThan(1000);
  }, 120_000);

  it('decides on the joined character sequence for random seams in mixed punctuation', () => {
    // Review round 6: opening brackets, U+3000, small kana, prolonged sound
    // marks and full-/half-width punctuation, split at random positions over
    // the whole text. Wherever the rule takes part (either form shrinks a
    // space) the partition and every line width must not depend on the seam.
    const run = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 8.5, bold: true } as const;
    const alphabet = [...'丙ｱ（「『【）」』】　ぁゃッー、。，．()A1ｰｧ'];
    const next = random(6060);
    const layout = (chunks: readonly string[], bandPt: number) => layoutStubParagraph({
      runs: chunks.map((text) => ({ ...run, text })),
      environment: { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' },
      bandPt, justification: 'left',
    });
    const view = (lines: ReturnType<typeof layout>) => lines.map((line) => ({
      text: line.map((segment) => segment.text).join(''),
      width: Number(line.reduce((sum, segment) => sum + segment.width, 0).toFixed(4)),
    }));
    const shrinks = (lines: ReturnType<typeof layout>) =>
      lines.some((line) => line.some((segment) => segment.compression > 0));
    let engaged = 0;
    for (let trial = 0; trial < 2500; trial += 1) {
      const tail = Array.from({ length: 2 + Math.floor(next() * 5) },
        () => alphabet[Math.floor(next() * alphabet.length)]!).join('');
      const text = `甲甲甲甲  + 乙乙 +  丙丙${tail}`;
      const characters = [...text];
      const cut = 1 + Math.floor(next() * (characters.length - 1));
      const split = [characters.slice(0, cut).join(''), characters.slice(cut).join('')];
      const bandPt = 92 + Math.round(next() * 88) / 4;
      const joined = layout([text], bandPt);
      const separate = layout(split, bandPt);
      if (!shrinks(joined) && !shrinks(separate)) continue;
      engaged += 1;
      expect(view(separate), `${bandPt} ${split.join('|')}`).toEqual(view(joined));
    }
    expect(engaged).toBeGreaterThan(300);
  }, 120_000);

  it('gives way only for the Latin word that crosses the line end, with marks as without', () => {
    const face = FONTS['BIZ UDGothic|700']!;
    const lines = (text: string, bandPt: number) => layoutStubParagraph({
      runs: [{ ...BIZ, text }], environment: MODE_14, bandPt, justification: 'left',
    }).map((line) => line.map((segment) => segment.text).join('').trimEnd());
    // The spaces (and marks) have room for both short words.
    for (const head of ['甲甲 A A A A A A A A', '甲、甲、甲 A A A A A A A A']) {
      const text = `${head} B`, natural = advancePt(face, head, 8.5);
      expect(lines(text, natural), head).toEqual([text]);
      expect(lines(text, natural - 0.1), head).toEqual([head, 'B']);
    }
  });

  it('keeps the measured Latin-terminal control seam-invariant', () => {
    // Review round 2: `ABCD` split as `A` / `BCD` at the 106.25pt band.
    const variant = mixed.find((item) => item.variant === 'cap-latin-word')!;
    const text = variant.text;
    const split = [text.slice(0, -3), text.slice(-3)];
    for (const width of variant.widthsTwips) {
      expect(summary(paragraph(variant, split, width))).toEqual(
        summary(paragraph(variant, [text], width)));
    }
    // Word's first fit (authored 107.25pt, the measured 106.25pt band).
    expect(paragraph(variant, split, 2145)).toHaveLength(1);
  });

  it('shrinks exactly the overflow, equally per space, never below the floor', () => {
    let compressedLines = 0;
    for (const variant of mixed) {
      for (const width of variant.widthsTwips) {
        const band = width / 20 - BAND_DEFICIT_PT[variant.borderEighths]!;
        for (const line of paragraph(variant, [variant.text], width)) {
          const placed = line.reduce((sum, segment) => sum + segment.width, 0);
          const reduction = line.reduce((sum, segment) => sum + segment.compression, 0);
          if (reduction === 0) {
            expect(placed).toBeLessThanOrEqual(band + 1e-9);
            continue;
          }
          compressedLines += 1;
          // Placed advances end exactly at the band: no excess contraction.
          expect(placed).toBeCloseTo(band, 5);
          const perSpace = line.filter((segment) => segment.compression > 0)
            .map((segment) => segment.compression / (segment.text.length - segment.text.trimEnd().length));
          for (const value of perSpace) expect(value).toBeCloseTo(perSpace[0]!, 5);
        }
      }
    }
    expect(compressedLines).toBeGreaterThan(300);
  }, 120_000);

  it('accounts spaces committed after the line was first shrunk', () => {
    // Review round 2: a gap added after an admission must not restore a
    // reduction that was never applied to it. 甲 admits by shrinking, then
    // `+ ` (a new gap) and 乙 follow on the same run.
    const run = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 8.5, bold: true } as const;
    const text = '甲甲甲甲 + 乙乙 + 丙丙丙丙';
    for (const chunks of [
      [text], ['甲甲甲甲 + 乙乙 ', '+ 丙丙丙丙'], ['甲甲甲甲 +', ' 乙乙 + 丙丙丙丙'],
      // Space-only runs committed after the admitting ideograph.
      [text, ' ', ' '], [`${text} `, '丙'],
    ]) {
      const lines = layoutStubParagraph({
        runs: chunks.map((chunk) => ({ ...run, text: chunk })),
        environment: { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' },
        bandPt: 106.25, justification: 'left',
      });
      // Line one holds the whole text; its visible advance ends exactly at the
      // band, a line-end space keeps its natural advance, and every inner
      // space shrinks by the same 1.0625pt (4.25pt over four spaces).
      const first = lines[0]!;
      expect(first.map((segment) => segment.text).join('').trimEnd()).toBe(text);
      const end = first.at(-1)!;
      const lineEndSpace = end.compression === 0
        ? 4.25 * (end.text.length - end.text.trimEnd().length) : 0;
      const placed = first.reduce((sum, segment) => sum + segment.width, 0) - lineEndSpace;
      expect(placed).toBeCloseTo(106.25, 5);
      const inner = first.filter((segment) => segment.compression > 0);
      expect(inner).toHaveLength(4);
      for (const segment of inner) expect(segment.compression).toBeCloseTo(1.0625, 9);
    }
  });
});

describe('WORD_COMPRESSED_SPACE_LINE_FIT work', () => {
  it('reads the committed line a bounded number of times per commit', () => {
    // Review round 3 stress shape: `甲 ` + n × `AB ` + `AB` on one line whose
    // band is less than the last word short of the natural advance, so that
    // word is admitted by shrinking.
    setMixedSpaceSummaryAssertions(false);
    try {
      const run = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 8.5, bold: true } as const;
      const work = (count: number) => {
        const text = `甲 ${'AB '.repeat(count)}AB`;
        const runs = [{ ...run, text }];
        const environment = { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' };
        const natural = layoutStubParagraph({ runs, environment, bandPt: 1e7, justification: 'left' })[0]!
          .reduce((sum, segment) => sum + segment.width, 0);
        mixedSpaceSummaryWork(true);
        const lines = layoutStubParagraph({
          runs, environment, bandPt: natural - 8.5, justification: 'left',
        });
        expect(lines).toHaveLength(1);
        return mixedSpaceSummaryWork(true);
      };
      const small = work(250);
      const large = work(1000);
      // Linear: 4n words need about 4x the reads (a full rescan per query
      // would need about 16x).
      expect(large / small).toBeLessThan(5);
      expect(large).toBeLessThan(40 * 1000);

      // Review round 4: whitespace-heavy lines of separate space-only runs,
      // with and without East Asian text, fitting naturally or by shrinking.
      const spaced = (count: number, lead: string, shrink: boolean) => {
        const runs = [
          ...(lead ? [{ ...run, text: lead }] : []),
          ...Array.from({ length: count }, (_, index) => ({ ...run, text: index % 2 ? ' ' : 'AB' })),
          { ...run, text: 'AB' },
        ];
        const environment = { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' };
        const natural = layoutStubParagraph({ runs, environment, bandPt: 1e7, justification: 'left' })[0]!
          .reduce((sum, segment) => sum + segment.width, 0);
        mixedSpaceSummaryWork(true);
        layoutStubParagraph({
          runs, environment, justification: 'left',
          bandPt: shrink ? natural - 0.85 * (count / 2) * (4.25 - 8.5 / 4) : natural + 10,
        });
        return mixedSpaceSummaryWork(true);
      };
      // Leading whitespace: a line holding only separate space runs.
      const leading = (count: number, lead: string) => {
        const runs = [
          ...Array.from({ length: count }, () => ({ ...run, text: ' ' })),
          { ...run, text: `${lead}AB` },
        ];
        mixedSpaceSummaryWork(true);
        layoutStubParagraph({
          runs, justification: 'left', bandPt: 50,
          environment: { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' },
        });
        return mixedSpaceSummaryWork(true);
      };
      for (const lead of ['甲', '']) {
        expect(leading(2000, lead) / leading(500, lead), `leading ${lead || 'latin'}`).toBeLessThan(5);
      }

      // Review round 5: runs of closing punctuation. Outside the rule's scope
      // (mode 15, omitted mode, doNotCompress) the projection does no work;
      // inside it the extra work grows linearly with the text.
      const closing = (count: number, lead: string, environment: Record<string, unknown>) => {
        mixedSpaceSummaryWork(true);
        layoutStubParagraph({
          runs: [{ ...run, text: `${lead}AB ` }, { ...run, text: '）'.repeat(count) }],
          environment, bandPt: 100, justification: 'left',
        });
        return mixedSpaceSummaryWork(true);
      };
      for (const environment of [
        { compatibilityMode: 15, characterSpacingControl: 'compressPunctuation' },
        { characterSpacingControl: 'compressPunctuation' },
        { compatibilityMode: 14, characterSpacingControl: 'doNotCompress' },
      ]) {
        expect(closing(1000, '甲', environment), JSON.stringify(environment)).toBe(0);
      }
      for (const lead of ['甲', '']) {
        const inScope14 = { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' };
        const n = closing(250, lead, inScope14);
        const n4 = closing(1000, lead, inScope14);
        expect(n4 / n, `closing ${lead || 'latin'}`).toBeLessThan(6);
      }
      for (const lead of ['甲', '']) {
        for (const shrink of [true, false]) {
          const n = spaced(500, lead, shrink);
          const n4 = spaced(2000, lead, shrink);
          expect(n4 / n, `${lead || 'latin'} shrink=${shrink}`).toBeLessThan(5);
          expect(n4, `${lead || 'latin'} shrink=${shrink}`).toBeLessThan(20 * 2000);
        }
      }
    } finally {
      setMixedSpaceSummaryAssertions(true);
    }
  }, 120_000);
});

describe('WORD_COMPRESSED_SPACE_LINE_FIT scope cost', () => {
  it('measures Latin-only paragraphs exactly as often as outside the rule', () => {
    // Review round 6: Latin-only text in scope (mode 14 + compressPunctuation)
    // follows main's path. Mode 15 keeps the same Latin projection and has no
    // mixed-script rule, so its glyph-measurement count is main's.
    const run = { ascii: 'Arial', eastAsia: 'Arial', sizePt: 8.5, bold: true } as const;
    const measure = (mode: number, runs: readonly string[], bandPt: number) => {
      stubMeasurements(true);
      layoutStubParagraph({
        runs: runs.map((text) => ({ ...run, text })),
        environment: { compatibilityMode: mode, characterSpacingControl: 'compressPunctuation' },
        bandPt, justification: 'left', freshServices: true,
      });
      return stubMeasurements(true);
    };
    for (const runs of [
      [`${'AV To '.repeat(400)}AV`],
      Array.from({ length: 400 }, (_, index) => (index % 2 ? 'To ' : 'A')),
      Array.from({ length: 400 }, (_, index) => (index % 3 ? ' ' : 'AV')),
    ]) {
      for (const bandPt of [100, 233.3, 468]) {
        const latin14 = measure(14, runs, bandPt);
        expect(latin14).toBeGreaterThan(0);
        expect(latin14, `${runs.length} runs, ${bandPt}pt`).toBe(measure(15, runs, bandPt));
      }
    }
  }, 120_000);
});

describe('WORD_COMPRESSED_SPACE_LINE_FIT and U+3000', () => {
  // Review round 7: no Word control measured U+3000, so a paragraph holding
  // one keeps compression disabled. Joined expectations were produced by
  // origin/main 4a387ebcb (BIZ UDGothic bold 8.5pt, mode 14,
  // compressPunctuation), their widths since
  // WORD_LINE_END_PUNCTUATION_OVERHANG with natural cells but for the overflow
  // of a line, which a closing mark at its end takes up to half of its cell;
  // formatting-only seams use that same joined input.
  const MAIN: readonly Readonly<{
    chunks: readonly string[];
    band: number;
    main: readonly (readonly [string, number])[];
  }>[] = [{"chunks": ["甲甲甲甲  + 乙乙 +  丙丙、）　　("], "band": 108.5, "main": [["甲甲甲甲  + 乙乙 +  丙", 93.5], ["丙、）　　(", 46.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙、）　", "　("], "band": 108.5, "main": [["甲甲甲甲  + 乙乙 +  丙", 93.5], ["丙、）　　(", 46.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　(，　【ーｱ，」　"], "band": 109.25, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["(，　【ーｱ，」　", 68]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　(，　", "【ーｱ，」　"], "band": 109.25, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["(，　【ーｱ，」　", 68]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　(，　【", "ーｱ，」　"], "band": 109.25, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["(，　【ーｱ，」　", 68]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　(，　【ー", "ｱ，」　"], "band": 109.25, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["(，　【ーｱ，」　", 68]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　(，　【ーｱ", "，」　"], "band": 109.25, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["(，　【ーｱ，」　", 68]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　(，　【ーｱ，", "」　"], "band": 109.25, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["(，　【ーｱ，」　", 68]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　(，　【ーｱ，」", "　"], "band": 109.25, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["(，　【ーｱ，」　", 68]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙．1，ｱ。　丙ゃ　"], "band": 120, "main": [["甲甲甲甲  + 乙乙 +  丙丙．1，", 120], ["ｱ。　丙ゃ　", 46.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙．1，ｱ。　", "丙ゃ　"], "band": 120, "main": [["甲甲甲甲  + 乙乙 +  丙丙．1，", 120], ["ｱ。　丙ゃ　", 46.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙．1，ｱ。　丙", "ゃ　"], "band": 120, "main": [["甲甲甲甲  + 乙乙 +  丙丙．1，", 120], ["ｱ。　丙ゃ　", 46.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙．1，ｱ。　丙ゃ", "　"], "band": 120, "main": [["甲甲甲甲  + 乙乙 +  丙丙．1，", 120], ["ｱ。　丙ゃ　", 46.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙】1　　『"], "band": 107.75, "main": [["甲甲甲甲  + 乙乙 +  丙丙】", 107.75], ["1　　『", 29.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙】1　", "　『"], "band": 107.75, "main": [["甲甲甲甲  + 乙乙 +  丙丙】", 107.75], ["1　　『", 29.75]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　　("], "band": 108.5, "main": [["甲甲甲甲  + 乙乙 +  丙丙　　", 119], ["(", 4.25]]}, {"chunks": ["甲甲甲甲  + 乙乙 +  丙丙　", "　("], "band": 108.5, "main": [["甲甲甲甲  + 乙乙 +  丙丙　", 110.5], ["　(", 12.75]]}];
  const run = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 8.5, bold: true } as const;
  const groups = [...new Map(MAIN.map(item => [item.chunks.join(''), item])).keys()];
  it.each(groups)('%s keeps compression disabled with transparent source seams', text => {
    const whole = MAIN.find(item => item.chunks.length === 1 && item.chunks[0] === text)!;
    for (const item of MAIN.filter(item => item.chunks.join('') === text)) {
      const lines = layoutStubParagraph({
        runs: item.chunks.map((text) => ({ ...run, text })),
        environment: { compatibilityMode: 14, characterSpacingControl: 'compressPunctuation' },
        bandPt: item.band, justification: 'left',
      });
      expect(lines.map((line) => [
        line.map((segment) => segment.text).join(''),
        Number(line.reduce((sum, segment) => sum + segment.width, 0).toFixed(4)),
      ])).toEqual(whole.main);
      expect(lines.every((line) => line.every((segment) => segment.compression === 0))).toBe(true);
    }
  });
});

describe('WORD_COMPRESSED_SPACE_LINE_FIT outside its measured inputs', () => {
  // Targeted VRT: the 23 out-of-scope cells where the rule moved away from
  // Word. With autospace enabled beside an ideograph, the paragraph keeps
  // main's line breaker; Word and main both wrap every one of these cells.
  const CELLS: readonly (readonly [string, string, string, readonly number[]])[] = [
    ['coarse', 'controls-1660-c14-coarse.docx', 'latin-adjacent-on', [2082]],
    ['coarse', 'controls-1660-c14-coarse.docx', 'digit-adjacent-on', [2082]],
    ['fine', 'controls-1660-c14-fine-compressPunctuation.docx', 'latin-adjacent-on',
      Array.from({ length: 21 }, (_, index) => 2082 + index)],
  ];
  it.each(CELLS.flatMap(([stage, document, name, widths]) => widths.map((width) => [
    `${stage} ${name} ${width}`, stage, document, name, width,
  ] as const)))('%s wraps like main and Word', (_label, stage, document, name, width) => {
    const variant = VARIANTS.find((item) =>
      item.stage === stage && item.document === document && item.variant === name)!;
    const index = variant.widthsTwips.indexOf(width);
    expect(index).toBeGreaterThanOrEqual(0);
    expect(variant.wordWraps[index]).toBe('1');
    const lines = lineCount(variant, width);
    expect(lines.length).toBeGreaterThan(1);
    expect(lines.every((line) => line.every((segment) => segment.compression === 0))).toBe(true);
  });
});

vi.mock('./line-breaker/mixed-space-fit.js', async (importOriginal) => {
  const { instrumentMixedSpace } = await import('./test-support/mixed-space-fit.test-support.js');
  return instrumentMixedSpace(await importOriginal<typeof import('./line-breaker/mixed-space-fit.js')>());
});
