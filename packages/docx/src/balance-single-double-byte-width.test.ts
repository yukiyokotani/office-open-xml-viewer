import { compatProfile } from './test-support/compat-environment.test-support.js';
import { describe, expect, it } from 'vitest';
import { DEFAULT_KINSOKU_RULES } from '@silurus/ooxml-core';
import {
  buildSegments,
  layoutLines,
  segAdvanceWidth,
  type LayoutTextSeg,
  type LineLayoutEnvironment,
} from './line-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { BodyElement, DocRun, DocxDocumentModel, SectionProps } from './types.js';

function measureContext(): CanvasRenderingContext2D {
  return {
    font: '',
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText(text: string) {
      const width = [...text].reduce((sum, character) => {
        if (character === '\u4e00') return sum + 10;
        if (character === ' ') return sum + 3;
        return sum + 5;
      }, 0);
      return {
        width,
        actualBoundingBoxAscent: 8,
        actualBoundingBoxDescent: 2,
        fontBoundingBoxAscent: 8,
        fontBoundingBoxDescent: 2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

function model(): DocxDocumentModel {
  return {
    section: {},
    body: [],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as unknown as DocxDocumentModel;
}

function textRun(text: string): DocRun {
  return {
    type: 'text',
    text,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontSize: 10,
    color: null,
    fontFamily: 'Test Latin',
    fontFamilyEastAsia: 'Test East Asia',
    isLink: false,
    background: null,
    vertAlign: null,
  } as unknown as DocRun;
}

function laidOutTextLines(
  runs: readonly DocRun[],
  grid: Parameters<typeof layoutLines>[10],
  width = 2,
): string[] {
  const lines = layoutLines(
    measureContext(), textSegments(runs), width, 0, 1, [], undefined, {}, 0,
    DEFAULT_KINSOKU_RULES, grid, 36, width, false,
  );
  return lines.map((line) =>
    line.segments.filter((segment): segment is LayoutTextSeg => 'text' in segment)
      .map((segment) => segment.text)
      .join(''));
}

function environment(enabled: boolean): LineLayoutEnvironment {
  return {
    pageIndex: 0,
    totalPages: 1,
    horizontalLineFlow: true,
    compat: compatProfile({ balanceSingleByteDoubleByteWidth: enabled }),
    layoutServices: createLayoutServices(model(), { measureContext: measureContext() }),
  };
}

function textSegments(runs: readonly DocRun[], enabled = true): LayoutTextSeg[] {
  return buildSegments(runs, environment(enabled))
    .filter((segment): segment is LayoutTextSeg => 'text' in segment);
}

describe('ECMA-376 §17.15.3.3 single-byte/double-byte width balance', () => {
  it('applies half of linesAndChars charSpace to SBCS and the full delta to DBCS', () => {
    const [latin, ideographicSpace, eastAsian] = textSegments([
      textRun('AB'),
      textRun('\u3000'),
      textRun('日本'),
    ]);
    const grid = { type: 'linesAndChars', linePitchPt: 12, charSpacePt: -2 };

    expect(latin.widthBalanceGridDeltaFactor).toBe(0.5);
    // U+3000 follows the kana of its face, which nothing establishes here.
    expect(ideographicSpace.widthBalanceGridDeltaFactor).toBe(1);
    expect(eastAsian.widthBalanceGridDeltaFactor).toBe(1);
    expect(segAdvanceWidth(latin, 10, grid, 1)).toBe(8);
    expect(segAdvanceWidth(ideographicSpace, 10, grid, 1)).toBe(8);
    expect(segAdvanceWidth(eastAsian, 20, grid, 1)).toBe(16);
  });

  it('keeps U+3000 separate from adjacent CJK text', () => {
    expect(textSegments([textRun('日\u3000本')]).map((segment) => [
      segment.text,
      segment.widthBalanceGridDeltaFactor,
    ])).toEqual([
      ['日', 1],
      ['\u3000', 1],
      ['本', 1],
    ]);
  });

  it('preserves ideographic-space hanging on a line-only document grid', () => {
    const segments = textSegments([textRun('申\u3000請\u3000事\u3000項')]);
    expect(segments.map((segment) => [segment.text, segment.joinPrev ?? false])).toEqual([
      ['申', false],
      ['\u3000', true],
      ['請', false],
      ['\u3000', true],
      ['事', false],
      ['\u3000', true],
      ['項', false],
    ]);

    const lines = layoutLines(
      measureContext(), segments, 4, 0, 1, [], undefined, {}, 0,
      DEFAULT_KINSOKU_RULES, { type: 'lines', linePitchPt: 18 }, 36, 4, false,
    );
    const lineTexts = lines.map((line) =>
      line.segments.filter((segment): segment is LayoutTextSeg => 'text' in segment)
        .map((segment) => segment.text)
        .join(''));
    expect(lineTexts.map((text) => [...text][0])).toEqual(['申', '請', '事', '項']);
    expect(lineTexts.some((text) => [...text].every((character) => character === '\u3000')))
      .toBe(false);
  });

  it.each([-2, 2])(
    'preserves ideographic-space hanging with linesAndChars charSpace %s',
    (charSpacePt) => {
      const lines = laidOutTextLines(
        [textRun('申\u3000請\u3000事\u3000項')],
        { type: 'linesAndChars', linePitchPt: 18, charSpacePt },
      );
      expect(lines.map((text) => [...text][0])).toEqual(['申', '請', '事', '項']);
      expect(lines.some((text) => [...text].every((character) => character === '\u3000')))
        .toBe(false);
    },
  );

  it('preserves hanging when the run opts out of the character grid', () => {
    const run = { ...textRun('申\u3000請\u3000事'), snapToGrid: false } as DocRun;
    const lines = laidOutTextLines(
      [run],
      { type: 'linesAndChars', linePitchPt: 18, charSpacePt: -2 },
    );
    expect(lines).toEqual(['申\u3000', '請\u3000', '事']);
  });

  it('does not detach a paragraph-final U+3000 tail from its ruby source run', () => {
    const run = {
      ...textRun('見出し\u3000\u3000'),
      ruby: { text: 'みだし', fontSizePt: 5 },
    } as DocRun;
    const segments = textSegments([run]);
    expect(segments.map((segment) => [segment.text, segment.ruby !== undefined])).toEqual([
      ['見出し', true],
      ['\u3000\u3000', false],
    ]);

    const lines = layoutLines(
      measureContext(), segments, 20, 0, 1, [], undefined, {}, 0,
      DEFAULT_KINSOKU_RULES, { type: 'lines', linePitchPt: 18 }, 36, 20, false,
    );
    expect(lines.map((line) => line.segments
      .filter((segment): segment is LayoutTextSeg => 'text' in segment)
      .map((segment) => segment.text)
      .join(''))).toEqual(['見出し\u3000\u3000']);
    expect(segments.some((segment) => segment.paragraphFinalIdeographicSpaceTail === true))
      .toBe(false);
  });

  it('balances two or more authored U+0020 spaces against half an ideographic cell', () => {
    const [spaced] = textSegments([textRun('Anchor  ')]);

    expect(spaced.widthBalanceSpaceSequence).toBe(true);
    expect(spaced.widthBalanceSpaceAdjustmentPt).toBe(2);
    // Natural 36pt + two × (5pt half-cell - 3pt natural space).
    expect(segAdvanceWidth(spaced, 36, undefined, 1)).toBe(40);
  });

  it('keeps one space between Latin characters at its natural advance', () => {
    const [spaced] = textSegments([textRun('Anchor next')]);

    expect(spaced.widthBalanceSpaceSequence).toBeUndefined();
    expect(segAdvanceWidth(spaced, 33, undefined, 1)).toBe(33);
  });

  /** The U+0020 of every segment, `=` for half a cell and `-` for natural. */
  const spaces = (runs: readonly unknown[], enabled = true): string => textSegments(runs as DocRun[], enabled)
    .map((segment) => segment.text.replace(/[^ ]/gu, '')
      .replace(/ /gu, segment.widthBalanceSpaceAdjustmentPt === undefined ? '-' : '=')).join('');

  it.each([
    ['an ideograph after it', 'A \u6c38', '='],
    ['an ideograph before it', '\u6c38 A', '='],
    ['a full-width mark', 'A \uff08', '='],
    ['half-width kana', '\uff71 A', '='],
    ['ideographs and Latin words in one line', '\u6c38 A B \u6c38 A', '=-=='],
    ['a symbol in the Latin font', 'A \u203b A', '--'],
    ['a no-break space after it', 'A \u00a0A', '='],
    ['the start of the paragraph', ' A B', '=-'],
  ])('gives a single space half a cell beside %s', (_name, text, expected) => {
    expect(spaces([textRun(text)])).toBe(expected);
    expect(spaces([textRun(text)], false)).toBe(expected.replace(/=/gu, '-'));
  });

  it('follows the font slot of a character, not the character', () => {
    const hinted = { ...textRun('\u203b'), fontHint: 'eastAsia' };
    expect(spaces([textRun('A '), hinted, textRun(' A')])).toBe('==');
  });

  it('gives the spaces beside a tab, a picture and a manual break half a cell', () => {
    const picture = { type: 'image', imagePath: 'p.png', mimeType: 'image/png', widthPt: 10, heightPt: 10 };
    const lineBreak = { type: 'break', breakType: 'line' };
    expect(spaces([textRun('A \t B C')])).toBe('==-');
    expect(spaces([textRun('A '), picture, textRun(' B C')])).toBe('==-');
    expect(spaces([textRun('A '), lineBreak, textRun(' B C')])).toBe('==-');
  });

  it('gives the space beside a note reference mark half a cell', () => {
    const mark = { ...textRun('1'), noteRef: { kind: 'footnote', id: '1' } };
    expect(spaces([textRun('A'), mark, textRun(' B C')])).toBe('=-');
    expect(spaces([textRun('A '), mark, textRun('B C')])).toBe('=-');
  });

  it('looks through the anchor character of a floating picture', () => {
    const anchor = { type: 'image', imagePath: 'p.png', mimeType: 'image/png', widthPt: 10, heightPt: 10,
      anchor: true, anchorXPt: 0, anchorYPt: 0, wrapMode: 'none' };
    expect(spaces([textRun('A'), anchor, textRun(' B')])).toBe('-');
    expect(spaces([textRun('A '), anchor, textRun('B')])).toBe('-');
    expect(spaces([textRun('A '), anchor, textRun(' B')])).toBe('==');
  });

  it('adds the run spacing twice to a half-cell space, unscaled', () => {
    const spaced = { ...textRun('\u6c38 A B'), charSpacing: 1, charScale: 2 };
    const half = textSegments([spaced]).find((segment) => segment.widthBalanceSpaceSequence)!;
    expect(half.text).toBe(' ');
    // 2 × 5pt of half cell and twice 1pt of spacing.
    expect(segAdvanceWidth(half, 3, undefined, 1)).toBe(12);
  });

  it('does not balance an ordinary singleton before a separate authored pair', () => {
    const segments = textSegments([textRun('A B  ')]);

    expect(segments.map((segment) => [
      segment.text,
      segment.widthBalanceSpaceSequence ?? false,
    ])).toEqual([
      ['A ', false],
      ['B  ', true],
    ]);
    expect(segAdvanceWidth(segments[0], 8, undefined, 1)).toBe(8);
    expect(segAdvanceWidth(segments[1], 11, undefined, 1)).toBe(15);
  });

  it('recognizes one consecutive space sequence across source-run boundaries', () => {
    const segments = textSegments([
      textRun('Anchor '),
      textRun(' '),
      textRun('Target'),
    ]);

    expect(segments.map((segment) => [
      segment.text,
      segment.widthBalanceSpaceSequence ?? false,
    ])).toEqual([
      ['Anchor  ', true],
      ['Target', false],
    ]);
  });

  it('does not change either grid pitch or spaces when the setting is absent', () => {
    const [spaced] = textSegments([textRun('Anchor  ')], false);
    const grid = { type: 'linesAndChars', linePitchPt: 12, charSpacePt: -2 };

    expect(spaced.widthBalanceGridDeltaFactor).toBeUndefined();
    expect(spaced.widthBalanceSpaceSequence).toBeUndefined();
    expect(segAdvanceWidth(spaced, 36, grid, 1)).toBe(20);
  });

  it('does not layer the observed space-cell projection over snapToChars allocation', () => {
    const [spaced] = textSegments([textRun('Anchor  ')]);
    const grid = {
      type: 'snapToChars',
      linePitchPt: 12,
      charSpacePt: -2,
      characterPitchPt: 5,
    };

    expect(spaced.widthBalanceSpaceSequence).toBe(true);
    expect(segAdvanceWidth(spaced, 36, grid, 1)).toBe(36);
  });

  it('keeps complex-script text outside the evidence-bounded Word projection', () => {
    const [complex] = textSegments([{
      ...textRun('مرحبا  '),
      cs: true,
      rtl: true,
    } as DocRun]);
    const grid = { type: 'linesAndChars', linePitchPt: 12, charSpacePt: -2 };

    expect(complex.script).toBe('complexScript');
    expect(complex.widthBalanceGridDeltaFactor).toBeUndefined();
    expect(complex.widthBalanceSpaceSequence).toBeUndefined();
    // The preexisting complex-script character-grid route owns the full delta;
    // the width-balance observation neither halves it nor rewrites its spaces.
    expect(segAdvanceWidth(complex, 36, grid, 1)).toBe(22);

    const mixed = textSegments([{
      ...textRun('م\u3000ر'),
      cs: true,
      rtl: true,
    } as DocRun]);
    expect(mixed.map((segment) => segment.text)).toEqual(['م\u3000ر']);
  });

  it.each([
    ['Arabic', 'مرحبا'],
    ['Devanagari', 'नमस्ते'],
  ] as const)('keeps non-matrix %s scalars on the preexisting grid route', (_name, text) => {
    const [enabled] = textSegments([textRun(text)]);
    const [disabled] = textSegments([textRun(text)], false);
    const grid = { type: 'linesAndChars', linePitchPt: 12, charSpacePt: -2 };

    expect(enabled.widthBalanceGridDeltaFactor).toBeUndefined();
    expect(segAdvanceWidth(enabled, 10, grid, 1))
      .toBe(segAdvanceWidth(disabled, 10, grid, 1));
  });
});

describe('WORD_BALANCED_SPACE_CELL in justified lines', () => {
  /** Ideographs 1em, U+0020 0.25em, everything else 0.5em, at 10pt. */
  const advance = (text: string, px: number) => [...text].reduce((sum, character) => sum
    + px * (character === ' ' ? 0.25 : character >= '\u3000' ? 1 : 0.5), 0);
  function canvas(): CanvasRenderingContext2D {
    const context = {
      font: '10px serif', letterSpacing: '0px',
      measureText: (text: string) => {
        const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(context.font)?.[1] ?? '10');
        return { width: advance(text, px), fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2,
          actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2 } as TextMetrics;
      },
    };
    return context as unknown as CanvasRenderingContext2D;
  }
  /** The first line of a justified paragraph `bandPt` wide: its characters and
   * the distance of each to the next. */
  function firstLine(text: string, bandPt: number, compatibilityMode: number) {
    const paragraph = {
      type: 'paragraph', alignment: 'both', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      runs: [{ ...textRun(text), fontSize: 10 }], defaultFontSize: 10, defaultFontFamily: 'Any Latin',
      autoSpaceDE: false, autoSpaceDN: false,
    } as unknown as BodyElement;
    const section = {
      pageWidth: bandPt + 40, pageHeight: 400, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps;
    const node = layoutBodyModel([paragraph], section, canvas(), {},
      { compatibilityMode, balanceSingleByteDoubleByteWidth: true }).pages[0]!.layers.body[0]!;
    if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
    const all = node.lines[0]!.placements
      .filter((placement) => placement.kind === 'text')
      .flatMap((placement) => placement.clusters.map((cluster, index) => ({
        character: [...placement.text][index]!,
        xPt: placement.origin.xPt + cluster.offset.xPt,
      }))).sort((a, b) => a.xPt - b.xPt);
    return { text: all.map(({ character }) => character).join('').trimEnd(), all };
  }

  it('narrows the natural spaces only, and counts only them', () => {
    // 80pt of letters, two natural spaces and two half cells: 95pt. Mode 15
    // admits a quarter of the spaces that can narrow: 1.25pt of 5pt.
    const text = 'aaaa bbbb cccc  dddd eeee';
    expect(firstLine(text, 94, 15).text).toBe('aaaa bbbb cccc  dddd');
    expect(firstLine(text, 93.5, 15).text).toBe('aaaa bbbb cccc');
    const { all } = firstLine(text, 94, 15);
    const gap = (from: number, to: number) => all[to]!.xPt - all[from]!.xPt - 5;
    expect(gap(3, 5)).toBeCloseTo(2, 6);
    expect(gap(8, 10)).toBeCloseTo(2, 6);
    expect(gap(13, 16)).toBeCloseTo(10, 6);
  });

  it.each([14, 15])('stretches half-cell spaces up to the margin in mode %i', (compatibilityMode) => {
    // 60pt of letters and two pairs of half cells leave 10pt of the band.
    const { text, all } = firstLine('aaaa  bbbb  cccc  dddd', 90, compatibilityMode);
    expect(text).toBe('aaaa  bbbb  cccc');
    const visible = all.filter(({ character }) => character !== ' ');
    expect(visible[4]!.xPt - visible[3]!.xPt).toBeCloseTo(5 + 10 + 5, 6);
    expect(visible.at(-1)!.xPt).toBeCloseTo(20 + 90 - 5, 6);
  });

  it('widens the natural spaces of a mode 15 line first, and then the half cells as much as them', () => {
    // 60pt of letters, one natural space and two half cells leave 6pt: 1.25pt
    // for the natural space (WORD_JUSTIFIED_STRETCH_ORDER) and three equal parts.
    const part = (6 - 1.25) / 3;
    const { text, all } = firstLine('aaaa bbbb  cccc dddddddd', 78.5, 15);
    expect(text).toBe('aaaa bbbb  cccc');
    const visible = all.filter(({ character }) => character !== ' ');
    expect(visible[4]!.xPt - visible[3]!.xPt).toBeCloseTo(5 + 2.5 + 1.25 + part, 6);
    expect(visible[8]!.xPt - visible[7]!.xPt).toBeCloseTo(5 + 10 + 2 * part, 6);
  });

  it('leaves the whole half cell that ends a line outside the band', () => {
    const { text, all } = firstLine('aaaa cccc bbbb \u6c38\u6c38', 72, 15);
    expect(text).toBe('aaaa cccc bbbb');
    expect(all.filter(({ character }) => character !== ' ').at(-1)!.xPt).toBeCloseTo(20 + 72 - 5, 6);
  });
});
