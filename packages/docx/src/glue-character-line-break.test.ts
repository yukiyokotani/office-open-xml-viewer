import { describe, it, expect } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { splitTextForLayout } from './line-breaker/text-runs.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, SectionProps } from './types';

// WORD_GLUE_CHARACTER_NO_BREAK: Word never breaks beside U+00A0, U+202F,
// U+2007, U+2011 (UAX #14 GL), U+2060 or U+FEFF (WJ), nor at an ordinary
// space beside one.

/** Stub glyph advance: every character 0.5 em (10 pt at 20 pt). */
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
        width: [...s].length * p * 0.5,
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

function lines(runs: readonly string[]): string[] {
  const paragraph: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
    runs: runs.map((text, index) => ({
      type: 'text', text, bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null,
    })) as DocParagraph['runs'],
  };
  const layout = layoutBodyModel([{ type: 'paragraph', ...paragraph } as BodyElement], section, makeCtx());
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
      // Twenty characters per line, every line of the chain filled.
      expect(result.map((line) => line.replace(/ +$/u, '').length)).toEqual([5, 20, 20, 20, 8]);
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
