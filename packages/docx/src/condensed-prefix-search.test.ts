import { describe, it, expect } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxTextRun, SectionProps } from './types';

// prefixAdvanceMonotone: under WORD_CONDENSED_SPACING_ADVANCE_FLOOR a negative
// w:spacing (§17.3.2.35) never shrinks a longer prefix, so long condensed runs
// fit each line by bracketing and bisection instead of measuring every legal
// offset of the remaining run on every line (cubic work that exhausted the
// prefix-search quota on a few thousand characters).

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
