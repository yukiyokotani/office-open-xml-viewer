import { describe, expect, it } from 'vitest';
import { layoutRichTextLines, wrapTextLines } from './render/cell-text.js';
import type { CellFont, Run } from './types.js';

const BASE: CellFont = {
  bold: false, italic: false, underline: false, strike: false,
  size: 11, color: null, name: null,
};

/** Every character is 10 wide. */
const ctx = {
  font: '',
  measureText: (text: string) => ({ width: [...text].length * 10 }) as TextMetrics,
} as unknown as CanvasRenderingContext2D;

const plain = (text: string, chars: number) => wrapTextLines(ctx, text, chars * 10);
const rich = (texts: string[], chars: number) =>
  layoutRichTextLines(ctx, texts.map((text) => ({ text })) as Run[], BASE, 1, chars * 10)
    .map((line) => line.segments.map((segment) => segment.text).join(''));

// In Excel's PDFs a line after a soft break starts at the edge of the cell also
// where the word before the break filled its line.
describe('a space that does not fit at the end of a wrapped cell line', () => {
  it.each([
    ['one space', 'abcd ef', 4, ['abcd', 'ef']],
    ['more spaces', 'abc   ef', 4, ['abc', 'ef']],
    ['a narrow next word', 'abcd e', 5, ['abcd ', 'e']],
    ['the end of the text', 'abcd ', 4, ['abcd']],
    ['a line feed', 'abcd \nef', 4, ['abcd', 'ef']],
    ['ideographs', '\u6f22\u5b57 \u6f22', 2, ['\u6f22\u5b57', '\u6f22']],
  ] as const)('does not start the next line: %s', (_name, text, chars, lines) => {
    expect(plain(text, chars)).toEqual(lines);
    expect(rich([text], chars)).toEqual(lines);
  });

  it('does not start the next line across runs', () => {
    expect(rich(['abcd ', ' ef'], 4)).toEqual(['abcd', 'ef']);
    expect(rich(['abcd', ' ', 'ef gh'], 4)).toEqual(['abcd', 'ef ', 'gh']);
  });

  it('keeps the spaces that start a text', () => {
    expect(plain('  ab cd', 4)).toEqual(['  ab', 'cd']);
    expect(rich(['  ab cd'], 4)).toEqual(['  ab', 'cd']);
  });
});
