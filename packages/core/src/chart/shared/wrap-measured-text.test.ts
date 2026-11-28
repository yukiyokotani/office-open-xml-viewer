import { describe, expect, it, vi } from 'vitest';
import { wrapMeasuredText } from './axis.js';
import { formatCategoryLabelMarked } from '../chart-number-format.js';

// One unit per code point keeps widths deterministic.
const ctx = {
  measureText: (text: string) => ({ width: Array.from(text).length * 10 }),
} as unknown as CanvasRenderingContext2D;

function inLocale<T>(locale: string, run: () => T): T {
  vi.stubGlobal('navigator', { language: locale });
  try { return run(); } finally { vi.unstubAllGlobals(); }
}

describe('wrapMeasuredText', () => {
  it('starts a new line at each authored break even when the text would fit', () => {
    expect(wrapMeasuredText(ctx, 'FY2024\n1Q営業利益', 1000)).toEqual(['FY2024', '1Q営業利益']);
    expect(wrapMeasuredText(ctx, 'A\r\nB\rC', 1000)).toEqual(['A', 'B', 'C']);
  });

  it('keeps an interior blank line and trims outer breaks like outer spaces', () => {
    expect(wrapMeasuredText(ctx, '\nA\n\nB\n', 1000)).toEqual(['A', '', 'B']);
  });

  it('still wraps each authored line by width', () => {
    expect(wrapMeasuredText(ctx, 'aa bb\ncc', 30)).toEqual(['aa', 'bb', 'cc']);
  });

  // Authored spaces wrap as before #2346 in every locale: a no-break space
  // is a break opportunity and rejoins as U+0020, between digits too (fr-FR
  // groups with U+202F, but an authored `1 234` is text, not a grouped
  // number).
  it('breaks at an authored no-break space as at any other space', () => {
    for (const locale of ['en-US', 'fr-FR']) {
      for (const space of ['\u202f', '\u00a0', '\u2007']) {
        expect(inLocale(locale, () => wrapMeasuredText(ctx, `A${space}B`, 1000)), locale).toEqual(['A B']);
        expect(inLocale(locale, () => wrapMeasuredText(ctx, `aa${space}bb`, 30)), locale).toEqual(['aa', 'bb']);
        expect(inLocale(locale, () => wrapMeasuredText(ctx, `1${space}234`, 30)), locale).toEqual(['1', '234']);
        expect(inLocale(locale, () => wrapMeasuredText(ctx, `1${space}234`, 1000)), locale).toEqual(['1 234']);
      }
    }
  });

  // Only a separator the number formatter generated is held, wherever the
  // label came from; fr-FR paints it as U+202F.
  it('holds a generated group separator and paints the host symbol', () => {
    const marked = formatCategoryLabelMarked('1234.5', '#,##0.0');
    const grouped = '1\u202f234,5';
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, formatCategoryLabelMarked('1234.5', '#,##0.0'), 1000))).toEqual([grouped]);
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, `ab ${formatCategoryLabelMarked('1234.5', '#,##0.0')}`, 70))).toEqual(['ab', grouped]);
    // en-US: the mark paints as `,`, which was never a break opportunity.
    expect(inLocale('en-US', () => wrapMeasuredText(ctx, marked, 1000))).toEqual(['1,234.5']);
  });

  it('never splits beside a held separator when a token is split by code point', () => {
    const lines = inLocale('fr-FR', () => wrapMeasuredText(ctx, formatCategoryLabelMarked('1234.5', '#,##0.0'), 20));
    expect(lines.join('')).toBe('1\u202f234,5');
    for (const line of lines) {
      expect(line.startsWith('\u202f') || line.endsWith('\u202f'), JSON.stringify(lines)).toBe(false);
    }
    // A `,` group splits by code point exactly as an unmarked label does.
    expect(inLocale('en-US', () => wrapMeasuredText(ctx, formatCategoryLabelMarked('1234.5', '#,##0.0'), 20)))
      .toEqual(inLocale('en-US', () => wrapMeasuredText(ctx, '1,234.5', 20)));
  });

  it('keeps unbroken text unchanged', () => {
    expect(wrapMeasuredText(ctx, '  North  region ', 1000)).toEqual(['North region']);
    expect(wrapMeasuredText(ctx, '', 1000)).toEqual(['']);
  });
});
