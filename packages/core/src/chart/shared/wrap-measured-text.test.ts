import { describe, expect, it, vi } from 'vitest';
import { wrapMeasuredText } from './axis.js';
import { formatCategoryLabelText } from '../chart-number-format.js';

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

  // Only a separator the number formatter generated is held; its position
  // arrives beside the text (ChartLabelText.heldBreaks), never inside it.
  it('holds a generated group separator at the positions the formatter reports', () => {
    const grouped = '1\u202f234,5';
    const label = () => formatCategoryLabelText('1234.5', '#,##0.0');
    expect(inLocale('fr-FR', label)).toEqual({ text: grouped, heldBreaks: [1] });
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, label(), 1000))).toEqual([grouped]);
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, label(), 30))).not.toEqual(['1', '234,5']);
    // The same characters as a plain string are authored text.
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, grouped, 50))).toEqual(['1', '234,5']);
    // A format literal's own space still breaks; the generated one does not.
    const withLiteral = () => formatCategoryLabelText('1234567', '#,##0" units"');
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, withLiteral(), 90)))
      .toEqual(['1\u202f234\u202f567', 'units']);
    // en-US: `,` was never a break opportunity; nothing is held.
    expect(inLocale('en-US', () => wrapMeasuredText(ctx, label(), 1000))).toEqual(['1,234.5']);
  });

  it('never splits beside a held separator when a token is split by code point', () => {
    const label = () => formatCategoryLabelText('1234.5', '#,##0.0');
    const lines = inLocale('fr-FR', () => wrapMeasuredText(ctx, label(), 20));
    expect(lines.join('')).toBe('1\u202f234,5');
    for (const line of lines) {
      expect(line.startsWith('\u202f') || line.endsWith('\u202f'), JSON.stringify(lines)).toBe(false);
    }
    // A `,` group splits by code point exactly as the plain text does.
    expect(inLocale('en-US', () => wrapMeasuredText(ctx, label(), 20)))
      .toEqual(inLocale('en-US', () => wrapMeasuredText(ctx, '1,234.5', 20)));
  });

  it('paints a caller-supplied string as supplied, whatever it contains', () => {
    for (const locale of ['en-US', 'fr-FR']) {
      expect(inLocale(locale, () => wrapMeasuredText(ctx, 'A\u0000B', 1000)), locale).toEqual(['A\u0000B']);
      expect(inLocale(locale, () => formatCategoryLabelText('A\u0000B', '#,##0')), locale)
        .toEqual({ text: 'A\u0000B', heldBreaks: [] });
    }
  });

  it('wraps a label object like its plain text apart from the held positions', () => {
    const texts = ['  aa  bb\n\ncc ', 'A\r\nB\rC', '', 'abcdefgh ij'];
    for (const text of texts) {
      for (const width of [30, 40, 1000]) {
        // U+202F at index 0 is "held" only to force the held path.
        const held = inLocale('fr-FR', () => wrapMeasuredText(ctx, { text: `1\u202f2 ${text}`, heldBreaks: [1] }, width));
        const plain = wrapMeasuredText(ctx, `1x2 ${text}`, width).map(line => line.replace('1x2', '1\u202f2'));
        expect(held, JSON.stringify([text, width])).toEqual(plain);
      }
    }
  });

  it('keeps unbroken text unchanged', () => {
    expect(wrapMeasuredText(ctx, '  North  region ', 1000)).toEqual(['North region']);
    expect(wrapMeasuredText(ctx, '', 1000)).toEqual(['']);
  });
});
