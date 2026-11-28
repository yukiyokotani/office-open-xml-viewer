import { describe, expect, it, vi } from 'vitest';
import { wrapMeasuredText } from './axis.js';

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

  // Authored no-break spaces wrap like any space (and rejoin as U+0020), in
  // every locale; this is the behaviour before #2346.
  it('breaks at an authored no-break space as at any other space', () => {
    for (const locale of ['en-US', 'fr-FR']) {
      for (const space of ['\u202f', '\u00a0', '\u2007']) {
        expect(inLocale(locale, () => wrapMeasuredText(ctx, `A${space}B`, 1000)), locale).toEqual(['A B']);
        expect(inLocale(locale, () => wrapMeasuredText(ctx, `aa${space}bb`, 30)), locale).toEqual(['aa', 'bb']);
      }
    }
    // en-US holds nothing, digits or not.
    expect(inLocale('en-US', () => wrapMeasuredText(ctx, '1\u202f234', 30))).toEqual(['1', '234']);
  });

  // fr-FR groups with U+202F: the separator a formatter wrote between digits
  // is neither a break opportunity nor rewritten.
  it('holds the host locale group separator between digits', () => {
    const grouped = '1\u202f234,5';
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, grouped, 1000))).toEqual([grouped]);
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, `ab ${grouped}`, 70))).toEqual(['ab', grouped]);
    // Another space code point is not fr-FR's separator.
    expect(inLocale('fr-FR', () => wrapMeasuredText(ctx, '1\u00a0234', 30))).toEqual(['1', '234']);
  });

  it('never splits beside a held separator when a token is split by code point', () => {
    const lines = inLocale('fr-FR', () => wrapMeasuredText(ctx, '1\u202f234,5', 20));
    expect(lines.join('')).toBe('1\u202f234,5');
    for (const line of lines) {
      expect(line.startsWith('\u202f') || line.endsWith('\u202f'), JSON.stringify(lines)).toBe(false);
    }
  });

  it('keeps unbroken text unchanged', () => {
    expect(wrapMeasuredText(ctx, '  North  region ', 1000)).toEqual(['North region']);
    expect(wrapMeasuredText(ctx, '', 1000)).toEqual(['']);
  });
});
