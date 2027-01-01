import { textBreakWindow } from './line-breaker/text-break-window.js';
import { describe, expect, it } from 'vitest';
import { buildSegments } from './line-breaker/segment-builder.js';
import type { LineLayoutEnvironment } from './line-breaker/model.js';
import { layoutLines, type LayoutTextSeg } from './line-layout.js';

const URL_TEXT = 'https://hyphen-host.example/path/long-name.pdf?part=one&part=two';

/** Characters are 10 px wide in 20 px text. */
function linesOf(parts: readonly string[], width: number, extra: object = {}): string[] {
  let font = '10px serif';
  const ctx = {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText: (value: string) => {
      const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return { width: [...value].length * px * 0.5, fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2 } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
  const runs = parts.map((text, index) => ({
    type: 'text', text, bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: true, background: null,
    vertAlign: null, hyperlink: URL_TEXT, ...extra,
  })) as unknown as Parameters<typeof buildSegments>[0];
  return layoutLines(ctx, buildSegments(runs, {} as LineLayoutEnvironment), width, 0, 1)
    .map(line => line.segments.map(segment => ('text' in segment ? segment.text : '')).join(''));
}

// WORD_DASH_LINE_BREAKS: a displayed external URL breaks after its hyphens,
// those of the host name included, and at no other separator.
describe('displayed external URL', () => {
  it('breaks after the hyphens of the host name and the path only', () => {
    expect(linesOf([URL_TEXT], 260)).toEqual([
      'https://hyphen-',
      'host.example/path/long-',
      'name.pdf?part=one&part=two',
    ]);
  });

  it('breaks the same way across formatting seams', () => {
    expect(linesOf(['https://hyphen-ho', 'st.example/pa', 'th/long-name.pdf?part=one&part=two'], 260)).toEqual([
      'https://hyphen-',
      'host.example/path/long-',
      'name.pdf?part=one&part=two',
    ]);
  });

  it('checks every candidate when negative spacing makes prefix widths non-monotone', () => {
    const text = 'https://example.test/path/i-i-W-W-document.pdf';
    const offsets = [...text.matchAll(/-/g)].map(match => match.index + 1);
    const ctx = {
      font: '10px serif',
      letterSpacing: '0px',
      fontKerning: 'none',
      measureText(value: string) {
        const width = [...value].reduce(
          (sum, char) => sum + (char === 'i' ? 2 : char === 'W' ? 20 : 8),
          0,
        );
        return {
          width,
          fontBoundingBoxAscent: 8,
          fontBoundingBoxDescent: 2,
          actualBoundingBoxAscent: 8,
          actualBoundingBoxDescent: 2,
        } as TextMetrics;
      },
    } as unknown as CanvasRenderingContext2D;
    const segment: LayoutTextSeg = {
      text,
      bold: false,
      italic: false,
      underline: true,
      strikethrough: false,
      fontSize: 10,
      color: null,
      fontFamily: 'serif',
      vertAlign: null,
      measuredWidth: 0,
      charSpacing: -5,
      hyperlink: { kind: 'external', url: text },
      explicitBreaks: textBreakWindow(offsets),
      src: { segIndex: 0, charOffset: 0 },
    };

    const lines = layoutLines(ctx, [segment], 94, 0, 1);
    const pieces = lines.flatMap((line) => line.segments)
      .filter((item): item is LayoutTextSeg => 'text' in item);
    expect(pieces.map((piece) => piece.text).join('')).toBe(text);
    expect(pieces.length).toBeGreaterThan(1);
    expect(offsets).toContain(pieces[0]!.text.length);
  });
});
