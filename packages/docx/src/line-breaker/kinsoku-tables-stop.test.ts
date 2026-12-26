import { describe, expect, it } from 'vitest';
import { resolveWordKinsokuRules } from '@silurus/ooxml-core';
import { runLineBreakerPass } from './pass-driver.js';
import { KinsokuTablesUnsafeStop } from './pass-operations.js';
import type { LayoutTextSeg } from './model.js';

/** What a pass over one word wider than its line throws. */
function stopOf(word: string): unknown {
  const segment: LayoutTextSeg = { text: word, fontSize: 10, fontFamily: 'Arial', bold: false, italic: false,
    underline: false, strikethrough: false, color: null, vertAlign: null, measuredWidth: 0 };
  try {
    runLineBreakerPass({
      ctx: { measureText: (text: string) => ({ width: text.length * 5,
        fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2 }) } as unknown as CanvasRenderingContext2D,
      segs: [segment], maxWidth: 20, firstIndent: 0, scale: 1, tabStops: [], fontFamilyClasses: {},
      tabOriginPx: 0, kinsoku: resolveWordKinsokuRules({}), defaultTabPt: 36, marginRightPx: 20,
      baseRtl: false, isJustified: false, stretchLastLine: false, widthPolicy: 'bounded',
      overflowPunct: true, lineEndIdeographicSpaceHangs: true, passContext: { probeHeights: null },
      kinsokuTablesStop: true,
    });
  } catch (error) {
    return error;
  }
  return undefined;
}

describe('a pass stopped by the kinsoku tables', () => {
  it('makes no error, and records no call stack, per stopped paragraph', () => {
    const stops = Array.from({ length: 50 }, (_, index) => stopOf(`paragraph${index}`));
    expect(stops[0]).toBeInstanceOf(KinsokuTablesUnsafeStop);
    expect(new Set(stops).size).toBe(1);
  });
});
