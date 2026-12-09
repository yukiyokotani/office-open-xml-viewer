import { afterEach, describe, expect, it, vi } from 'vitest';

describe('eaVert clusters without Intl.Segmenter', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.resetModules();
  });

  it('keeps marks, keycaps and ZWJ sequences with their base', async () => {
    vi.stubGlobal('Intl', { ...Intl, Segmenter: undefined });
    vi.resetModules();
    const { drawEaVertRunWithCapability } = await import('./ea-vert-run');
    const draws: string[] = [];
    const ctx = {
      textAlign: 'left', textBaseline: 'alphabetic', font: '10px Arial',
      measureText: (text: string) => ({
        width: [...text].length * 10, actualBoundingBoxAscent: 7, actualBoundingBoxDescent: 3,
        fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      }),
      fillText: (text: string) => { draws.push(text); },
      strokeText() {}, save() {}, restore() {}, translate() {}, rotate() {},
    } as unknown as CanvasRenderingContext2D;
    drawEaVertRunWithCapability(ctx, 'が1️⃣\u{1F469}‍\u{1F4BB}', 0, 10, 10, 0, 'fill', () => false, true);
    expect(draws).toEqual(['が', '1️⃣', '\u{1F469}‍\u{1F4BB}']);
  });
});
