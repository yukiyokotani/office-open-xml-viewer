import { describe, expect, it } from 'vitest';
import { drawEaVertRunWithCapability, eaVertRunAdvance } from './ea-vert-run';

/** 10 px per code point, kerned -3 px for every "AV" pair. */
function canvas() {
  const draws: string[] = [];
  const ctx = {
    textAlign: 'left', textBaseline: 'alphabetic', font: '10px Arial',
    measureText: (text: string) => ({
      width: [...text].length * 10 - 3 * (text.match(/AV/gu) ?? []).length,
      actualBoundingBoxAscent: 7, actualBoundingBoxDescent: 3,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    }),
    fillText: (text: string) => { draws.push(text); },
    strokeText: () => {}, save() {}, restore() {}, translate() {}, rotate() {},
  } as unknown as CanvasRenderingContext2D;
  return { ctx, draws };
}

describe('eaVert sideways runs', () => {
  it('measures each sideways run whole and every other code point alone', () => {
    const { ctx } = canvas();
    expect(eaVertRunAdvance(ctx, 'AVAV縦AV')).toBe(34 + 10 + 17);
  });

  it('paints each sideways run in one call only when asked', () => {
    const grouped = canvas();
    drawEaVertRunWithCapability(grouped.ctx, 'AVAV縦AV', 0, 10, 10, 0, 'fill', () => false, true);
    expect(grouped.draws).toEqual(['AVAV', '縦', 'AV']);
    const single = canvas();
    drawEaVertRunWithCapability(single.ctx, 'AV縦', 0, 10, 10, 0);
    expect(single.draws).toEqual(['A', 'V', '縦']);
  });

  it('keeps a grapheme cluster in one draw and one advance when shaped', () => {
    const { ctx, draws } = canvas();
    const text = 'か\u3099葛\u{E0100}A';
    drawEaVertRunWithCapability(ctx, text, 0, 10, 10, 0, 'fill', () => false, true);
    expect(draws).toEqual(['か\u3099', '葛\u{E0100}', 'A']);
    expect(eaVertRunAdvance(ctx, text)).toBe(20 + 20 + 10);
  });

  it('stands a cluster with an enclosing mark upright', () => {
    const { ctx, draws } = canvas();
    drawEaVertRunWithCapability(ctx, '1\uFE0F\u20E3A', 0, 10, 10, 0, 'fill', () => false, true);
    expect(draws).toEqual(['1\uFE0F\u20E3', 'A']);
    const spans: string[] = [];
    eaVertRunAdvance(ctx, 'AB縦1\uFE0F\u20E3CD', (span) => { spans.push(span); return 10; });
    expect(spans).toEqual(['AB', '縦', '1\uFE0F\u20E3', 'CD']);
  });
});
