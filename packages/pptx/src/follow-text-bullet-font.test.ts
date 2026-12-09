import { describe, it, expect } from 'vitest';
import { renderTextBody } from './renderer.js';
import type { TextBody, Paragraph, Bullet } from './types';
import type { TextRunData } from '@silurus/ooxml-core';

// ECMA-376 §21.1.2.4.7 (buFontTx): a character bullet without its own
// typeface follows the text, the font of the paragraph's first run, not the
// theme minor font.

function mockCtx(): { ctx: CanvasRenderingContext2D; fills: { text: string; font: string }[] } {
  let font = '20px serif';
  const fills: { text: string; font: string }[] = [];
  const ctx = {
    get font() { return font; }, set font(v: string) { font = v; },
    fillStyle: '', direction: 'ltr', letterSpacing: '0px',
    measureText: (s: string) => ({
      width: [...s].length * 20,
      actualBoundingBoxAscent: 16, actualBoundingBoxDescent: 4,
      fontBoundingBoxAscent: 16, fontBoundingBoxDescent: 4,
    }) as TextMetrics,
    fillText: (t: string) => fills.push({ text: t, font }),
    strokeText: () => {}, fillRect: () => {}, drawImage: () => {}, save: () => {}, restore: () => {},
    translate: () => {}, rotate: () => {}, scale: () => {}, beginPath: () => {},
    moveTo: () => {}, lineTo: () => {}, stroke: () => {}, clip: () => {}, rect: () => {},
    setLineDash: () => {}, closePath: () => {}, arc: () => {},
    strokeStyle: '#000', lineWidth: 1, lineJoin: 'miter' as CanvasLineJoin,
  };
  return { ctx: ctx as unknown as CanvasRenderingContext2D, fills };
}

function body(bulletFamily: string | null): TextBody {
  const para = {
    alignment: 'l', marL: 342900, marR: 0, indent: -342900,
    spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
    bullet: { type: 'char', char: '◆', color: null, sizePct: null, fontFamily: bulletFamily } as unknown as Bullet,
    defFontSize: null, defColor: null, defBold: null, defItalic: null,
    defFontFamily: null, tabStops: [], rtl: false,
    runs: [{
      type: 'text', text: 'item', bold: null, italic: null, underline: false,
      strikethrough: false, fontSize: 20, color: '000000', fontFamily: 'Run Face',
    } as TextRunData],
  } as unknown as Paragraph;
  return {
    verticalAnchor: 't', paragraphs: [para], defaultFontSize: 20,
    defaultBold: null, defaultItalic: null, lIns: 0, rIns: 0, tIns: 0, bIns: 0,
    wrap: 'square', vert: 'horz', autoFit: 'none',
  } as unknown as TextBody;
}

function markerFont(bulletFamily: string | null): string | undefined {
  const { ctx, fills } = mockCtx();
  renderTextBody(
    ctx, body(bulletFamily), 0, 0, 600, 400, 1 / 12700,
    null, 0, false, false, '#000000', undefined,
    { themeMajorFont: null, themeMinorFont: 'Theme Minor', dpr: 1 },
    () => {},
  );
  return fills.find((fill) => fill.text === '◆')?.font;
}

describe('§21.1.2.4.7 a character bullet without a typeface follows the text', () => {
  it('draws the marker in the first run font, not the theme minor font', () => {
    const font = markerFont(null);
    expect(font).toMatch(/^20px "Run Face"/);
    expect(font).not.toContain('Theme Minor');
  });

  it('keeps an authored buFont', () => {
    expect(markerFont('Marker Face')).toMatch(/^20px "Marker Face"/);
  });
});
