import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocxTextRun,
  DocxDocumentModel,
  SectionProps,
} from './types';

// #2545: Word keeps the word before a space with a following `.`, `,`, `:`,
// `;`, `!`, `?`, `)`, `]`, `}`, `%` or `”` (the space is no break there), and
// keeps an ellipsis with the letter, digit or opening bracket after it
// (segment-builder.ts WORD_SPACE_JOINED_NON_STARTERS, uax14SeamJoins).
// Harness as boundary-glue-lb28-wrap.test.ts: every character is one 20px cell.
const FONT_PX = 20; // uniform glyph advance in the stub (scale = 1)

function makeRecordingCanvas(): {
  canvas: HTMLCanvasElement;
  fillTextCalls: { text: string; x: number; y: number }[];
} {
  let font = `${FONT_PX}px serif`;
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? String(FONT_PX));
  const fillTextCalls: { text: string; x: number; y: number }[] = [];
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8,
        fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8,
        actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, beginPath() {}, closePath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fill() {}, fillRect() {},
    strokeRect() {}, clip() {}, rect() {}, scale() {}, translate() {},
    setLineDash() {}, drawImage() {}, clearRect() {}, arc() {}, quadraticCurveTo() {},
    bezierCurveTo() {}, createLinearGradient() { return { addColorStop() {} }; },
    fillText(text: string, x: number, y: number) { fillTextCalls.push({ text, x, y }); },
    strokeText() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = {
    width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx,
  };
  return { canvas: canvas as unknown as HTMLCanvasElement, fillTextCalls };
}

function textRun(text: string): DocxTextRun {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: FONT_PX, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
}

type DocRun = DocParagraph['runs'][number];

function runsPara(texts: string[], pageWidth: number): { body: BodyElement; sec: SectionProps } {
  const p: DocParagraph = {
    alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: texts.map((t) => ({ type: 'text', ...textRun(t) }) as DocRun),
    defaultFontSize: FONT_PX, defaultFontFamily: 'NotInMetrics',
    widowControl: false,
  };
  const sec: SectionProps = {
    pageWidth, pageHeight: 400,
    marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
  };
  return { body: { type: 'paragraph', ...p } as BodyElement, sec };
}

function doc(body: BodyElement[], sec: SectionProps): DocxDocumentModel {
  return {
    section: sec, body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as unknown as DocxDocumentModel;
}

async function render(texts: string[], pageWidth: number) {
  const { canvas, fillTextCalls } = makeRecordingCanvas();
  const { body, sec } = runsPara(texts, pageWidth);
  await renderDocumentToCanvas(doc([body], sec), canvas, 0, { dpr: 1, width: pageWidth });
  return fillTextCalls;
}

function linesByY(calls: { text: string; x: number; y: number }[]) {
  const byY = new Map<number, { text: string; x: number }[]>();
  for (const c of calls) {
    const k = Math.round(c.y);
    (byY.get(k) ?? byY.set(k, []).get(k)!).push({ text: c.text, x: c.x });
  }
  return [...byY.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([, glyphs]) => glyphs.slice().sort((p, q) => p.x - q.x));
}

/** The line (array of glyph fragments) whose concatenated text contains `needle`. */
function lineOf(lines: { text: string }[][], needle: string): string | undefined {
  return lines.map((g) => g.map((x) => x.text).join('')).find((l) => l.includes(needle));
}

describe('Latin non-starters after a space and letters after an ellipsis (#2545)', () => {
  // 10 cells per line. "www bbb " fills 8 cells and the 5-mark token does not
  // fit after it, but "bbb " plus the token fits a line of its own.
  for (const mark of ['.', ',', ':', ';', '!', '?', ')', ']', '}', '%', '\u201D']) {
    it(`moves the word before a space with a following "${mark}" run`, async () => {
      const lines = linesByY(await render(['www bbb ' + mark.repeat(5)], 200));
      expect(lineOf(lines, mark.repeat(5))).toContain('bbb');
      expect(lineOf(lines, 'www')).not.toContain('bbb');
    });
  }

  for (const mark of ['/', '(', '$', '\u2026']) {
    it(`still breaks at a space before a "${mark}" run`, async () => {
      const lines = linesByY(await render(['www bbb ' + mark.repeat(5)], 200));
      expect(lineOf(lines, 'www')).toContain('bbb');
      expect(lineOf(lines, mark.repeat(5))).not.toContain('bbb');
    });
  }

  for (const [follower, label] of [['aaaa', 'a letter'], ['1234', 'a digit'], ['(aaa', 'an opening bracket']]) {
    it(`keeps an ellipsis with ${label} after it at a run seam`, async () => {
      // "wwwww …" fills 7 cells; the follower does not fit after it.
      const lines = linesByY(await render(['wwwww ', '\u2026', follower], 200));
      expect(lineOf(lines, follower)).toContain('\u2026' + follower);
    });
  }
});

describe('space-joined non-starters never overflow the column (#2657 review)', () => {
  const widest = (lines: { text: string; x: number }[][]) =>
    Math.max(...lines.map((g) => { const last = g.at(-1)!; return last.x + [...last.text].length * FONT_PX; }));

  it('breaks an over-long run of dots after a word that fills the line', async () => {
    const lines = linesByY(await render(['word ' + '.'.repeat(90)], 100));
    expect(widest(lines)).toBeLessThanOrEqual(100);
    expect(lines.map((g) => g.map((x) => x.text).join('')).join('')).toContain('word');
  });

  it('breaks a chain of space-separated dots at the column', async () => {
    const lines = linesByY(await render(['word ' + '. '.repeat(25)], 100));
    // Trailing spaces hang past the edge; main reaches 140px here as well.
    expect(widest(lines)).toBeLessThanOrEqual(140);
  });

  it('keeps the measured Latin rule out of CJK leaders', async () => {
    const lines = linesByY(await render(['xxxx ', '漢字 ', '.xxxx'], 160));
    expect(lines.length).toBeGreaterThan(1);
  });

  it('does not glue a percent sign at a seam without a space', async () => {
    const lines = linesByY(await render(['aaaa ', '\u2026', '%bbb'], 160));
    expect(lineOf(lines, 'aaaa')).toContain('\u2026');
  });
});

describe('an ellipsis join never overflows the column (#2657 review)', () => {
  it('breaks an over-long word after an ellipsis that ends a full line', async () => {
    const lines = linesByY(await render(['wor', '\u2026', 'a'.repeat(90)], 100));
    const widest = Math.max(...lines.map((g) => { const l = g.at(-1)!; return l.x + [...l.text].length * FONT_PX; }));
    expect(widest).toBeLessThanOrEqual(100);
  });
});
