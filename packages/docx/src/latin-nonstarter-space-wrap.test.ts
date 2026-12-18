import { DEFAULT_KINSOKU_RULES } from '@silurus/ooxml-core';
import { describe, it, expect } from 'vitest';
import { buildSegments, layoutLines } from './line-layout.js';
import { compatProfile } from './test-support/compat-environment.test-support.js';
import { renderDocumentToCanvas } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocxTextRun,
  DocxDocumentModel,
  SectionProps,
} from './types';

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
    runs: texts.map((t, i) => ({ type: 'text', ...textRun(t), bold: i % 2 === 1 }) as DocRun),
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

async function lines(texts: string[], width: number) {
  return linesByY(await render(texts, width)).map(g => g.map(x => x.text).join(''));
}

describe('Latin non-starters after a space (#2545)', () => {
  // 10 cells per line. "www bbb " fills 8 cells and the 5-mark token does not
  // fit after it, but "bbb " plus the token fits a line of its own.
  for (const mark of ['.', ',', ':', ';', '!', '?', ')', ']', '}', '%', '”']) {
    it(`moves the word before a space with a following "${mark}" run`, async () => {
      expect(await lines(['www bbb ' + mark.repeat(5)], 200)).toEqual(['www ', 'bbb ' + mark.repeat(5)]);
    });
  }

  for (const mark of ['/', '(', '·', '$', '"', '…']) {
    it(`still breaks at a space before a "${mark}" run`, async () => {
      expect(await lines(['www bbb ' + mark.repeat(5)], 200)).toEqual(['www bbb ', mark.repeat(5)]);
    });
  }

  it('keeps the decimal and closing quote with the preceding word', async () => {
    expect(await lines(['www bbb .5'], 160)).toEqual(['www ', 'bbb .5']);
    expect(await lines(['www bbb ”bbbb'], 200)).toEqual(['www ', 'bbb ”bbbb']);
  });

  it('moves the whole chain even when a mark is followed by a digit', async () => {
    expect(await lines(['www bbb .5 .55'], 200)).toEqual(['www ', 'bbb .5 .55']);
  });

  it('moves the leader before breaking an overlong unit at the column', async () => {
    const text = 'nnnn nnnn ' + '.'.repeat(90) + ' 12';
    const result = await lines([text], 200);
    expect(result.slice(0, 3)).toEqual(['nnnn ', 'nnnn .....', '..........']);
    expect(result.join('')).toBe(text);
    expect((await lines(['www bbb .bbbbbbbbbbbbbb nnnn'], 200))[1]).toBe('bbb .bbbbb');
  });
});

describe('fallback at a spaced non-starter', () => {
  it.each([80, 100, 110])('keeps the hanging space when no dot fits at %ipx', async width => {
    const result = await lines(['word ' + '.'.repeat(90)], width);
    expect(result[0]).toBe('word ');
    expect(result.slice(1).every(line => line.length * FONT_PX <= width)).toBe(true);
    expect(await lines(['word .....'], width)).toEqual(['word ', '.....']);
  });

  it('keeps existing punctuation and trailing-space hanging on a chain', async () => {
    expect(await lines(['word ' + '. '.repeat(25)], 100)).toEqual(['word . ', ...Array(8).fill('. . . ')]);
  });

  it('fits a long justified chain without exhausting prefix work', () => {
    const text = 'word ' + '. '.repeat(10000);
    const segments = buildSegments([{ type: 'text', ...textRun(text) }], {
      pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }),
    });
    const result = layoutLines(makeRecordingCanvas().canvas.getContext('2d')!, segments, 200, 0, 1,
      [], undefined, {}, 0, undefined, undefined, 36, 200, false, true, false, undefined,
      'bounded', undefined, false, true);
    expect(result.flatMap(line => line.segments.map(s => 'text' in s ? s.text : '')).join('')).toBe(text);
  });

  it('leaves the word on its leading tab line', async () => {
    expect((await lines(['\tword ' + '.'.repeat(90)], 120))[0]).toBe('word ');
  });

  it('never leaves an indent or a tab without its word', async () => {
    expect((await lines([' word ........'], 200))[0]).toContain('word ');
    expect((await lines(['foo\tword ........'], 200))[0]).toContain('word ');
  });

  it('keeps the space after CJK even in its own formatted run', async () => {
    for (const texts of [['xxxx ', '漢字', ' ', '.xxxx'], ['xxxx 漢字 .xxxx']])
      expect(await lines(texts, 160)).toEqual(['xxxx 漢字 ', '.xxxx']);
  });

  it.each(['A語', '.語'])('keeps a CJK ending in a forced mixed-script run breakable (%s)', word => {
    const segments = buildSegments([{ type: 'text', ...textRun('www aaa ' + word + ' .xxx'), cs: true }], {
      pageIndex: 0, totalPages: 1, compat: compatProfile({}),
    });
    const result = layoutLines(makeRecordingCanvas().canvas.getContext('2d')!, segments, 220, 0, 1);
    expect(result[0]!.segments.map(s => 'text' in s ? s.text : '').join('')).toBe('www aaa ' + word + ' ');
  });

  it('does not treat a digit inside a non-Latin word as a Latin leader', async () => {
    expect(await lines(['www бб5 .bbb'], 200)).toEqual(['www бб5 ', '.bbb']);
  });

  it('preserves the space break across formatting changes', async () => {
    expect(await lines(['www bbb ', '.....'], 200)).toEqual(['www bbb ', '.....']);
    expect(await lines(['word ', '.', '.'.repeat(89)], 120)).toEqual(['word ', ...Array(15).fill('......')]);
  });

  it('does not glue a percent sign at a seam without a space', async () => {
    expect(await lines(['aaaa ', '…', '%bbb'], 160)).toEqual(['aaaa …', '%bbb']);
  });
});

describe('continuation fit at a spaced non-starter', () => {
  function wrap(texts: string[], width: number, options: {
    japanese?: boolean; indent?: number; grid?: boolean; rtl?: boolean; justify?: boolean; distribute?: boolean;
  } = {}) {
    const segments = buildSegments(texts.map((text, index) => ({
      type: 'text' as const, ...textRun(text), bold: index === 1,
      ...(options.japanese ? { langEastAsia: 'ja-JP' } : {}),
    })), { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }) });
    const grid = options.grid ? { type: 'snapToChars', characterPitchPt: 20, linePitchPt: 20 } : undefined;
    const result = layoutLines(makeRecordingCanvas().canvas.getContext('2d')!, segments,
      width, options.indent ?? 0, 1, [], undefined, {}, 0,
      options.japanese ? DEFAULT_KINSOKU_RULES : undefined, grid, 36, width,
      options.rtl, options.justify, options.distribute);
    return result.map(line => line.segments.map(s => 'text' in s ? s.text : '').join(''));
  }

  it('keeps the space when only the follower fits a fresh line', () => {
    expect(wrap(['use the .NET'], 140)).toEqual(['use the ', '.NET']);
    expect(wrap(['word ...........'], 140)).toEqual(['word ', '.......', '....']);
  });

  it('moves a whole group at an exact grid fit', () => {
    expect(wrap(['use the .NET'], 160, { grid: true })).toEqual(['use ', 'the .NET']);
  });

  it('preserves the ordinary space opportunity in a field result', () => {
    const text = 'use the .NET';
    const segments = buildSegments([{ ...textRun(text), type: 'field', fieldType: 'other',
      instruction: 'REF label', fallbackText: text }], {
      pageIndex: 0, totalPages: 1, compat: compatProfile({}),
    });
    const result = layoutLines(makeRecordingCanvas().canvas.getContext('2d')!, segments, 160, 0, 1);
    expect(result[0]!.segments.map(s => 'text' in s ? s.text : '').join('')).toBe('use the ');
  });

  it('does not leave an opening bracket at the Japanese line end', () => {
    expect(wrap(['前文です「word .5」'], 220, { japanese: true })).toEqual(['前文です「word ', '.5」']);
  });

  it.each([{}, { rtl: true }, { grid: true }])('keeps the hanging indent space break with %o', options => {
    expect(wrap(['1. Rate .25%'], 80, { ...options, indent: -80 })).toEqual(['1. Rate ', '.25%']);
  });

  it('charges the separator after a formatted follower on the character grid', () => {
    expect(wrap(['use the .N', 'ET SDK'], 160, { grid: true })).toEqual(['use the ', '.NET SDK']);
  });

  it.each([{}, { justify: true }, { justify: true, distribute: true }])('keeps a quantity with its unit with %o', options => {
    expect(wrap(['dose .5\u00a0mg'], 140, options)).toEqual(['dose ', '.5\u00a0mg']);
  });
});
