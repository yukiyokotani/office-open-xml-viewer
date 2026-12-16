import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { renderDocumentToCanvas, type DocxTextRunInfo } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocxTextRun,
  DocxDocumentModel,
  SectionProps,
  NumberingInfo,
} from './types';

// docx VRT covers no list paragraphs (every visual sample is numPr=0), so the
// bullet-marker draw path has no regression net. These end-to-end renderer tests
// pin two §17.9.x bullet behaviors that have silently regressed before:
//
//  1. Symbol/Wingdings glyph bullets (§17.9.6 rPr + §17.3.2.26 rFonts) are stored
//     as the FONT's own PUA code point (Symbol U+F0B7 = "•", Wingdings U+F0A7 =
//     "▪"). The renderer must normalize them to the Unicode equivalent so a
//     fallback face shows the real glyph, never raw tofu (the PUA char).
//  2. Picture bullets (§17.9.9 lvlPicBulletId → §17.9.20 numPicBullet) draw the
//     marker as an IMAGE at the hanging-indent anchor, sized from the bullet
//     drawing's extent and — when the extent is absent — the resolved marker font
//     size (the S-9 unification: one default, no magic "9pt").

const FONT_CLASSES: Record<string, string> = {
  'Times New Roman': 'roman',
};

interface DrawImageCall { bmp: unknown; x: number; y: number; w: number; h: number; }

/** Recording 2D context. Records fillText WITH the active font (markers are drawn
 *  via fillText, not reported through onTextRun) AND drawImage args (picture
 *  bullets are drawn via drawImage). Glyph advance = charCount × fontPx. */
function makeRecordingCanvas(): {
  canvas: HTMLCanvasElement;
  fillTextCalls: { text: string; x: number; font: string }[];
  drawImageCalls: DrawImageCall[];
} {
  let font = '16px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '16');
  const fillTextCalls: { text: string; x: number; font: string }[] = [];
  const drawImageCalls: DrawImageCall[] = [];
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
    setLineDash() {}, clearRect() {}, arc() {}, quadraticCurveTo() {},
    bezierCurveTo() {}, createLinearGradient() { return { addColorStop() {} }; },
    drawImage(bmp: unknown, x: number, y: number, w: number, h: number) {
      drawImageCalls.push({ bmp, x, y, w, h });
    },
    fillText(text: string, x: number, _y: number) { fillTextCalls.push({ text, x, font }); },
    strokeText() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = {
    width: 0, height: 0,
    style: {} as Record<string, string>,
    getContext: () => ctx,
  };
  return { canvas: canvas as unknown as HTMLCanvasElement, fillTextCalls, drawImageCalls };
}

function run(text: string, fontFamily = 'Times New Roman'): DocxTextRun {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 16, color: null, fontFamily, fontFamilyEastAsia: fontFamily,
    isLink: false, background: null, vertAlign: null, hyperlink: null,
  } as DocxTextRun;
}

function bulletDoc(num: NumberingInfo, indentFirst = -18, tabStops: unknown[] = [], pageWidth = 400): DocxDocumentModel {
  const p: DocParagraph = {
    alignment: 'left',
    indentLeft: 36, indentRight: 0, indentFirst, // hanging indent (marker in the margin)
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
    numbering: num, tabStops: tabStops as DocParagraph['tabStops'],
    runs: [{ type: 'text', ...run('body') } as DocParagraph['runs'][number]],
    defaultFontSize: 16, defaultFontFamily: 'Times New Roman',
    widowControl: false,
  } as unknown as DocParagraph;
  return {
    section: {
      pageWidth, pageHeight: 400,
      marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body: [{ type: 'paragraph', ...p } as BodyElement],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: FONT_CLASSES,
  } as unknown as DocxDocumentModel;
}

async function render(
  num: NumberingInfo,
  fetchImage?: (path: string, mime: string) => Promise<Blob>,
  indentFirst?: number,
  tabStops?: unknown[],
  pageWidth = 400,
) {
  const { canvas, fillTextCalls, drawImageCalls } = makeRecordingCanvas();
  const runs: DocxTextRunInfo[] = [];
  await renderDocumentToCanvas(bulletDoc(num, indentFirst, tabStops, pageWidth), canvas, 0, {
    dpr: 1,
    width: pageWidth, // scale = 1 (px per pt)
    onTextRun: (r) => runs.push(r),
    fetchImage,
  });
  return { runs, fillTextCalls, drawImageCalls };
}

// A 1×1 transparent GIF — the smallest valid raster the createImageBitmap stub
// can stand in for. Used as the picture-bullet media part bytes.
const ONE_BY_ONE_GIF = new Uint8Array([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x01, 0x00, 0x01, 0x00, 0x80, 0x00, 0x00,
  0xff, 0xff, 0xff, 0x00, 0x00, 0x00, 0x21, 0xf9, 0x04, 0x01, 0x00, 0x00, 0x00,
  0x00, 0x2c, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00, 0x02, 0x02,
  0x44, 0x01, 0x00, 0x3b,
]);

describe('symbol/wingdings glyph bullet markers (§17.9.6 rPr + §17.3.2.26 rFonts)', () => {
  it('draws a Symbol bullet (U+F0B7) as "•", never the raw PUA char', async () => {
    const num: NumberingInfo = {
      numId: 1, level: 0, format: 'bullet', text: '\uF0B7',
      indentLeft: 36, tab: 18, suff: 'tab', fontFamily: 'Symbol',
    };
    const { fillTextCalls } = await render(num);
    const bullet = fillTextCalls.find((c) => c.text === '•');
    expect(bullet, 'Symbol U+F0B7 normalized to the Unicode bullet').toBeDefined();
    // The raw private-use code point must NOT reach the canvas (it renders as tofu
    // in any fallback face).
    expect(fillTextCalls.some((c) => c.text === '\uF0B7')).toBe(false);
  });

  // U+25AA is emoji-capable: converted with VS15 (text presentation), never
  // as a colour emoji (core symbol-font.ts).
  it('draws a Wingdings bullet (U+F0A7) as "▪" + VS15, never the raw PUA char', async () => {
    const num: NumberingInfo = {
      numId: 2, level: 0, format: 'bullet', text: '\uF0A7',
      indentLeft: 36, tab: 18, suff: 'tab', fontFamily: 'Wingdings',
    };
    const { fillTextCalls } = await render(num);
    const sq = fillTextCalls.find((c) => c.text === '▪\uFE0E');
    expect(sq, 'Wingdings U+F0A7 normalized to the Unicode square').toBeDefined();
    expect(fillTextCalls.some((c) => c.text === '\uF0A7')).toBe(false);
  });
});

describe('hidden marker (level rPr w:vanish, §17.9.24 + §17.3.2.41)', () => {
  // Nothing of a hidden label is painted. With a tab suffix it keeps its
  // measured geometry (body exactly where a visible label puts it); with a
  // space or nothing suffix it is zero-width and the suffix follows. Paragraph indentLeft is 36pt.
  const numFor = (suff: string, hidden: boolean): NumberingInfo => ({
    numId: 4, level: 0, format: 'decimal', text: '1',
    indentLeft: 36, tab: 0, suff,
    ...(hidden ? { fontFacts: { vanish: true } } : {}),
  } as NumberingInfo);
  const bodyX = async (suff: string, hidden: boolean, indentFirst: number, tabStops?: unknown[], pageWidth = 400) => {
    const { fillTextCalls } = await render(numFor(suff, hidden), undefined, indentFirst, tabStops, pageWidth);
    // No marker glyph is painted for a hidden label (the visible one draws '1').
    if (hidden) expect(fillTextCalls.some((c) => c.text === '1')).toBe(false);
    return fillTextCalls.find((c) => c.text !== '1')!.x;
  };
  const numStop = [{ pos: 84, alignment: 'num', leader: 'none' }];
  const atIndent = [{ pos: 36, alignment: 'num', leader: 'none' }, ...numStop];
  it.each([
    ['num tab stop', 0, numStop, 400],
    ['num stop at the indent (coincident)', 0, atIndent, 400],
    ['no custom stop', 0, undefined, 400],
    ['hanging indent', -18, numStop, 400],
    ['60pt column', 0, [{ pos: 36, alignment: 'num', leader: 'none' }], 60],
  ] as const)('suff=tab, %s: body where a visible label puts it', async (_name, indentFirst, stops, width) => {
    expect(await bodyX('tab', true, indentFirst, stops as unknown[] | undefined, width))
      .toBeCloseTo(await bodyX('tab', false, indentFirst, stops as unknown[] | undefined, width), 5);
  });
  it('suff=tab with a num stop: body at the stop', async () => {
    expect(await bodyX('tab', true, 0, numStop)).toBeCloseTo(84, 5);
  });
  // The parser projects a hidden space/nothing label to exactly an empty label
  // (text '', no picture; the vanish fact stays), so layout must equal the
  // empty-label control.
  it.each(['space', 'nothing'] as const)('suff=%s: the parsed empty label lays out as an empty label', async (suff) => {
    const parsed = { ...numFor(suff, true), text: '' } as NumberingInfo;
    const control = { ...numFor(suff, false), text: '' } as NumberingInfo;
    const a = (await render(parsed)).fillTextCalls.map((c) => [c.text, c.x]);
    const b = (await render(control)).fillTextCalls.map((c) => [c.text, c.x]);
    expect(a).toEqual(b);
  });
});

describe('hidden picture bullet (level rPr w:vanish)', () => {
  beforeEach(() => {
    vi.stubGlobal('createImageBitmap',
      vi.fn(async (_src: unknown) => ({ width: 1, height: 1, close: () => {} }) as unknown as ImageBitmap));
  });
  afterEach(() => vi.unstubAllGlobals());
  // Glyph fallback "•" is wider than the 2.25pt picture; with suff=tab the label
  // keeps its picture geometry, so the stops at 38.5 and 72pt resolve as visible.
  const pic = (suff: string, hidden = false): NumberingInfo => ({
    numId: 5, level: 0, format: 'bullet', text: '•', indentLeft: 36, tab: 0, suff,
    picBulletImagePath: 'word/media/image1.gif', picBulletMimeType: 'image/gif',
    picBulletWidthPt: 2.25, picBulletHeightPt: 2.25,
    ...(hidden ? { fontFacts: { vanish: true } } : {}),
  } as NumberingInfo);
  const stops = [{ pos: 38.5, alignment: 'num', leader: 'none' }, { pos: 72, alignment: 'num', leader: 'none' }];
  const bodyX = async (suff: string, hidden: boolean) => {
    const fetchImage = async (_p: string, mime: string) => new Blob([ONE_BY_ONE_GIF], { type: mime });
    const { fillTextCalls, drawImageCalls } = await render(pic(suff, hidden), fetchImage, 0, stops);
    if (hidden) expect(drawImageCalls).toHaveLength(0);
    return fillTextCalls.find((c) => c.text === 'body')!.x;
  };
  it('suff=tab: body where a visible picture label puts it', async () => {
    expect(await bodyX('tab', true)).toBeCloseTo(await bodyX('tab', false), 5);
  });
  it.each(['space', 'nothing'] as const)('suff=%s: the parsed empty label lays out as an empty label', async (suff) => {
    const fetchImage = async (_p: string, mime: string) => new Blob([ONE_BY_ONE_GIF], { type: mime });
    const parsed = { ...pic(suff), text: '', fontFacts: { vanish: true } } as NumberingInfo;
    delete (parsed as { picBulletImagePath?: string }).picBulletImagePath;
    const control = { ...parsed } as NumberingInfo;
    delete (control as { fontFacts?: unknown }).fontFacts;
    const a = await render(parsed, fetchImage, 0, stops);
    const b = await render(control, fetchImage, 0, stops);
    expect(a.drawImageCalls).toHaveLength(0);
    expect(a.fillTextCalls.map((c) => [c.text, c.x])).toEqual(b.fillTextCalls.map((c) => [c.text, c.x]));
  });
});

describe('picture bullet marker (§17.9.9 lvlPicBulletId → §17.9.20 numPicBullet)', () => {
  beforeEach(() => {
    // createImageBitmap doesn't exist in node; stub the GIF's inspected 1×1
    // decoded grid so retained-surface safety checks observe browser behavior.
    // (size is irrelevant — the draw box is driven by the §17.9.20 pt size, not
    // the bitmap's intrinsic pixels).
    vi.stubGlobal(
      'createImageBitmap',
      vi.fn(async (_src: unknown) => ({ width: 1, height: 1, close: () => {} }) as unknown as ImageBitmap),
    );
  });
  afterEach(() => vi.unstubAllGlobals());

  // Marker text is empty for a picture bullet (lvlText is typically ""); the
  // marker IS the image. No explicit width/height ⇒ the S-9 fallback = resolved
  // marker font size (16pt here). suff:'space' so the body offset is measured off
  // the marker width (no tab-stop dependency).
  const picNum = (): NumberingInfo => ({
    numId: 3, level: 0, format: 'bullet', text: '',
    indentLeft: 36, tab: 18, suff: 'space',
    picBulletImagePath: 'word/media/image1.gif',
    picBulletMimeType: 'image/gif',
    // picBulletWidthPt / picBulletHeightPt intentionally omitted (extent absent).
  });

  async function renderPic(num: NumberingInfo = picNum()) {
    const fetchImage = vi.fn(
      async (_path: string, mime: string) => new Blob([ONE_BY_ONE_GIF], { type: mime }),
    );
    const out = await render(num, fetchImage);
    return { ...out, fetchImage };
  }

  it('(a) draws the bullet image via drawImage at the hanging-indent anchor', async () => {
    const { drawImageCalls, fetchImage } = await renderPic();
    expect(fetchImage).toHaveBeenCalledWith('word/media/image1.gif', 'image/gif');
    expect(drawImageCalls).toHaveLength(1);
    // LTR marker sits at lineLeft + indFirst = (contentX 0 + indentLeft 36) +
    // indentFirst(-18) = 18px (the hanging margin = line start − markerW band).
    expect(drawImageCalls[0].x).toBeCloseTo(18, 5);
  });

  it('(b) sizes the bullet to the resolved marker font size when the extent is absent (S-9: no magic 9pt)', async () => {
    const { drawImageCalls } = await renderPic();
    // 16pt font, scale = 1 px/pt ⇒ 16px box. The pre-S-9 draw default was a magic
    // 9px; this asserts the unified font-size fallback, NOT 9.
    expect(drawImageCalls[0].w).toBeCloseTo(16, 5);
    expect(drawImageCalls[0].h).toBeCloseTo(16, 5);
    expect(drawImageCalls[0].w).not.toBeCloseTo(9, 1);
  });

  it('(b2) honors an explicit picBullet extent over the font-size fallback', async () => {
    const num = { ...picNum(), picBulletWidthPt: 24, picBulletHeightPt: 12 };
    const { drawImageCalls } = await renderPic(num);
    expect(drawImageCalls[0].w).toBeCloseTo(24, 5);
    expect(drawImageCalls[0].h).toBeCloseTo(12, 5);
  });

  it('(c) advances the body text past the marker (markerW = bullet width)', async () => {
    const { runs } = await renderPic();
    const body = runs.find((r) => r.text === 'body');
    expect(body).toBeDefined();
    // suff:'space': body x = firstLineX (18) + markerW (16) + one space (16px) = 50.
    // The key assertion is that the body is pushed RIGHT of the marker band (not
    // overlapping the bullet at x=18), i.e. ≥ marker end (18 + 16 = 34).
    expect(body!.x).toBeGreaterThanOrEqual(34);
    expect(body!.x).toBeCloseTo(50, 5);
  });
});

// ECMA-376 §17.9.28: with left = hanging the marker starts at the margin.
// Word (corpus docx-039 section A) starts the first-line body right after the
// marker for suff nothing, after the marker and one space for suff space, and
// at the left indent only for suff tab.
describe('numbering suffix inside the hanging region', () => {
  const num = (suff: 'nothing' | 'space' | 'tab'): NumberingInfo => ({
    numId: 4, level: 0, format: 'decimal', text: '1.', indentLeft: 36, tab: 36, suff,
  });

  it.each([
    // Mock advance = characters x 16px; the marker "1." spans [0, 32].
    ['nothing', 32],
    ['space', 48],
    ['tab', 36],
  ] as const)('starts the %s-suffix body at %dpx', async (suff, expectedX) => {
    const { runs } = await render(num(suff), undefined, -36);
    expect(runs.find((r) => r.text === 'body')?.x).toBeCloseTo(expectedX, 5);
  });
});
