import { compatProfile } from './test-support/compat-environment.test-support.js';
import { describe, it, expect } from 'vitest';
import { DEFAULT_KINSOKU_RULES } from '@silurus/ooxml-core';
import { createLayoutServices } from './layout-runtime.js';
import { acquireShapeTextBoxLayout } from './layout/paragraph.js';
import { textBoxAcquisitionInput } from './parser-model.js';
import type { ParagraphLayoutContext } from './layout-context.js';
import type { DocxDocumentModel, ShapeRun } from './types';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import { DocxFindController } from './find.js';
import { textRunsForPage } from './text-run-projection.js';
import type { BodyElement, DocParagraph, DocSettings, DocxTextRun, SectionProps } from './types';

// WORD_KASHIDA_LINE_FIT (#2008): Windows Word reserves 10% (mediumKashida)
// and 20% (highKashida) of the line width in line fit, still justifies the
// lines to the full width, and opens no inter-CJK gaps on soft-wrapped kashida
// and thaiDistribute lines. Synthetic controls blk-0898-kfit, -kfitn and
// -kfit5 in compatibility modes unset, 11, 12, 14 and 15.

/** Stub glyph advance: every character 0.5 em (10 pt at 20 pt). */
function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p * 0.5,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

// A 360 pt band from x = 20 to x = 380.
const section: SectionProps = {
  pageWidth: 400, pageHeight: 400,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};
const MODE_15: DocSettings = { compatibilityMode: 15 };

function textRun(text: string, extra: Partial<DocxTextRun> = {}): DocParagraph['runs'][number] {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null, ...extra,
  };
  return { type: 'text', ...run } as DocParagraph['runs'][number];
}

function para(
  runs: DocParagraph['runs'],
  alignment: DocParagraph['alignment'],
  extra: Partial<DocParagraph> = {},
): BodyElement {
  const p: DocParagraph = {
    alignment, indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs, defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', ...extra,
  };
  return { type: 'paragraph', ...p } as BodyElement;
}

function lines(body: BodyElement, settings?: DocSettings): LineLayout[] {
  const node = layoutBodyModel([body], section, makeCtx(), {}, settings).pages[0]!.layers.body[0]!;
  if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
  return [...node.lines];
}

/** Every visible character of the line with its retained left edge (the
 * placement origin plus its cluster offset), in visual order. */
function characters(line: LineLayout): Array<{ character: string; xPt: number }> {
  return line.placements.filter((p): p is TextPlacement => p.kind === 'text')
    .flatMap((placement) => {
      const characters = [...placement.text];
      expect(placement.clusters).toHaveLength(characters.length);
      return placement.clusters.map((cluster, index) => ({
        character: characters[index]!,
        xPt: placement.origin.xPt + cluster.offset.xPt,
      }));
    })
    .filter(({ character }) => character.trim() !== '')
    .sort((a, b) => a.xPt - b.xPt);
}
const start = (line: LineLayout): number => characters(line)[0]!.xPt;
const end = (line: LineLayout): number => characters(line).at(-1)!.xPt + 10;
const paintedWords = (line: LineLayout) => line.placements
  .filter((p): p is TextPlacement => p.kind === 'text')
  .flatMap(placement => placement.paintOps.filter(op => /\S/.test(op.text)).map(op => ({
    text: op.text.trim(), left: placement.origin.xPt + op.offset.xPt,
    width: [...op.text.trim()].length * 10,
  }))).sort((a, b) => a.left - b.left);

const MODES: Array<DocSettings | undefined> = [undefined, { compatibilityMode: 14 }, MODE_15];
// Twenty 40 pt words: a line of n words is 50n - 10 pt wide.
const WORDS = Array.from({ length: 20 }, () => 'aaaa').join(' ');
const wordsOn = (line: LineLayout): number => characters(line).length / 4;

it('preserves uncompressed mixed-run distribute extents while fitting gains compression', () => {
  const [line] = lines(para([
    textRun('Label '), textRun('אבגד אבג אבג', { rtl: true }),
  ], 'distribute'), MODE_15);
  // The short source fits naturally. Reusing scalar compression opportunities
  // for its positive slack puts a gap beyond the final physical word instead
  // of retaining the established full-band visible extent.
  expect(start(line!)).toBeCloseTo(20);
  expect(end(line!)).toBeCloseTo(380);
});

it('places the authored leading label before its Arabic island in production layout', () => {
  const content = 'Label هذا نص عربي';
  const [first] = lines(para([textRun(content)], 'left', { bidi: true }), MODE_15);
  const placed = first!.placements.filter((p): p is TextPlacement => p.kind === 'text');
  expect([...placed].sort((a, b) => a.origin.xPt - b.origin.xPt).map(p => p.text.trim()))
    .toEqual(['Label', 'عربي', 'نص', 'هذا']);
  expect([...placed].sort((a, b) => a.range.start - b.range.start).map(p => p.text).join(''))
    .toBe(content);
});

it('keeps the authored label at the left of a validated distribute source-cell span', () => {
  const content = 'Label זהו טקסט';
  const [first] = lines(para([textRun(content)], 'distribute', { bidi: true }), MODE_15);
  const placed = first!.placements.filter((p): p is TextPlacement => p.kind === 'text');
  expect(placed.filter(p => /\S/.test(p.text)).sort((a, b) => a.origin.xPt - b.origin.xPt).map(p => p.text.trim()))
    .toEqual(['Label', 'טקסט', 'זהו']);
  expect([...placed].sort((a, b) => a.range.start - b.range.start).map(p => p.text).join(''))
    .toBe(content);
});

it.each([
  { leadingSpaceOwner: 'ltr', before: 'אבגד הוזח', latin: ' Xray ', origins: [20, 100, 180, 260, 340] },
  { leadingSpaceOwner: 'rtl', before: 'אבגד הוזח ', latin: 'Xray ', origins: [20, 100, 140, 260, 340] },
])('keeps four source spaces in their authored $leadingSpaceOwner span', ({ before, latin, origins }) => {
  // Same visible text and 240pt natural width in a360pt band. Each source
  // SPACE owns40pt, but two spaces on the Latin word's right share one gap
  // when its preceding SPACE belongs to the RTL run instead of the LTR span.
  const runs = [textRun(before, { rtl: true }), textRun(latin), textRun('טיכל מנסע', { rtl: true })];
  const [first] = lines(para(runs, 'distribute', { bidi: true }), MODE_15);
  const words = paintedWords(first!);
  expect(words.map(word => word.text)).toEqual(['מנסע', 'טיכל', 'Xray', 'הוזח', 'אבגד']);
  expect(words.map(word => word.left)).toEqual(origins);
  expect(words.at(-1)!.left + words.at(-1)!.width).toBe(380);
  const source = first!.placements.filter((p): p is TextPlacement => p.kind === 'text')
    .sort((a, b) => a.range.start - b.range.start);
  expect(source.map(p => p.text).join('')).toBe('אבגד הוזח Xray טיכל מנסע');
  expect(source.filter(p => p.text === ' ').map(p => p.advancePt)).toEqual([40, 40, 40, 40]);
});

it('resolves the space inside an LTR word group in its complete RTL host', () => {
  // The middle space is bounded by two L words and must retain their even
  // level. Resolving each space alone at RTL base would reverse Xray/Yoke.
  const [first] = lines(para([
    textRun('אבגד', { rtl: true }), textRun(' Xray Yoke '), textRun('הוזח', { rtl: true }),
  ], 'distribute', { bidi: true }), MODE_15);
  const words = paintedWords(first!);
  expect(words.map(word => word.text)).toEqual(['הוזח', 'Xray', 'Yoke', 'אבגד']);
  // Four 40 pt words leave 200 pt for the three source spaces.
  for (let index = 1; index < words.length; index += 1) {
    expect(words[index]!.left - words[index - 1]!.left - words[index - 1]!.width).toBeCloseTo(200 / 3);
  }
});

it('orders an unmarked run from left to right, a word of two directions included', () => {
  const content = 'עבריתXray Yoke טקסט';
  const [first] = lines(para([textRun(content)], 'left', { bidi: true }), MODE_15);
  const placed = first!.placements.filter((p): p is TextPlacement => p.kind === 'text');
  expect([...placed].sort((a, b) => a.origin.xPt - b.origin.xPt).map(p => p.text.trim()))
    .toEqual(['עברית', 'Xray', 'Yoke', 'טקסט']);
  expect([...placed].sort((a, b) => a.range.start - b.range.start).map(p => p.text).join(''))
    .toBe(content);
});

it('orders a right-to-left run from right to left in a left-to-right paragraph', () => {
  const content = 'Label זהו טקסט';
  const [first] = lines(para([textRun(content, { rtl: true })], 'left'), MODE_15);
  const placed = first!.placements.filter((p): p is TextPlacement => p.kind === 'text');
  expect(placed.filter(p => /\S/.test(p.text)).sort((a, b) => a.origin.xPt - b.origin.xPt).map(p => p.text.trim()))
    .toEqual(['טקסט', 'זהו', 'Label']);
  expect([...placed].sort((a, b) => a.range.start - b.range.start).map(p => p.text).join(''))
    .toBe(content);
});

describe('WORD_KASHIDA_LINE_FIT', () => {
  it('keeps the full width before mode 15 under a negative trailing indent', () => {
    // blk-0898-floats-negind (-5 to -56.7pt) and blk-0898-kfit9 S014-S016:
    // every negative trailing indent removes the reserve before mode 15. A
    // -40pt right indent widens the band to 400pt: eight words (390 pt) fit,
    // as in a both paragraph; at -5pt (365pt) seven do, where the reserve of
    // the column (72pt) would leave five.
    for (const settings of [undefined, { compatibilityMode: 11 }, { compatibilityMode: 14 }]) {
      for (const [indentRight, words] of [[-40, 8], [-5, 7]] as const) {
        for (const alignment of ['mediumKashida', 'highKashida'] as const) {
          const [first] = lines(para([textRun(WORDS)], alignment, { indentRight }), settings);
          const [plain] = lines(para([textRun(WORDS)], 'both', { indentRight }), settings);
          expect(wordsOn(first!), `${alignment} ${indentRight} mode ${settings?.compatibilityMode}`).toBe(wordsOn(plain!));
          expect(wordsOn(first!)).toBe(words);
        }
      }
    }
    // From mode 15 the share of the line's own width stays: 0.8 x 400 = 320 holds 6 words.
    const [mode15] = lines(para([textRun(WORDS)], 'highKashida', { indentRight: -40 }), MODE_15);
    expect(wordsOn(mode15!)).toBe(6);
  });

  it('fits medium and high kashida lines into 0.9 and 0.8 of the width', () => {
    for (const settings of MODES) {
      const expected: Array<[DocParagraph['alignment'], number]> = [
        ['both', 7], ['distribute', 7], ['lowKashida', 7], ['thaiDistribute', 7],
        // 0.9 × 360 = 324 pt holds 6 words (290 pt), not 7 (340 pt).
        ['mediumKashida', 6],
        // 0.8 × 360 = 288 pt holds 5 words (240 pt), not 6 (290 pt).
        ['highKashida', 5],
      ];
      for (const [alignment, count] of expected) {
        const [first, second] = lines(para([textRun(WORDS)], alignment), settings);
        expect(wordsOn(first!), `${alignment} mode ${settings?.compatibilityMode}`).toBe(count);
        // Paint still justifies the soft-wrapped line to the full width.
        expect(end(first!)).toBeCloseTo(380);
        expect(wordsOn(second!)).toBe(count);
      }
    }
  });

  it('reserves a share of the line width from mode 15 and of the width from the leading indent before it', () => {
    // highKashida with a 50 pt right indent (310 pt line): mode 15 fits
    // 0.8 × 310 = 248 pt (5 words); earlier modes 310 - 0.2 × 360 = 238 pt
    // (4 words). A 50 pt left indent reserves 0.2 × 310 in every mode.
    for (const settings of MODES) {
      const [right] = lines(para([textRun(WORDS)], 'highKashida', { indentRight: 50 }), settings);
      expect(wordsOn(right!), `mode ${settings?.compatibilityMode}`).toBe(settings === MODE_15 ? 5 : 4);
      const [left] = lines(para([textRun(WORDS)], 'highKashida', { indentLeft: 50 }), settings);
      expect(wordsOn(left!), `mode ${settings?.compatibilityMode}`).toBe(5);
    }
  });

  it('keeps first-line and hanging offsets out of the pre-15 reserve', () => {
    // A 50 pt left indent with a 50 pt hanging indent: the first line is
    // 360 pt wide, later lines 310 pt. Before mode 15 both lose
    // 0.2 × (360 - 50) = 62 pt (298 pt: 6 words; 248 pt: 5 words); mode 15
    // fits 0.8 of each (288 pt: 5 words; 248 pt: 5 words).
    for (const settings of MODES) {
      const [first, second] = lines(
        para([textRun(WORDS)], 'highKashida', { indentLeft: 50, indentFirst: -50 }), settings);
      expect(wordsOn(first!), `mode ${settings?.compatibilityMode}`).toBe(settings === MODE_15 ? 5 : 6);
      expect(wordsOn(second!)).toBe(5);
    }
  });

  it('takes the start indent of a right-to-left paragraph for the pre-15 reserve', () => {
    const hebrew = Array.from({ length: 20 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ');
    const rtl = { bidi: true } as Partial<DocParagraph>;
    for (const settings of MODES) {
      // w:left is the start indent: 305 - 0.2 × 305 = 244 pt (5 words).
      const [start] = lines(para([textRun(hebrew)], 'highKashida', { ...rtl, indentLeft: 55 }), settings);
      expect(wordsOn(start!), `mode ${settings?.compatibilityMode}`).toBe(5);
      // w:right is the end indent: 305 - 0.2 × 360 = 233 pt (4 words) before
      // mode 15, 0.8 × 305 = 244 pt (5 words) from it.
      const [end] = lines(para([textRun(hebrew)], 'highKashida', { ...rtl, indentRight: 55 }), settings);
      expect(wordsOn(end!), `mode ${settings?.compatibilityMode}`).toBe(settings === MODE_15 ? 5 : 4);
    }
  });

  it('force-breaks an over-wide word at the fit width', () => {
    // A 40-character word (400 pt) under highKashida is force-broken where it
    // overflows 288 pt.
    const [first] = lines(para([textRun('b'.repeat(40))], 'highKashida'));
    expect(characters(first!)).toHaveLength(28);
  });

  it('leaves a soft-wrapped space-free CJK line at its natural width', () => {
    // 11 pt ideographs: 32 fill 352 pt of the 360 pt band.
    const cjk = textRun('\u3042'.repeat(70), { fontSize: 22 });
    for (const settings of MODES) {
      for (const alignment of ['lowKashida', 'thaiDistribute'] as const) {
        const [first] = lines(para([cjk], alignment, { defaultFontSize: 22 }), settings);
        expect(characters(first!)).toHaveLength(32);
        expect(end(first!) + 1).toBeCloseTo(372);
      }
      const [medium] = lines(para([cjk], 'mediumKashida', { defaultFontSize: 22 }), settings);
      // 0.9 × 360 = 324 pt: 29 ideographs, unstretched.
      expect(characters(medium!)).toHaveLength(29);
      expect(end(medium!) + 1).toBeCloseTo(20 + 29 * 11);
      for (const alignment of ['both', 'distribute'] as const) {
        const [first] = lines(para([cjk], alignment, { defaultFontSize: 22 }), settings);
        expect(end(first!) + 1).toBeCloseTo(380);
      }
    }
  });

  it('stretches only the spaces of a mixed soft-wrapped kashida line', () => {
    // 'ab ' (30 pt) and 25 ideographs of 13 pt leave 5 pt of slack.
    const runs = [textRun('ab '), textRun('\u3042'.repeat(70), { fontSize: 26 })];
    const [kashida] = lines(para(runs, 'lowKashida'));
    const placed = characters(kashida!);
    const pitches = placed.slice(3).map((char, index) => char.xPt - placed[index + 2]!.xPt);
    expect(Math.max(...pitches)).toBeCloseTo(13);
    expect(end(kashida!) + 3).toBeCloseTo(380);
    const [both] = lines(para(runs, 'both'));
    const bothPlaced = characters(both!);
    expect(bothPlaced[3]!.xPt - bothPlaced[2]!.xPt).toBeGreaterThan(13.1);
  });
});

describe('WORD_RTL_LINE_END_SPACE_HANGS', () => {
  it('fits a right-to-left line by its visible prefix under every alignment', () => {
    // A 345 pt line: seven words are 340 pt visible, 350 pt with the line-end
    // space.
    const hebrew = Array.from({ length: 20 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ');
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    for (const settings of MODES) {
      const [both] = lines(para([textRun(hebrew)], 'both', rtl), settings);
      expect(wordsOn(both!), `mode ${settings?.compatibilityMode}`).toBe(7);
      // Left and the other alignments hang it alike (#2075).
      for (const alignment of ['left', 'center', 'right', 'distribute', 'lowKashida'] as const) {
        const [line] = lines(para([textRun(hebrew)], alignment, rtl), settings);
        expect(wordsOn(line!), `${alignment} mode ${settings?.compatibilityMode}`).toBe(7);
      }
    }
  });

  it('hangs the line-end space past the end edge and keeps the visible text in the band', () => {
    // The band runs from x = 35 (15 pt end indent on the left) to x = 380.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    const hebrew = Array.from({ length: 20 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ');
    for (const settings of MODES) {
      // Seven words justified across the band, the space hanging outside.
      const [justified] = lines(para([textRun(hebrew, { rtl: true })], 'both', rtl), settings);
      expect(start(justified!)).toBeCloseTo(35);
      expect(end(justified!)).toBeCloseTo(380);
      // A 340 pt single word with its space (350 pt) fits the 345 pt band and
      // stays at the start edge.
      const word = '\u05d0'.repeat(34);
      const [single] = lines(para([textRun(`${word} ${word}`, { rtl: true })], 'both', rtl), settings);
      expect(characters(single!)).toHaveLength(34);
      expect(end(single!)).toBeCloseTo(380);
      expect(start(single!)).toBeCloseTo(40);
      // highKashida: the line-end space hangs as well.
      const [kashida] = lines(para([textRun(hebrew, { rtl: true })], 'highKashida', rtl), settings);
      expect(end(kashida!)).toBeCloseTo(380);
      expect(start(kashida!)).toBeCloseTo(35);
      // Latin text keeps its line-end space at the right of its run, where it
      // hangs past the start edge (blk-0898-kfit6 BL lines).
      const [latin] = lines(para([textRun(WORDS)], 'both', rtl), settings);
      expect(wordsOn(latin!)).toBe(7);
      expect(start(latin!)).toBeCloseTo(35);
      expect(end(latin!)).toBeCloseTo(380);
    }
  });
  it('keeps the visible text of a hanging line in the band under every alignment', () => {
    // The band runs from x = 35 to x = 380; seven words are 340 pt visible
    // and 350 pt with the line-end space, so the space must stand outside.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    const hebrew = Array.from({ length: 20 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ');
    for (const settings of MODES) {
      for (const text of [hebrew, WORDS]) {
        for (const alignment of ['left', 'start', 'center', 'right', 'end', 'distribute', 'lowKashida'] as const) {
          const [line] = lines(para([textRun(text)], alignment, rtl), settings);
          const label = `${alignment} mode ${settings?.compatibilityMode} ${text === WORDS ? 'latin' : 'hebrew'}`;
          expect(wordsOn(line!), label).toBe(7);
          expect(start(line!), label).toBeGreaterThanOrEqual(35 - 1e-6);
          expect(end(line!), label).toBeLessThanOrEqual(380 + 1e-6);
        }
      }
    }
  });
  it('keeps a lowKashida line-end space inside the band while it fits', () => {
    // Word spreads lowKashida lines only in part: the line-end space stays in
    // the band unless the line overflows, and only the overflow hangs. Six
    // words and a space (300 pt) leave a 45 pt slack in the 345 pt band; a
    // seventh word does not fit there, so the line holds six words.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    const word = '\u05d0\u05d1\u05d2\u05d3';
    const text = Array.from({ length: 6 }, () => word).join(' ') + ` ${'\u05d0'.repeat(10)} ${word}`;
    for (const settings of MODES) {
      const [first] = lines(para([textRun(text)], 'lowKashida', rtl), settings);
      const clusters = first!.placements.filter((p): p is TextPlacement => p.kind === 'text')
        .flatMap((placement) => placement.clusters.map((cluster) => placement.origin.xPt + cluster.offset.xPt));
      expect(wordsOn(first!), `mode ${settings?.compatibilityMode}`).toBe(6);
      // The space keeps the band's last 10 pt: the visible text starts at 45.
      expect(start(first!), `mode ${settings?.compatibilityMode}`).toBeCloseTo(45, 6);
      expect(Math.min(...clusters)).toBeGreaterThanOrEqual(35 - 1e-6);
    }
  });

  it('charges a mode-15 paragraph-final space whose run direction differs from the paragraph', () => {
    // WORD_MODE15_MIXED_DIRECTION_FINAL_SPACE: seven 40 pt words and their
    // final space fill 340 + 10 pt of a 345 pt band. In mode 15 the final space
    // of a w:rtl run in a left-to-right paragraph, or of an unmarked run in a
    // bidi paragraph, counts, so the last word wraps; matched directions and
    // earlier modes keep the visible fit and one line.
    const hebrew = `${Array.from({ length: 7 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ')} `;
    const latin = `${Array.from({ length: 7 }, () => 'abcd').join(' ')} `;
    const cases = [
      { text: hebrew, run: { rtl: true }, ppr: { indentRight: 15 }, mismatched: true },
      { text: latin, run: {}, ppr: { bidi: true, indentRight: 15 }, mismatched: true },
      { text: hebrew, run: { rtl: true }, ppr: { bidi: true, indentRight: 15 }, mismatched: false },
      { text: latin, run: {}, ppr: { indentRight: 15 }, mismatched: false },
    ];
    for (const settings of MODES) {
      for (const [index, item] of cases.entries()) {
        const all = lines(para([textRun(item.text, item.run as Partial<DocxTextRun>)], 'left', item.ppr as Partial<DocParagraph>), settings);
        const mode15 = settings?.compatibilityMode === 15;
        expect(all, `case ${index} mode ${settings?.compatibilityMode}`).toHaveLength(mode15 && item.mismatched ? 2 : 1);
        // A separately formatted final space is judged with its word: the same
        // break, never a space-only line.
        const split = lines(para([textRun(item.text.trimEnd(), item.run as Partial<DocxTextRun>),
          textRun(' ', { ...(item.run as Partial<DocxTextRun>), color: 'FF0000' })], 'left', item.ppr as Partial<DocParagraph>), settings);
        expect(split.map(wordsOn), `split case ${index} mode ${settings?.compatibilityMode}`).toEqual(all.map(wordsOn));
      }
    }
  });

  it('fits a split or hyphenatable right-to-left word by the visible prefix too', () => {
    // A 345 pt band: 150 pt + space + 180 pt is 340 pt visible (350 pt with
    // the line-end space) and stays on the first line.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    const w1 = '\u05d0'.repeat(15);
    const half = '\u05d1'.repeat(9);
    for (const settings of MODES) {
      const [split] = lines(para([textRun(`${w1} ${half}`), textRun(`${half} `, { color: 'FF0000' }), textRun('\u05d2'.repeat(5))], 'both', rtl), settings);
      expect(characters(split!)).toHaveLength(33);
      // The visible text stays in the band at its start edge.
      expect(start(split!)).toBeGreaterThanOrEqual(35 - 1e-6);
      expect(end(split!)).toBeCloseTo(380);
      const soft = textRun('', { optionalHyphen: true } as Partial<DocxTextRun>);
      const [hyphen] = lines(para([textRun(`${w1} ${half}`), soft, textRun(`${half} `), textRun('\u05d2'.repeat(5))], 'both', rtl), settings);
      expect(characters(hyphen!).map(({ character }) => character).join('')).not.toContain('-');
      expect(characters(hyphen!)).toHaveLength(33);
    }
  });

  it('keeps a mixed-direction justified line inside the band when its line-end space is drawn inside', () => {
    // Alternating Latin and Hebrew words; the line ends with a Latin word
    // drawn leftmost, so its line-end space sits between runs.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    const text = Array.from({ length: 20 }, (_, index) => index % 2 === 0 ? 'abcd' : '\u05d0\u05d1\u05d2\u05d3').join(' ');
    for (const settings of MODES) {
      const [line] = lines(para([textRun(text)], 'both', rtl), settings);
      expect(characters(line!)).toHaveLength(28);
      expect(start(line!)).toBeGreaterThanOrEqual(35 - 1e-6);
      expect(end(line!)).toBeLessThanOrEqual(380 + 1e-6);
    }
  });

  it('keeps a final right-to-left line admitted by its visible width inside the band', () => {
    // A 340 pt Latin word and its 10 pt space in a 345 pt band, final line.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    for (const settings of MODES) {
      const [final] = lines(para([textRun(`${'a'.repeat(34)} `)], 'both', rtl), settings);
      expect(start(final!)).toBeCloseTo(35);
      expect(end(final!)).toBeCloseTo(375);
      // With room for the space it stays inside the band, as before.
      const [short] = lines(para([textRun(`${'a'.repeat(20)} `)], 'both', rtl), settings);
      expect(end(short!)).toBeCloseTo(370);
    }
  });
  it('hangs a Latin line-end space after Arabic-Indic digits, which are not right-to-left letters', () => {
    // 25 digits, a space, 8 Latin letters and a space: 340 pt visible in the
    // 345 pt band. The digits are weak, so the Latin run is drawn rightmost
    // and its space hangs: one line.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    for (const settings of MODES) {
      const all = lines(para([textRun(`${'\u0661'.repeat(25)} `), textRun(`${'b'.repeat(8)} `)], 'both', rtl), settings);
      expect(all, `mode ${settings?.compatibilityMode}`).toHaveLength(1);
    }
  });

  it('absorbs an overflowing line-end space drawn between segments of a final line', () => {
    // A 250 pt Hebrew word, a space, an 80 pt Latin word and its space: 340 pt
    // visible, 350 pt in all, in a 345 pt band. The Latin word is drawn
    // leftmost, so its space sits between the two words and takes the 5 pt.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    for (const settings of MODES) {
      const [final] = lines(para([
        textRun(`${'\u05d0'.repeat(25)} `, { rtl: true }),
        textRun(`${'a'.repeat(8)} `),
      ], 'both', rtl), settings);
      expect(characters(final!)).toHaveLength(33);
      expect(start(final!)).toBeCloseTo(35);
      expect(end(final!)).toBeCloseTo(380);
    }
  });
  it('charges the right-to-left line-end space where it cannot hang (wordWrap off)', () => {
    const rtl = { bidi: true, indentRight: 15, wordWrap: false } as Partial<DocParagraph>;
    const hebrew = Array.from({ length: 20 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ');
    for (const settings of MODES) {
      const [first] = lines(para([textRun(hebrew)], 'both', rtl), settings);
      expect(wordsOn(first!)).toBe(6);
      expect(start(first!)).toBeGreaterThanOrEqual(35 - 1e-6);
      expect(end(first!)).toBeLessThanOrEqual(380 + 1e-6);
    }
  });

  it('resolves split line-end spaces on the sides where each is drawn', () => {
    // Seven Latin words fill 340 pt of a 345 pt right-to-left band; the line
    // ends with the seventh word's space and a separately coloured space.
    const rtl = { bidi: true, indentRight: 15 } as Partial<DocParagraph>;
    const seven = Array.from({ length: 7 }, () => 'aaaa').join(' ');
    for (const settings of MODES) {
      const [first] = lines(para([textRun(`${seven} `), textRun(' ', { color: 'FF0000' }), textRun('bbbb cccc')], 'both', rtl), settings);
      expect(wordsOn(first!)).toBe(7);
      expect(start(first!)).toBeCloseTo(35);
      expect(end(first!)).toBeCloseTo(380);
    }
  });

  it('excludes a line-end space suffix split across runs from optional-hyphen fitting', () => {
    // A 345 pt band from x = 20: 150 pt + space + a 180 pt word holding a
    // soft hyphen is 340 pt visible; its space and a separately coloured one follow.
    const ltr = { indentRight: 15 } as Partial<DocParagraph>;
    const soft = textRun('', { optionalHyphen: true } as Partial<DocxTextRun>);
    for (const settings of MODES) {
      const [first] = lines(para([textRun(`${'a'.repeat(15)} ${'b'.repeat(9)}`), soft, textRun(`${'b'.repeat(9)} `),
        textRun(' ', { color: 'FF0000' }), textRun('cccc')], 'both', ltr), settings);
      expect(characters(first!).map(({ character }) => character).join('')).not.toContain('-');
      expect(characters(first!)).toHaveLength(33);
      expect(end(first!)).toBeCloseTo(365);
    }
  });
  it('absorbs an admitted interior line-end space before justification, with no glyph overlap', () => {
    // 360 pt band from x = 20; runs a×15 + space, Hebrew×13 + two spaces,
    // a×4 + two spaces, another word: 370 pt natural, 350 pt visible.
    const rtl = { bidi: true } as Partial<DocParagraph>;
    for (const settings of MODES) {
      const [first] = lines(para([textRun(`${'a'.repeat(15)} `), textRun(`${'\u05d0'.repeat(13)}  `),
        textRun(`${'a'.repeat(4)}  `), textRun('bbbbb')], 'both', rtl), settings);
      const xs = characters(first!).map(({ xPt }) => xPt);
      expect(xs).toHaveLength(32);
      for (let index = 1; index < xs.length; index += 1) {
        expect(xs[index]! - xs[index - 1]!).toBeGreaterThanOrEqual(10 - 1e-6);
      }
      expect(xs[0]!).toBeGreaterThanOrEqual(20 - 1e-6);
      expect(xs.at(-1)! + 10).toBeLessThanOrEqual(380 + 1e-6);
    }
  });
});
it.each([
  { alignment: 'mediumKashida', charged: 7, visible: 8 },
  { alignment: 'highKashida', charged: 6, visible: 7 },
] as const)('keeps Arabic source RTL ownership distinct in $alignment soft fitting', ({ alignment, charged, visible }) => {
  // Three glyphs are 30pt and each space 10pt. The 345pt band leaves
  // 310.5pt / 276pt after the existing 10% / 20% reserve respectively.
  const arabic = Array.from({ length: 12 }, () => '\u0628\u062a\u062b').join(' ') + ' ';
  const latin = Array.from({ length: 12 }, () => 'abc').join(' ') + ' ';
  const acquire = (content: string, rtl?: boolean, cs?: boolean, settings = MODE_15) => lines(para([
    textRun(content, { ...(rtl === undefined ? {} : { rtl }), ...(cs === undefined ? {} : { cs }) }),
  // Mode14 reserves against the pre-indent360pt frame; a349pt line keeps
  // the same visible/full-space boundary (313pt medium /277pt high).
  ], alignment, { bidi: true, indentRight: settings.compatibilityMode === 14 ? 11 : 15, wordWrap: true }), settings);
  const retainedCases = [
    { content: arabic, retained: acquire(arabic), expected: charged },
    { content: arabic, retained: acquire(arabic, false), expected: charged },
    { content: arabic, retained: acquire(arabic, true), expected: visible },
    { content: arabic, retained: acquire(arabic, undefined, true), expected: visible },
    { content: arabic, retained: acquire(arabic, undefined, undefined, { compatibilityMode: 14 }), expected: visible },
    // The original non-Arabic counters keep the existing visible fit.
    { content: latin, retained: acquire(latin), expected: visible },
  ];
  if (alignment === 'mediumKashida') {
    // A genuine authored formatting seam is outside the homogeneous source rule.
    const cut = arabic.indexOf(' ') + 1;
    retainedCases.push({ content: arabic, expected: visible, retained: lines(para([
      textRun(arabic.slice(0, cut)), textRun(arabic.slice(cut), { bold: true }),
    ], alignment, { bidi: true, indentRight: 15, wordWrap: true }), MODE_15) });
  }
  for (const { content, retained, expected } of retainedCases) {
    const logical = retained.flatMap(line => line.placements
      .filter((p): p is TextPlacement => p.kind === 'text'))
      .sort((a, b) => a.range.start - b.range.start);
    let cursor = 0;
    for (const placement of logical) {
      expect(placement.range.start).toBe(cursor);
      expect(placement.range.end - placement.range.start).toBe(placement.text.length);
      cursor = placement.range.end;
    }
    expect(cursor).toBe(content.length);
    expect(logical.map(p => p.text).join('')).toBe(content);
    const firstSource = retained[0]!.placements.filter((p): p is TextPlacement => p.kind === 'text')
      .sort((a, b) => a.range.start - b.range.start).map(p => p.text).join('');
    expect.soft(firstSource.trim().split(/\s+/), `sourceRTL ownership: expected ${expected}`).toHaveLength(expected);
  }
});


it('does not infer authored Arabic direction from a flattened compatibility text box', () => {
  const content = Array.from({ length: 12 }, () => '\u0628\u062a\u062b').join(' ') + ' ';
  const body = lines(para([textRun(content)], 'mediumKashida', {
    bidi: true, indentRight: 15, wordWrap: true,
  }), MODE_15);
  const ctx = makeCtx();
  const model = { section, body: [], settings: MODE_15,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null }, fontFamilyClasses: {},
  } as unknown as DocxDocumentModel;
  const context: ParagraphLayoutContext = {
    lineGrid: { active: false, pitchPt: null },
    characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
    rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
    physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0,
    lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0,
    baseRtl: false, isJustified: false, stretchLastLine: false,
    tabStops: [], hasRuby: false, hasEastAsianText: false,
    kinsoku: DEFAULT_KINSOKU_RULES, defaultTabPt: 36, overflowPunct: true,
  };
  const shape = {
    type: 'shape', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
    textBlocks: [{ text: content, fontSizePt: 20, alignment: 'mediumKashida', bidi: true,
      runs: [{ text: content, fontSizePt: 20, fontFamily: 'NotInMetrics' }], }],
    textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
  } as unknown as ShapeRun;
  const source = { story: 'textbox' as const, storyInstance: 'compatibility', path: [] as number[] };
  const acquired = acquireShapeTextBoxLayout(shape,
    { xPt: 0, yPt: 0, widthPt: 345, heightPt: 400 }, {
      id: 'compatibility', source, flowDomainId: 'compatibility', context,
      measurer: { context: ctx, fontFamilyClasses: {} },
      environment: { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), documentHasEastAsianText: false,
        pageWritingMode: 'horizontal-tb', layoutServices: createLayoutServices(model, { measureContext: ctx }) },
      input: textBoxAcquisitionInput(shape, source),
    });
  const child = acquired?.story.blocks[0];
  if (child?.kind !== 'paragraph') throw new Error('expected compatibility paragraph');
  // Same glyph/space metrics: body knows its source RTL was absent; the
  // flattened public shape model cannot establish that source provenance.
  expect(characters(body[0]!).length / 3).toBe(7);
  expect(characters(child.lines[0]!).length / 3).toBe(8);
});

// WORD_RUN_DIRECTION_ISOLATE at a soft line end (blk-0898-kfit6 LA rows,
// w2041-final and blk-0898-bidi-order rows; Hebrew here, for no elongation).
describe('the space before a soft line end', () => {
  const hebrew = Array.from({ length: 20 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ');
  /** The gap between the label and the word right of it. */
  const seam = (line: LineLayout): number => characters(line)[3]!.xPt - characters(line)[2]!.xPt - 10;

  it('stays beside its right-to-left text after a left-to-right label', () => {
    const source = [textRun('Lab '), textRun(hebrew, { rtl: true })];
    for (const settings of MODES) {
      for (const alignment of ['both', 'mediumKashida', 'left', 'right'] as const) {
        const label = `${alignment} mode ${settings?.compatibilityMode}`;
        const [first] = lines(para(source, alignment), settings);
        const words = (characters(first!).length - 3) / 4;
        const natural = 40 + words * 50;
        const justified = alignment === 'both' || alignment === 'mediumKashida';
        // The label's space and the line-end space; the first takes a share.
        if (justified) expect(seam(first!), label).toBeGreaterThan(21);
        else expect(seam(first!), label).toBeCloseTo(20);
        expect(start(first!), label).toBeCloseTo(alignment === 'right' ? 380 - natural : 20);
        expect(end(first!), label).toBeCloseTo(alignment === 'left' ? 20 + natural : 380);
      }
    }
  });

  it('hangs outside a left-to-right line of right-to-left text alone', () => {
    for (const settings of MODES) {
      for (const alignment of ['both', 'mediumKashida', 'left', 'center', 'right'] as const) {
        const label = `${alignment} mode ${settings?.compatibilityMode}`;
        const [first] = lines(para([textRun(hebrew, { rtl: true })], alignment), settings);
        const justified = alignment === 'both' || alignment === 'mediumKashida';
        const slack = justified ? 0 : 360 - (characters(first!).length / 4 * 50 - 10);
        const before = alignment === 'right' ? slack : alignment === 'center' ? slack / 2 : 0;
        expect(start(first!), label).toBeCloseTo(20 + before);
        expect(end(first!), label).toBeCloseTo(380 - slack + before);
      }
    }
  });

  it('follows the text of an unmarked run before mode 15 and the run from it', () => {
    for (const settings of MODES) {
      const [first] = lines(para([textRun(`Lab ${hebrew}`)], 'left', { bidi: true }), settings);
      expect(seam(first!), `mode ${settings?.compatibilityMode}`).toBeCloseTo(settings?.compatibilityMode === 15 ? 10 : 20);
      expect(end(first!)).toBeCloseTo(380);
    }
  });

  it('stays at the right of a Latin run that ends a right-to-left line', () => {
    const source = [textRun(`${Array.from({ length: 5 }, () => '\u05d0\u05d1\u05d2\u05d3').join(' ')} `, { rtl: true }),
      textRun(WORDS)];
    for (const settings of MODES) {
      const [first] = lines(para(source, 'left', { bidi: true }), settings);
      const placed = characters(first!);
      const last = placed.findIndex(({ character }) => character !== 'a') - 1;
      expect(placed[last + 1]!.xPt - placed[last]!.xPt - 10, `mode ${settings?.compatibilityMode}`).toBeCloseTo(20);
    }
  });

  /** The left edge of the visible text; the band runs from 20 to 380. */
  const left = (line: LineLayout): number => Math.min(...characters(line).map(({ xPt }) => xPt));
  const right = (line: LineLayout): number => Math.max(...characters(line).map(({ xPt }) => xPt)) + 10;

  it('hangs whole on an unjustified right-to-left line where it leaves the text', () => {
    for (const settings of MODES) {
      for (const [text, rtl] of [[WORDS, false], [WORDS, true], [hebrew, true]] as const) {
        const at = (alignment: 'left' | 'center' | 'right') =>
          lines(para([textRun(text, { rtl })], alignment, { bidi: true }), settings)[0]!;
        const label = `${text.slice(0, 4)} rtl ${rtl} mode ${settings?.compatibilityMode}`;
        expect(left(at('right')), label).toBeCloseTo(20);
        expect(left(at('center')) + right(at('center')), label).toBeCloseTo(400);
        expect(right(at('left')), label).toBeCloseTo(380);
      }
    }
  });

  it('is part of a right-to-left line where its unmarked run follows right-to-left text', () => {
    const apart = hebrew.split(' ').flatMap((word) => [textRun(word, { rtl: true }), textRun(' ')]);
    for (const settings of MODES) {
      const mode15 = settings?.compatibilityMode === 15;
      for (const alignment of ['right', 'both'] as const) {
        const label = `${alignment} mode ${settings?.compatibilityMode}`;
        expect(left(lines(para(apart, alignment, { bidi: true }), settings)[0]!), label).toBeCloseTo(30);
        // Before mode 15 the space of one unmarked run stays with its text.
        expect(left(lines(para([textRun(hebrew)], alignment, { bidi: true }), settings)[0]!), label)
          .toBeCloseTo(mode15 ? 20 : 30);
      }
    }
  });

  it('stays between the texts of a justified right-to-left line', () => {
    const source = [textRun(`${hebrew.slice(0, 24)} `, { rtl: true }), textRun(WORDS)];
    for (const settings of MODES) {
      const [first] = lines(para(source, 'both', { bidi: true }), settings);
      const latin = characters(first!).filter(({ character }) => character === 'a');
      const seamPt = Math.min(...characters(first!).filter(({ character }) => character !== 'a').map(({ xPt }) => xPt))
        - Math.max(...latin.map(({ xPt }) => xPt)) - 10;
      expect([left(first!), right(first!)], `mode ${settings?.compatibilityMode}`)
        .toEqual([expect.closeTo(20), expect.closeTo(380)]);
      expect(seamPt).toBeGreaterThan(19.99);
    }
  });

  it('is part of a left-to-right line where a w:rtl run of its own follows Latin text', () => {
    const source = [textRun(WORDS.slice(0, 29)), textRun(' ', { rtl: true }), textRun(hebrew.replaceAll(' ', ''), { rtl: true })];
    for (const settings of MODES) {
      const [first] = lines(para(source, 'right'), settings);
      expect(right(first!), `mode ${settings?.compatibilityMode}`).toBeCloseTo(370);
    }
  });

  it('is read after its text, wherever it is drawn', async () => {
    const words = Array.from({ length: 40 }, (_, index) => `w${index + 10}`);
    const text = words.join(' ');
    const runsOf = (run: DocParagraph['runs'][number], alignment: DocParagraph['alignment'], settings?: DocSettings) =>
      textRunsForPage(layoutBodyModel([para([run], alignment, { bidi: true })], section, makeCtx(), {}, settings), 0, { scale: 1 });
    for (const settings of MODES) {
      for (const alignment of ['left', 'center', 'right', 'both'] as const) {
        const label = `${alignment} mode ${settings?.compatibilityMode}`;
        const runs = runsOf(textRun(text), alignment, settings);
        expect(runs.map((run) => run.text).join(''), label).toBe(text);
        const find = new DocxFindController(() => 1, async () => runs);
        // Every pair of words, those with a line end between them included.
        for (let index = 1; index < words.length; index += 1) {
          expect(await find.find(`${words[index - 1]} ${words[index]}`), label).toHaveLength(1);
        }
        // Words read from the left, each with the space after it.
        const read = runsOf(textRun(hebrew, { rtl: true }), alignment, settings).map((run) => run.text).join('');
        expect(read, label).toMatch(/^(?:[\u05d0-\u05d3]{4} ?)+$/u);
      }
    }
  });
});
