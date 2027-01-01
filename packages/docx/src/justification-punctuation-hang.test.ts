import { describe, it, expect } from 'vitest';
import { DEFAULT_KINSOKU_RULES, resolveWordKinsokuRules } from '@silurus/ooxml-core';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { createLayoutServices } from './layout-runtime.js';
import { verticalGlyphMeasurementServiceOf } from './layout/runtime-state.js';
import { acquireShapeTextBoxLayout } from './layout/paragraph.js';
import { normalizeInternalDocumentModel, textBoxAcquisitionInput } from './parser-model.js';
import { layoutDocument } from './document-layout.js';
import type { ParagraphLayoutContext } from './layout-context.js';
import { wordCjkClosingMarkHang, wordCjkClosingMarkHangRefused } from './layout/line-compatibility.js';
import type { LineLayout, ParagraphLayout, TextPlacement } from './layout/types.js';
import type {
  BodyElement, CellElement, DocParagraph, DocSettings, DocTable, DocTableCell, DocTableRow,
  DocxDocumentModel, DocxTextRun, SectionProps, ShapeRun,
} from './types';

// word-justification-punctuation-hang (#2038): synthetic Windows Word
// controls, every jc in compatibility modes unset, 11, 12, 14 and 15.

/** Stub advances in em: the space 0.25, everything else 0.5. */
function advanceEm(character: string): number {
  return character === ' ' ? 0.25 : 0.5;
}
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
        width: [...s].reduce((sum, character) => sum + advanceEm(character) * p, 0),
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

// A 360 pt band from x = 20 to x = 380: 36 CJK characters of 10 pt.
const section: SectionProps = {
  pageWidth: 400, pageHeight: 400,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

function textRun(text: string, color: string | null = null): DocParagraph['runs'][number] {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  return { type: 'text', ...run } as DocParagraph['runs'][number];
}

function para(runs: DocParagraph['runs'], alignment: DocParagraph['alignment']): BodyElement {
  const p: DocParagraph = {
    alignment, indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs, defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
  };
  return { type: 'paragraph', ...p } as BodyElement;
}

function lines(body: BodyElement, settings?: DocSettings, props?: Partial<SectionProps>): LineLayout[] {
  const node = layoutBodyModel([body], { ...section, ...props }, makeCtx(), {}, settings).pages[0]!.layers.body[0]!;
  if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
  return [...node.lines];
}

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
const text = (line: LineLayout): string => characters(line).map(({ character }) => character).join('');

const KANA = 'あいうえおかきくけこさしすせそたちつてとなにぬねのはひふへほまみむめもやゆよ';

describe('word-justified-hanging-mark-outside-band', () => {
  // The band ends at x = 380. A hanging mark starts there.
  const first = (content: string, alignment: string, settings: DocSettings, sectionProps = section) => {
    const all = characters(lines(
      para([textRun(content)], alignment as DocParagraph['alignment']), settings, sectionProps)[0]!);
    const pitch = (pair: string): number => {
      const index = all.findIndex(({ character }, at) => character === pair[0] && all[at + 1]?.character === pair[1]);
      return all[index + 1]!.xPt - all[index]!.xPt;
    };
    return { mark: all.at(-1)!, pitch };
  };
  const modes = [14, 15];
  const alignments = ['both', 'distribute'];

  it('fills the band before the mark and keeps the automatic gaps beside digits open', () => {
    // 35 cells of 10 pt and two gaps of 5 pt fill the band exactly.
    const filled = KANA.slice(0, 16) + '12' + KANA.slice(16, 33) + '。らりるれろ';
    // 34 cells, one gap and 5 pt to spare, which the gap takes.
    const spare = 'A' + KANA.slice(0, 34) + '。らりるれろ';
    for (const compatibilityMode of modes) for (const alignment of alignments) {
      const label = `${alignment} ${compatibilityMode}`;
      const line = first(filled, alignment, { compatibilityMode });
      expect(line.mark.character, label).toBe('。');
      expect(line.mark.xPt, label).toBeCloseTo(380, 6);
      expect(line.pitch('た1'), label).toBeCloseTo(15, 6);
      expect(line.pitch('2ち'), label).toBeCloseTo(15, 6);
      const other = first(spare, alignment, { compatibilityMode });
      expect(other.mark.xPt, label).toBeCloseTo(380, 6);
      expect(other.pitch('Aあ'), label).toBeCloseTo(20, 6);
    }
  });

  it('does not narrow the spaces of the line for the mark or an ideographic space after it', () => {
    for (const compatibilityMode of modes) for (const alignment of alignments) for (const after of ['', '\u3000']) {
      const content = KANA.slice(0, 17) + ' ' + KANA.slice(17, 32) + ' ' + KANA.slice(32, 35) + '。' + after + 'らりるれろ';
      const line = first(content, alignment, { compatibilityMode });
      const label = `${alignment} ${compatibilityMode} after ${after.codePointAt(0)}`;
      expect(line.mark.xPt, label).toBeCloseTo(380, 6);
      expect(line.pitch('ちつ'), label).toBeCloseTo(15, 6);
    }
    // Below mode 15, 32 letters and seven spaces of 5 pt are 5 pt short of the band.
    const words = 'abcde fghij klmno pqrst uvw xyz abc def, ghijk lmnop';
    const line = first(words, 'both', { compatibilityMode: 14, __eastAsianDefaultFont: true } as DocSettings);
    expect(line.mark.character).toBe(',');
    expect(line.mark.xPt).toBeCloseTo(380, 6);
    expect(line.pitch('ef')).toBeCloseTo(15 + 5 / 7, 6);
  });

  it('keeps the mark inside in mode 15 where a quarter of the spaces takes the whole overflow', () => {
    const spaced = (cells: number, spaces: number, after = 'らりるれろ') => [...KANA.slice(0, cells)]
      .map((character, index) => index > 0 && index <= spaces ? ' ' + character : character).join('') + '。' + after;
    for (const alignment of alignments) {
      // 32 cells, seven spaces and the mark overflow the band by 5 of at most 8.75pt.
      const kept = first(spaced(32, 7), alignment, { compatibilityMode: 15 });
      expect(kept.mark.character, alignment).toBe('。');
      expect(kept.mark.xPt, alignment).toBeCloseTo(370, 6);
      expect(kept.pitch('あい'), alignment).toBeCloseTo(15 - 5 / 7, 6);
      expect(kept.pitch('こさ'), alignment).toBeCloseTo(10, 6);
      // A final line shrinks too.
      expect(first(spaced(32, 7, ''), alignment, { compatibilityMode: 15 }).mark.xPt, alignment).toBeCloseTo(370, 6);
      // An automatic gap gives nothing while a quarter of the spaces is enough.
      const mixed = first('A' + spaced(31, 6), alignment, { compatibilityMode: 15 });
      expect(mixed.mark.xPt, alignment).toBeCloseTo(370, 6);
      expect(mixed.pitch('Aあ'), alignment).toBeCloseTo(15, 6);
      expect(mixed.pitch('あい'), alignment).toBeCloseTo(15 - 5 / 6, 6);
      // On a character grid the spaces alone shrink.
      const onGrid = first('A' + spaced(31, 6), alignment, { compatibilityMode: 15 },
        { ...section, docGridType: 'linesAndChars', docGridLinePitch: 24, docGridCharSpace: 0 });
      expect(onGrid.mark.xPt, alignment).toBeCloseTo(370, 6);
      expect(onGrid.pitch('Aあ'), alignment).toBeCloseTo(15, 6);
      // 34 cells, three spaces and the mark: 5 of at most 3.75pt.
      const hung = first(spaced(34, 3), alignment, { compatibilityMode: 15 });
      expect(hung.mark.xPt, alignment).toBeCloseTo(380, 6);
      // Mode 14 hangs both.
      expect(first(spaced(32, 7), alignment, { compatibilityMode: 14 }).mark.xPt, alignment).toBeCloseTo(380, 6);
    }
  });
});

describe('word-justification-punctuation-hang', () => {
  const overflowing = (mark: string) => para([textRun(KANA.slice(0, 36) + mark + 'らりるれろ')], 'left');
  const withAlignment = (body: BodyElement, alignment: string): BodyElement =>
    ({ ...body, alignment }) as BodyElement;

  it('hangs a line-end 。 under both but pushes it under the kashida types and thaiDistribute', () => {
    for (const settings of [{ compatibilityMode: 14 }, { compatibilityMode: 15 }] as DocSettings[]) {
      const [hung] = lines(withAlignment(overflowing('。'), 'both'), settings);
      expect(text(hung!)).toBe(KANA.slice(0, 36) + '。');
      for (const alignment of ['lowKashida', 'thaiDistribute']) {
        const [pushed, next] = lines(withAlignment(overflowing('。'), alignment), settings);
        expect(text(pushed!), alignment).toBe(KANA.slice(0, 35));
        expect(text(next!).startsWith(KANA[35]! + '。'), alignment).toBe(true);
      }
    }
  });

  it('hangs a mark after a number or Latin word as after an ideograph', () => {
    const line = (parts: string[], mode = 14, alignment = 'left') => text(lines(
      { ...withAlignment(para(parts.map((part) => textRun(part)), 'left'), alignment), autoSpaceDE: false, autoSpaceDN: false } as BodyElement,
      { compatibilityMode: mode })[0]!);
    const first = (body: string, mode?: number, alignment?: string) => line([body], mode, alignment);
    const seam = (...parts: string[]) => line(parts);
    const kana = (count: number) => KANA.slice(0, count);
    for (const alignment of ['left', 'both', 'center']) {
      expect(first(kana(34) + '12、丙丁', 14, alignment), alignment).toBe(kana(34) + '12、');
      expect(first(kana(35) + '12、丙丁', 14, alignment), alignment).toBe(kana(35));
    }
    expect(first(kana(28) + 'Overview」丙丁')).toBe(kana(28) + 'Overview」');
    expect(first(kana(31) + '12-34、丙丁')).toBe(kana(31) + '12-34、');
    expect(seam(kana(28) + 'Over', 'view', '、丙丁')).toBe(kana(28) + 'Overview、');
    // One mark hangs: the one before it is part of what has to fit.
    expect(first(kana(33) + '12」、丙丁')).toBe(kana(33) + '12」、');
    expect(first(kana(34) + '12」、丙丁')).toBe(kana(34));
    // Mode 15 hangs none, and neither does an ordinary line-start-forbidden mark.
    expect(first(kana(34) + '12、丙丁', 15)).toBe(kana(34));
    expect(first(kana(34) + '12々丙丁')).toBe(kana(34));
  });

  it('hangs a mark that a no-break character holds to the word before it', () => {
    const first = (parts: DocParagraph['runs'], extra: object = {}) => text(lines(
      { ...para(parts, 'left'), autoSpaceDE: false, autoSpaceDN: false, ...extra } as BodyElement, { compatibilityMode: 14 })[0]!);
    const kana = (count: number) => KANA.slice(0, count);
    // 36 cells of 10 pt; the mark is the 37th. (`text` leaves spaces out.)
    expect(first([textRun(kana(33) + '12\u2011、丙丁')])).toBe(kana(33) + '12\u2011、');
    expect(first([textRun(kana(33) + '12\u00a0、丙丁')])).toBe(kana(33) + '12、');
    expect(first([textRun(kana(33) + '12\u2011'), textRun('、丙丁')])).toBe(kana(33) + '12\u2011、');
    expect(first([textRun(kana(33) + '12\u2011」、丙丁')])).toBe(kana(33));
    // One cell more: the word moves down whole.
    expect(first([textRun(kana(34) + '12\u2011、丙丁')])).toBe(kana(34));
  });

  it('moves the word down with its mark in right-to-left text and cuts a Korean one', () => {
    const first = (extra: object, run: object = {}) => text(lines(
      { ...para([{ ...textRun(KANA.slice(0, 34) + '12、丙丁'), ...run } as DocParagraph['runs'][number]], 'left'), autoSpaceDE: false, autoSpaceDN: false, ...extra } as BodyElement,
      { compatibilityMode: 14 })[0]!);
    expect([...first({ bidi: true })].length).toBe(34);
    // WORD_KOREAN_WORD_BREAKS: one word wider than the line.
    expect(first({}, { langEastAsia: 'ko-KR' })).toBe(KANA.slice(0, 34) + '12');
    expect(first({}, { langEastAsia: 'ja-JP' })).toBe(KANA.slice(0, 34) + '12、');
  });

  it('pushes nonjustified closing marks only in the measured mode-15 kinsoku-on class', () => {
    // Ordinary left, previously unmeasured right, and Strict start exercise
    // distinct admission names without repeating their mode cross-product.
    for (const alignment of ['left', 'right', 'start']) {
      const [first, next] = lines(withAlignment(overflowing('。'), alignment), { compatibilityMode: 15 });
      expect(text(first!), alignment).toBe(KANA.slice(0, 35));
      expect(text(next!).startsWith(KANA[35]! + '。'), alignment).toBe(true);
    }
  });

  it('hangs one mark, not a pair, on every document grid', () => {
    for (const docGridType of ['lines', 'linesAndChars', 'snapToChars']) {
      for (const [mode, alignment] of [[14, 'left'], [14, 'center'], [14, 'both'], [15, 'both']] as const) {
        const line = (mark: string) => text(lines(
          { ...withAlignment(overflowing(mark), alignment), defaultFontSize: 10 } as BodyElement,
          { compatibilityMode: mode }, { docGridType, docGridLinePitch: 20, docGridCharSpace: 0 })[0]!);
        expect(line('。'), `${docGridType} ${mode} ${alignment}`).toBe(KANA.slice(0, 36) + '。');
        for (const pair of ['。）', '」、', '。」）']) {
          expect(line(pair), `${docGridType} ${mode} ${alignment} ${pair}`).toBe(KANA.slice(0, 35));
        }
      }
    }
  });

  it('starts no line with the spaces after a full line (word-line-end-spaces-start-no-line)', () => {
    const grids = [undefined, 'lines', 'linesAndChars', 'snapToChars'];
    for (const docGridType of grids) {
      for (const mode of [14, 15]) {
        const all = (...runs: string[]) => lines(
          { ...para(runs.map((content) => textRun(content)), 'both'), defaultFontSize: 10 } as BodyElement,
          { compatibilityMode: mode }, docGridType ? { docGridType, docGridLinePitch: 20, docGridCharSpace: 0 } : undefined);
        const full = KANA.slice(0, 36);
        const label = `${docGridType} ${mode}`;
        for (const [line, ...runs] of [[full + '。', '。 '], [full + '。', '。  '], [full + '。', '。', '      '], [full, '  '],
          [full, ' \u3000 '], [full, '\u3000 '], [full, ' \u3000'], [full + '。', '。 \u3000 ']]) {
          const [first, ...rest] = runs;
          expect(all(full + first, ...rest).map(text), label).toEqual([line]);
          const [head, next] = all(full + first, ...rest, 'らりる');
          expect([text(head!), text(next!)], label).toEqual([line, 'らりる']);
          expect(all(full + first + rest.join('') + 'らりる').map(text), label).toEqual([line, 'らりる']);
          // A run of their own formatting that ends the paragraph too.
          const spaces = { ...textRun(' \u3000 '), underline: true };
          expect(lines({ ...para([textRun(full), spaces], 'both'), defaultFontSize: 10 } as BodyElement,
            { compatibilityMode: mode }, docGridType ? { docGridType, docGridLinePitch: 20, docGridCharSpace: 0 } : undefined)
            .map(text), label).toEqual([full]);
          // The spaces take no part in the justification.
          const plain = all(line!, 'らりる')[0]!;
          expect(characters(head!).map(({ xPt }) => xPt), label)
            .toEqual(characters(plain).map(({ xPt }) => xPt));
        }
      }
    }
  });

  it('hangs one mark in every alignment on a snapToChars grid in mode 15', () => {
    // Cells of 10 pt: 36 fill the band.
    const grid = (docGridType: string) => ({ docGridType, docGridLinePitch: 20, docGridCharSpace: 0 });
    const line = (mark: string, alignment: string, type: string, mode = 15) => {
      const body = withAlignment(overflowing(mark), alignment) as BodyElement & DocParagraph;
      return text(lines({ ...body, defaultFontSize: 10 } as BodyElement, { compatibilityMode: mode }, grid(type))[0]!);
    };
    for (const alignment of ['left', 'right', 'both', 'thaiDistribute']) {
      expect(line('。', alignment, 'snapToChars'), alignment).toBe(KANA.slice(0, 36) + '。');
      expect(line('」。', alignment, 'snapToChars'), alignment).toBe(KANA.slice(0, 35));
    }
    expect(line('。', 'left', 'linesAndChars')).toBe(KANA.slice(0, 35));
    expect(line('。', 'thaiDistribute', 'snapToChars', 14)).toBe(KANA.slice(0, 35));
    // A header is off the grid (WORD_HEADER_FOOTER_OFF_LINE_GRID): the alignment decides.
    for (const [alignment, count] of [['left', 35], ['right', 35], ['center', 35], ['both', 37]] as const) {
      const header = { ...withAlignment(overflowing('。'), alignment), defaultFontSize: 10 } as BodyElement;
      const model = {
        body: [], section: { ...section, ...grid('snapToChars') }, headers: { default: { body: [header] }, first: null, even: null },
        footers: { default: null, first: null, even: null }, footnotes: [], endnotes: [], fontFamilyClasses: {}, settings: { compatibilityMode: 15 },
      } as unknown as DocxDocumentModel;
      const node = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 })
        .pages[0]!.layers.header[0]!;
      if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
      expect(text(node.lines[0]!), alignment).toHaveLength(count);
    }
    // Without kinsoku, of the paragraph or the document, the alignment decides.
    const off = withAlignment(overflowing('。'), 'thaiDistribute') as BodyElement & DocParagraph;
    for (const [extra, settings] of [[{ kinsoku: false }, {}], [{}, { kinsoku: false }]]) {
      expect(text(lines({ ...off, defaultFontSize: 10, ...extra } as BodyElement, { compatibilityMode: 15, ...settings },
        grid('snapToChars'))[0]!), JSON.stringify([extra, settings])).not.toContain('。');
    }
    // A table cell and a text box hang none.
    for (const alignment of ['left', 'center', 'both']) {
      expect(wordCjkClosingMarkHang(alignment, true, true, false, 'mode15', true, false, true), alignment).toBe('none');
      expect(wordCjkClosingMarkHang(alignment, true, false, false, 'mode15', true, false, true), alignment).toBe('one');
    }
  });

  it('keeps excluded hanging behavior while applying admitted mode15 paragraph-OFF no-hang', () => {
    // Center remains outside the approved OFF source class. Literal LEFT
    // mode15 now keeps the full fitting Kana prefix without hanging the mark;
    // it must not inherit the ON rule's preceding-character push either.
    const excluded = { ...withAlignment(overflowing('。」'), 'center'), kinsoku: false } as BodyElement;
    expect(text(lines(excluded, { compatibilityMode: 14 })[0]!)).toBe(KANA.slice(0, 36) + '。」');
    const admitted = { ...withAlignment(overflowing('。'), 'left'), kinsoku: false } as BodyElement;
    expect(text(lines(admitted, { compatibilityMode: 15 })[0]!)).toBe(KANA.slice(0, 36));
    // Global document OFF is not the new paragraph-OFF capability. BOTH
    // exercises its legacy 'one' dispatch, RIGHT its undefined dispatch.
    for (const alignment of ['both', 'right']) {
      expect(text(lines(withAlignment(overflowing('。」'), alignment), { compatibilityMode: 15, kinsoku: false })[0]!))
        .toBe(KANA.slice(0, 36) + '。」');
    }
    for (const mode of [13, 16]) {
      expect(text(lines(withAlignment(overflowing('。」'), 'center'), { compatibilityMode: mode })[0]!))
        .toBe(KANA.slice(0, 36) + '。」');
    }
  });

  it('pushes at the kashida fit widths: 324 pt (mediumKashida) and 288 pt (highKashida)', () => {
    for (const settings of [{ compatibilityMode: 14 }, { compatibilityMode: 15 }] as DocSettings[]) {
      for (const [alignment, fit] of [['mediumKashida', 32], ['highKashida', 28]] as const) {
        const body = para([textRun(KANA.slice(0, fit) + '。' + 'らりるれろ')], alignment);
        const [pushed, next] = lines(body, settings);
        expect(text(pushed!), alignment).toBe(KANA.slice(0, fit - 1));
        expect(text(next!).startsWith(KANA[fit - 1]! + '。'), alignment).toBe(true);
      }
    }
  });

  it('hangs at most one mark: 。」 past the margin pushes the character before them', () => {
    const [pushed, next] = lines(withAlignment(overflowing('。」'), 'both'), { compatibilityMode: 15 });
    expect(text(pushed!)).toBe(KANA.slice(0, 35));
    expect(text(next!).startsWith(KANA[35]! + '。」')).toBe(true);
  });

  it('judges the character after the mark across a run seam', () => {
    // 。 ends the first run; 」 starts a differently coloured second run.
    for (const alignment of ['both', 'left'] as const) {
      const body = para([textRun(KANA.slice(0, 36) + '。'), textRun('」らり', 'FF0000')], alignment);
      const [pushed, next] = lines(body, { compatibilityMode: 14 });
      expect(text(pushed!), alignment).toBe(KANA.slice(0, 35));
      expect(text(next!).startsWith(KANA[35]! + '。」'), alignment).toBe(true);
    }
  });

  it('hangs no Latin mark where the policy hangs none', () => {
    // A word that fills the line is cut before its mark.
    for (const mark of ['.', '\u201d']) {
      const [first] = lines(para([textRun('a'.repeat(36) + `${mark} more`)], 'lowKashida'), { compatibilityMode: 15 });
      expect(text(first!), mark).toBe('a'.repeat(36));
    }
  });

  // The policy is admitted only for the measured class: ordinary left-to-right
  // paragraphs of the main body and of its horizontal table cells. Every
  // other paragraph keeps the previous (v0.89) overflowPunct behaviour, under
  // which 。 hangs even when 」 follows it.
  const PAIR = KANA.slice(0, 10) + '。」らりる';
  const kanaCount = (line: LineLayout): number => line.placements
    .filter((p): p is TextPlacement => p.kind === 'text')
    .reduce((sum, placement) => sum + [...placement.text].filter((c) => KANA.includes(c)).length, 0);

  /** Every retained paragraph whose text starts with あ, anywhere in a value. */
  function paragraphsWithKana(value: unknown, found: ParagraphLayout[] = [], seen = new Set<object>()): ParagraphLayout[] {
    if (value === null || typeof value !== 'object' || seen.has(value)) return found;
    seen.add(value);
    const candidate = value as Partial<ParagraphLayout>;
    if (candidate.kind === 'paragraph' && Array.isArray(candidate.lines)
      && candidate.lines[0] && text(candidate.lines[0]).startsWith('あ')) {
      found.push(candidate as ParagraphLayout);
    }
    for (const child of Object.values(value)) paragraphsWithKana(child, found, seen);
    return found;
  }

  /** Kana on the first line of the one あ paragraph laid out for `body`. */
  function firstLineKana(body: readonly BodyElement[], sectionProps: SectionProps = section, compatibilityMode = 15): number {
    const layout = layoutBodyModel(body, sectionProps, makeCtx(), {}, { compatibilityMode });
    const found = paragraphsWithKana(layout.pages[0]);
    expect(found).toHaveLength(1);
    return kanaCount(found[0]!.lines[0]!);
  }

  const cellOf = (content: CellElement[], textDirection?: string): DocTableCell => ({
    content, colSpan: 1, vMerge: null,
    borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
    background: null, vAlign: 'top', widthPt: 100,
    ...(textDirection ? { textDirection } : {}),
  } as DocTableCell);
  const tableOf = (cells: DocTableCell[], exactHeightPt: number | null = 100): BodyElement => ({
    type: 'table',
    colWidths: cells.map(() => 100),
    rows: [{ cells, rowHeight: exactHeightPt, rowHeightRule: exactHeightPt === null ? 'auto' : 'exact', isHeader: false } as DocTableRow],
    borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
    cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
  } as unknown as BodyElement);
  const cellPara = (runs: DocParagraph['runs'], alignment: DocParagraph['alignment'] = 'both'): CellElement =>
    para(runs, alignment) as unknown as CellElement;

  it('admits horizontal table cells of the main body (control)', () => {
    for (const textDirection of [undefined, 'lrTb']) {
      expect(firstLineKana([tableOf([cellOf([cellPara([textRun(PAIR)])], textDirection)], null)]), String(textDirection)).toBe(9);
    }
  });

  it('reads the character after the mark only when the one-mark limit needs it', () => {
    const unread = () => { throw new Error('the following character was read'); };
    const kinsoku = { enabled: true, lineStartForbidden: new Set([0x300D]) };
    expect(wordCjkClosingMarkHangRefused(undefined, '。', unread, kinsoku, false)).toBe(false);
    expect(wordCjkClosingMarkHangRefused('none', '。', unread, kinsoku, false)).toBe(true);
    expect(wordCjkClosingMarkHangRefused('one', '.', unread, kinsoku, false)).toBe(false);
    expect(wordCjkClosingMarkHangRefused('one', '。', unread, { ...kinsoku, enabled: false }, false)).toBe(false);
    expect(wordCjkClosingMarkHangRefused('one', '。', () => '」', kinsoku, false)).toBe(true);
  });

  it('judges a supplementary-plane character after the mark as one scalar', () => {
    // 𠀋 (U+2000B) may start a line: the 。 before it still hangs.
    const body = para([textRun(KANA.slice(0, 36) + '。'), textRun('𠀋らり', 'FF0000')], 'both');
    expect(text(lines(body, { compatibilityMode: 15 })[0]!)).toBe(KANA.slice(0, 36) + '。');
  });

  it('never hangs a mark in a table cell of the main body (blk-0898-cjk-kincell)', () => {
    // A single 。 one slot past the cell edge: the body hangs it under both,
    // distribute and left; Word's cells push the character before it.
    const single = KANA.slice(0, 10) + '。らりる';
    for (const alignment of ['both', 'distribute', 'left', 'lowKashida'] as const) {
      expect(firstLineKana([tableOf([cellOf([cellPara([textRun(single)], alignment)])], null)]), alignment).toBe(9);
    }
    // New pre-15 centered-cell admission and Strict end in mode15.
    for (const [alignment, mode] of [['center', 14], ['end', 15]] as const) {
      expect(firstLineKana([tableOf([cellOf([cellPara([textRun(single)], alignment)])], null)], section, mode), `${alignment}/${mode}`).toBe(9);
    }
  });

  function storyFirstLineKana(where: 'header' | 'footer' | 'footnote' | 'endnote'): number {
    const content = [para([textRun(KANA.slice(0, 36) + '。らりる')], 'both')];
    const host = para([textRun('x')], 'left') as unknown as DocParagraph;
    if (where === 'footnote' || where === 'endnote') {
      host.runs.push({ ...host.runs[0]!, text: '1', noteRef: { kind: where, id: 'n1' } } as never);
    }
    const story = (kind: string) => where === kind ? { body: content } : null;
    const model = {
      section, body: [host as unknown as BodyElement],
      headers: { default: story('header'), first: null, even: null },
      footers: { default: story('footer'), first: null, even: null },
      footnotes: where === 'footnote' ? [{ id: 'n1', content }] : [],
      endnotes: where === 'endnote' ? [{ id: 'n1', content }] : [],
      fontFamilyClasses: {}, settings: { compatibilityMode: 15 },
    } as unknown as DocxDocumentModel;
    const layout = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 });
    const found = layout.pages.flatMap((page) => paragraphsWithKana(page));
    expect(found.length, where).toBeGreaterThan(0);
    return kanaCount(found[0]!.lines[0]!);
  }

  it('admits header and footnote paragraphs, which Word lays out as the body', () => {
    expect(storyFirstLineKana('header')).toBe(36);
    expect(storyFirstLineKana('footnote')).toBe(36);
    // Control: the same 。」 pair is pushed in both.
    const pairStory = (where: 'header' | 'footnote'): number => {
      const content = [para([textRun(KANA.slice(0, 36) + '。」らりる')], 'both')];
      const host = para([textRun('x')], 'left') as unknown as DocParagraph;
      if (where === 'footnote') host.runs.push({ ...host.runs[0]!, text: '1', noteRef: { kind: 'footnote', id: 'n1' } } as never);
      const model = {
        section, body: [host as unknown as BodyElement],
        headers: { default: where === 'header' ? { body: content } : null, first: null, even: null },
        footers: { default: null, first: null, even: null },
        footnotes: where === 'footnote' ? [{ id: 'n1', content }] : [], endnotes: [],
        fontFamilyClasses: {}, settings: { compatibilityMode: 15 },
      } as unknown as DocxDocumentModel;
      const layout = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 });
      return kanaCount(layout.pages.flatMap((page) => paragraphsWithKana(page))[0]!.lines[0]!);
    };
    expect(pairStory('header')).toBe(35);
    expect(pairStory('footnote')).toBe(35);
  });

  it('keeps the previous hang in footers and endnotes (unmeasured)', () => {
    for (const where of ['footer', 'endnote'] as const) {
      const content = [para([textRun(KANA.slice(0, 36) + '。」らりる')], 'both')];
      const host = para([textRun('x')], 'left') as unknown as DocParagraph;
      if (where === 'endnote') host.runs.push({ ...host.runs[0]!, text: '1', noteRef: { kind: 'endnote', id: 'n1' } } as never);
      const model = {
        section, body: [host as unknown as BodyElement],
        headers: { default: null, first: null, even: null },
        footers: { default: where === 'footer' ? { body: content } : null, first: null, even: null },
        footnotes: [], endnotes: where === 'endnote' ? [{ id: 'n1', content }] : [],
        fontFamilyClasses: {}, settings: { compatibilityMode: 15 },
      } as unknown as DocxDocumentModel;
      const layout = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 });
      const found = layout.pages.flatMap((page) => paragraphsWithKana(page));
      expect(found.length, where).toBeGreaterThan(0);
      expect(kanaCount(found[0]!.lines[0]!), where).toBe(36);
    }
  });

  it('limits pre-15 centered and right-aligned paragraphs to one hanging mark', () => {
    // Each positively admitted legacy mode, plus Strict end's alias, must
    // enter the one-mark policy rather than the old unlimited hanging path.
    for (const [alignment, mode] of [['center', undefined], ['center', 11], ['center', 12], ['center', 14], ['end', 14]] as const) {
      const [first, next] = lines(withAlignment(overflowing('。」'), alignment), { compatibilityMode: mode });
      expect(text(first!), `${alignment}/${mode}`).toBe(KANA.slice(0, 35));
      expect(text(next!).startsWith(KANA[35]! + '。」'), `${alignment}/${mode}`).toBe(true);
    }
  });

  it('keeps the previous hang in frame paragraphs', () => {
    const framed = {
      ...(para([textRun(PAIR)], 'both') as object),
      framePr: {
        dropCap: 'none', lines: 1, wrap: 'around', hAnchor: 'margin', vAnchor: 'margin',
        hRule: 'auto', hSpace: 0, vSpace: 0, w: 100, x: 0, y: 0,
      },
    } as unknown as BodyElement;
    expect(firstLineKana([framed, para([textRun('x')], 'left')])).toBe(10);
  });

  it('keeps the previous hang in rotated and other authored-vertical table cells', () => {
    for (const direction of ['tbRl', 'btLr', 'tbRlV', 'tbLrV', 'lrTbV']) {
      expect(firstLineKana([tableOf([cellOf([cellPara([textRun(PAIR)])], direction)])]), direction).toBe(10);
    }
  });

  it('keeps the previous hang in a table nested in an authored-vertical cell', () => {
    // A nested table keeps the outer cell unrotated, but its direction is
    // still authored vertical.
    const nested = tableOf([cellOf([cellPara([textRun(PAIR)])])], null) as unknown as CellElement;
    expect(firstLineKana([tableOf([cellOf([nested], 'tbRl')], null)])).toBe(10);
    // Control: the same nesting in a horizontal outer cell is admitted.
    expect(firstLineKana([tableOf([cellOf([nested])], null)])).toBe(9);
  });

  it('restates the admission when a page-dependent cell paragraph is re-acquired', () => {
    const page = {
      type: 'field', fieldType: 'page', instruction: 'PAGE', fallbackText: '1',
      bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'NotInMetrics', background: null, vertAlign: null,
    } as unknown as DocParagraph['runs'][number];
    const content = [cellPara([textRun(PAIR), page])];
    // The admission is read from the source cells, not from a flag the
    // pagination caller passes: an unrotated vertical cell (tbLrV) carries none.
    for (const direction of ['tbRl', 'tbLrV']) {
      expect(firstLineKana([tableOf([cellOf(content, direction)])]), direction).toBe(10);
    }
    expect(firstLineKana([tableOf([cellOf(content)], null)])).toBe(9);
  });

  it('keeps the previous hang in an upright table of a vertical section', () => {
    const vertical = { ...section, textDirection: 'tbRl' } as SectionProps;
    expect(firstLineKana([tableOf([cellOf([cellPara([textRun(PAIR)])])], null)], vertical)).toBe(10);
  });

  function textBoxLines(
    hostPolicy: ParagraphLayoutContext['cjkClosingMarkHang'],
    childAlignment: string,
    childText: string,
    options: { bidi?: boolean; textVert?: string; hostOverflowPunct?: boolean; wordTables?: boolean } = {},
  ): LineLayout[] {
    const ctx = makeCtx();
    const model = {
      section, body: [], headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null }, fontFamilyClasses: {},
    } as unknown as DocxDocumentModel;
    const services = createLayoutServices(model, { measureContext: ctx });
    const context: ParagraphLayoutContext = {
      lineGrid: { active: false, pitchPt: null },
      characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
      rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
      physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0,
      lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0,
      baseRtl: false, isJustified: false, stretchLastLine: false,
      tabStops: [], hasRuby: false, hasEastAsianText: true,
      kinsoku: options.wordTables ? resolveWordKinsokuRules({ eastAsiaLanguage: 'ja-JP' }) : DEFAULT_KINSOKU_RULES,
      defaultTabPt: 36,
      overflowPunct: options.hostOverflowPunct ?? true,
      ...(hostPolicy ? { cjkClosingMarkHang: hostPolicy } : {}),
      // WORD_KINSOKU_TABLES: the host's fallback to the established rules.
      ...(options.wordTables
        ? { established: { kinsoku: DEFAULT_KINSOKU_RULES, ...(hostPolicy ? { cjkClosingMarkHang: hostPolicy } : {}) } }
        : {}),
    };
    const shape = {
      type: 'shape', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      textBlocks: [{
        text: childText, fontSizePt: 20, alignment: childAlignment,
        ...(options.bidi ? { bidi: true } : {}),
        runs: [{ text: childText, fontSizePt: 20, fontFamily: 'NotInMetrics' }],
      }],
      textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textVert: options.textVert ?? null,
    } as unknown as ShapeRun;
    const source = { story: 'textbox' as const, storyInstance: 'hang', path: [] as number[] };
    // 100 pt along the line (both axes, so vertical boxes match): 10 characters.
    const layout = acquireShapeTextBoxLayout(shape, { xPt: 0, yPt: 0, widthPt: 100, heightPt: 100 }, {
      id: 'hang-box', source, flowDomainId: 'hang', context,
      measurer: { context: ctx, fontFamilyClasses: {} },
      environment: {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: true, layoutServices: services,
        verticalGlyphMeasurement: verticalGlyphMeasurementServiceOf(services),
      },
      input: textBoxAcquisitionInput(shape, source),
    });
    const block = layout?.story.blocks[0];
    if (block?.kind !== 'paragraph') throw new Error('expected a text-box paragraph');
    return [...block.lines];
  }

  it('never gives a compatibility text-box paragraph the host\'s policy', () => {
    for (const hostPolicy of ['none', 'one'] as const) {
      for (const textVert of [undefined, 'vert', 'eaVert']) {
        expect(kanaCount(textBoxLines(hostPolicy, 'both', PAIR, { textVert })[0]!), `${hostPolicy} ${textVert}`).toBe(10);
        expect(kanaCount(textBoxLines(hostPolicy, 'lowKashida', PAIR, { textVert })[0]!), `${hostPolicy} ${textVert}`).toBe(10);
      }
      expect(kanaCount(textBoxLines(hostPolicy, 'both', PAIR, { bidi: true })[0]!)).toBe(10);
    }
  });

  it('derives a text-box paragraph\'s established rules as its own, not the host\'s', () => {
    // The ja tables overflow this paragraph, which then takes the established
    // rules: without the host's 'none' policy, exactly as the established
    // rules lay it out alone.
    const child = 'あ'.repeat(10) + '。' + 'x'.repeat(15);
    const texts = (lines: LineLayout[]) => lines.map(text);
    expect(texts(textBoxLines('none', 'left', child, { wordTables: true }))).toEqual(texts(textBoxLines('none', 'left', child)));
    expect(textBoxLines('none', 'left', child)).toHaveLength(3);
  });

  it('keeps a compatibility text box on the host\'s overflowPunct', () => {
    // overflowPunct off in the host: the Latin period does not hang.
    const [first] = textBoxLines(undefined, 'left', 'a'.repeat(10) + '. more', { hostOverflowPunct: false });
    expect(text(first!)).not.toContain('.');
    // Control: overflowPunct on hangs it.
    const [hung] = textBoxLines(undefined, 'left', 'a'.repeat(10) + '. more');
    expect(text(hung!)).toBe('a'.repeat(10) + '.');
  });

  /** The first line of a paragraph in a 100 pt text box of a complete story. */
  function boxedLine(textVert: string | null, content: string): LineLayout {
    const shape = {
      type: 'shape', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      textBlocks: [], textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textVert, widthPt: 100, heightPt: 100,
      textBoxContent: [para([textRun(content)], 'both')],
    };
    const normalized = normalizeInternalDocumentModel({
      section, body: [para([shape as unknown as DocParagraph['runs'][number]], 'both')],
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null }, fontFamilyClasses: {},
    } as unknown as DocxDocumentModel);
    const layout = layoutDocument(normalized.document,
      createLayoutServices(normalized.document, { measureContext: makeCtx() }), { currentDateMs: 0 });
    const host = layout.pages[0]!.layers.body.find((node) => node.kind === 'paragraph');
    if (host?.kind !== 'paragraph') throw new Error('expected the host paragraph');
    const block = host.textBoxes[0]?.story.blocks[0];
    if (block?.kind !== 'paragraph') throw new Error('expected a text-box paragraph');
    return block.lines[0]!;
  }

  it('narrows the line for a mark a cell or text box edge would clip', () => {
    // Eight kana, three spaces and the mark are 5 pt wider than the 100 pt band.
    const spaced = 'あ い う えおかきく。らりる';
    const marks = (line: LineLayout) => characters(line).at(-1)!;
    // The unmeasured classes that still hang one: an authored-vertical cell ...
    const cell = tableOf([cellOf([cellPara([textRun(spaced)])], 'tbLrV')]);
    const [found] = paragraphsWithKana(
      layoutBodyModel([cell], section, makeCtx(), {}, { compatibilityMode: 15 }).pages[0]);
    expect(marks(found!.lines[0]!).character).toBe('。');
    expect(marks(found!.lines[0]!).xPt).toBeCloseTo(found!.flowBounds.xPt + 90, 6);
    // ... a turned text box ...
    const turned = characters(boxedLine('vert', spaced));
    expect(turned.at(-1)!.character).toBe('。');
    expect(turned.at(-1)!.xPt - turned[0]!.xPt).toBeCloseTo(90, 6);
    // ... and a compatibility text box.
    const [boxed] = textBoxLines(undefined, 'both', spaced);
    expect(marks(boxed!).character).toBe('。');
    expect(marks(boxed!).xPt).toBeCloseTo(90, 6);
  });

  it('hangs no mark in an unturned text box and keeps the previous hang in turned ones', () => {
    const boxedKana = (textVert: string | null): number => kanaCount(boxedLine(textVert, PAIR));
    expect(boxedKana(null)).toBe(9);
    for (const textVert of ['vert', 'vert270', 'eaVert']) expect(boxedKana(textVert), textVert).toBe(10);
  });
});
