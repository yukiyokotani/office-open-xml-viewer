import { describe, it, expect } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { buildDocxCompatProfile } from './layout/compat-profile.js';
import { wordLatinLineEndMarkStaysInside, wordOverflowPunctuation } from './layout/line-compatibility.js';
import type { LineLayout, ParagraphLayout, TextPlacement } from './layout/types.js';
import type {
  BodyElement, CellElement, DocParagraph, DocSettings, DocTableCell, DocTableRow, DocxTextRun, SectionProps,
} from './types';

// word-latin-line-end-marks-mode15 (#2545): one-parameter Word for Windows
// controls in compatibility modes unset, 11, 12, 14, 15 and 16.

/** Stub advances in em: the space 0.25, everything else 0.5. */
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
        width: [...s].reduce((sum, character) => sum + (character === ' ' ? 0.25 : 0.5) * p, 0),
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

// A 360 pt band; a glyph of the 20 pt runs advances 10 pt and a space 5 pt.
const section: SectionProps = {
  pageWidth: 400, pageHeight: 400,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

function para(text: string, alignment: DocParagraph['alignment'], extra: Partial<DocParagraph> = {}): BodyElement {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  const p: DocParagraph = {
    alignment, indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [{ type: 'text', ...run } as DocParagraph['runs'][number]],
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', ...extra,
  };
  return { type: 'paragraph', ...p } as BodyElement;
}

const lineText = (line: LineLayout): string => line.placements
  .filter((p): p is TextPlacement => p.kind === 'text')
  .sort((a, b) => a.origin.xPt - b.origin.xPt)
  .map((p) => p.text).join('').trim();

function paragraphs(value: unknown, found: ParagraphLayout[] = [], seen = new Set<unknown>()): ParagraphLayout[] {
  if (value === null || typeof value !== 'object' || seen.has(value)) return found;
  seen.add(value);
  const candidate = value as Partial<ParagraphLayout>;
  if (candidate.kind === 'paragraph' && Array.isArray(candidate.lines)) found.push(candidate as ParagraphLayout);
  for (const child of Object.values(value)) paragraphs(child, found, seen);
  return found;
}

/** First line of the one paragraph laid out for `body`. */
function firstLine(body: BodyElement, settings?: DocSettings): string {
  const found = paragraphs(layoutBodyModel([body], section, makeCtx(), {}, settings).pages[0]);
  expect(found).toHaveLength(1);
  return lineText(found[0]!.lines[0]!);
}

// Three 95 pt words reach 285 pt; HHHHHHH ends at 355 pt and its mark at
// 365 pt, 5 pt past the 360 pt limit.
const LEAD = 'aaaaaaaaa '.repeat(3);
const body = (mark: string, alignment: DocParagraph['alignment'], extra?: Partial<DocParagraph>) =>
  para(`${LEAD}HHHHHHH${mark} tttt tttt`, alignment, extra);
const KEPT = (mark: string) => `${LEAD}HHHHHHH${mark}`.trim();
const PUSHED = LEAD.trim();

const cellOf = (content: CellElement[]): DocTableCell => ({
  content, colSpan: 1, vMerge: null,
  borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
  background: null, vAlign: 'top', widthPt: 360,
} as DocTableCell);
/** Settings of a document whose default East Asian font is one. */
const mode = (compatibilityMode?: number, extra: object = { __eastAsianDefaultFont: true }) =>
  ({ ...(compatibilityMode === undefined ? {} : { compatibilityMode }), ...extra }) as DocSettings;
const inCell = (paragraph: BodyElement): BodyElement => ({
  type: 'table',
  colWidths: [360],
  rows: [{ cells: [cellOf([paragraph as unknown as CellElement])], rowHeight: null, rowHeightRule: 'auto', isHeader: false } as DocTableRow],
  borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
  cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
  jc: 'left', layout: 'fixed',
} as unknown as BodyElement);

describe('word-latin-line-end-marks-mode15', () => {
  it('keeps a Latin . or , inside the limit in compatibility mode 15 and 16', () => {
    for (const compatibilityMode of [15, 16]) {
      for (const mark of ['.', ',']) {
        for (const alignment of ['left', 'start', 'center', 'right', 'end'] as const) {
          expect(firstLine(body(mark, alignment), { compatibilityMode }), `${compatibilityMode} ${mark} ${alignment}`)
            .toBe(PUSHED);
        }
      }
    }
  });

  it('keeps a mark after a digit inside as one after a letter', () => {
    const number = para(`${LEAD}HHHHHH9, tttt tttt`, 'left');
    for (const compatibilityMode of [15, 16]) {
      expect(firstLine(number, { compatibilityMode }), String(compatibilityMode)).toBe(PUSHED);
    }
    expect(firstLine(number, mode(14))).toBe(`${LEAD}HHHHHH9,`);
  });

  it('lets the mark extend past the limit below mode 15', () => {
    for (const compatibilityMode of [undefined, 11, 12, 14]) {
      for (const alignment of ['left', 'center', 'right'] as const) {
        expect(firstLine(body('.', alignment), mode(compatibilityMode)), `${compatibilityMode} ${alignment}`).toBe(KEPT('.'));
      }
    }
    expect(firstLine(body('.', 'left', { overflowPunct: false }), mode(14))).toBe(PUSHED);
  });

  // word-latin-line-end-room
  it('lets the mark of a word that changes its font slot extend like any other', () => {
    // U+00E9, U+2019 and U+0436 take the high-ANSI slot, so the word is
    // several pieces that no line parts.
    for (const word of ['HHHéHHH', 'éHHHHHH', 'HHHHHHé', 'HH’HHHH', 'HHHжHHH']) {
      const kept = (mark: string, settings: DocSettings, alignment: DocParagraph['alignment'] = 'left') =>
        firstLine(para(`${LEAD}${word}${mark} tttt tttt`, alignment), settings) === `${LEAD}${word}${mark}`;
      for (const mark of ['.', ',']) {
        for (const compatibilityMode of [undefined, 11, 12, 14]) {
          expect(kept(mark, mode(compatibilityMode)), `${compatibilityMode} ${word}${mark}`).toBe(true);
          expect(kept(mark, mode(compatibilityMode, {})), `${compatibilityMode} ${word}${mark} Latin font`).toBe(false);
        }
        expect(kept(mark, mode(15)), `15 ${word}${mark}`).toBe(false);
        expect(kept(mark, mode(15), 'both'), `15 both ${word}${mark}`).toBe(true);
      }
      expect(kept(')', mode(14)), `${word})`).toBe(false);
    }
  });

  it('hangs the mark of a word that the spaces of a justified mode 15 line take', () => {
    // Eight spaces of 5 pt give 10 pt; the mark is 10 pt wide.
    const lead = 'HHH '.repeat(8);
    const kept = (word: string, overflow: number, after = ' tttt tttt', font?: object) => {
      const natural = 8 * 35 + [...word].length * 10;
      return firstLine(para(`${lead}${word}${after}`, 'both', { indentRight: 360 - natural + overflow }), mode(15, font)).endsWith(` ${word}`);
    };
    for (const word of ['HHHHHH.', 'HHHHHH,', 'HHéHHH.']) {
      for (const after of [' tttt tttt', '']) {
        for (const overflow of [8, 12, 18]) expect(kept(word, overflow, after), `${word} ${overflow} ${after}`).toBe(true);
        expect(kept(word, 21, after), `${word} ${after}`).toBe(false);
      }
    }
    expect(kept('HHHHHH', 8)).toBe(true);
    for (const word of ['HHHHHH', 'HHHHHH)']) expect(kept(word, 11), word).toBe(false);
    // word-latin-line-end-room: only with an East Asian default font.
    expect(kept('HHHHHH.', 8, '', {})).toBe(true);
    expect(kept('HHHHHH.', 12, '', {})).toBe(false);
  });

  it('hangs no Latin mark below mode 15 without an East Asian default font', () => {
    const start = (text: string, settings: DocSettings | undefined) =>
      firstLine(para(`${LEAD}${text} tttt tttt`, 'left'), settings);
    for (const settings of [undefined, mode(11, {}), mode(12, {}), mode(14, {})]) {
      for (const alignment of ['left', 'center', 'right', 'both'] as const) {
        expect(firstLine(body('.', alignment), settings), `${settings?.compatibilityMode} ${alignment}`).toBe(PUSHED);
      }
      expect(start('(HHHHH),', settings)).toBe(PUSHED);
      expect(start('\u65e5\u65e5\u65e5\u65e5\u65e5\u65e5\u65e5.', settings).endsWith('.')).toBe(true);
    }
    expect(start('(HHHHH),', mode(14))).toBe(`${LEAD}(HHHHH),`);
    expect(firstLine(body('.', 'left'), mode(14, { __wpJustification: true }))).toBe(KEPT('.'));
    // The producer setting of a model that is no Word document.
    expect(firstLine(body('.', 'left'), mode(undefined, { __plainTableRowPagination: true }))).toBe(KEPT('.'));
  });

  it('leaves justified paragraphs with the mark extension in mode 15', () => {
    for (const alignment of ['both', 'distribute'] as const) {
      expect(firstLine(body('.', alignment), { compatibilityMode: 15 }).startsWith(KEPT('.')), alignment).toBe(true);
    }
  });

  it('keeps the mark inside a table cell', () => {
    // Left alignment in modes 14 and 15; the others by
    // word-justification-punctuation-hang.
    for (const compatibilityMode of [12, 14, 15]) for (const alignment of ['left', 'center'] as const) {
      expect(firstLine(inCell(body('.', alignment)), { compatibilityMode }), `${compatibilityMode} ${alignment}`).toBe(PUSHED);
    }
  });

  it('still fits a mark that ends at the limit', () => {
    // HHHHHH. ends at 355 pt, the limit of a 5 pt right indent.
    expect(firstLine(para(`${LEAD}HHHHHH. tttt`, 'left', { indentRight: 5 }), { compatibilityMode: 15 }))
      .toBe(`${LEAD}HHHHHH.`);
  });

  it('resolves the policy only inside the measured class', () => {
    const profile = (compatibilityMode?: number) => buildDocxCompatProfile(mode(compatibilityMode)).latinLineEndMarksInside;
    expect([15, 16].map(profile)).toEqual(['paragraphs', 'paragraphs']);
    expect(profile(14)).toBe('cells');
    expect([undefined, 11, 12, 13, 17].map(profile)).toEqual(['none', 'none', 'none', 'none', 'none']);
    expect(wordOverflowPunctuation(false, 'left', true, false, 'paragraphs')).toBe(false);
    expect(wordOverflowPunctuation(true, 'left', false, false, 'paragraphs')).toBe(true);
    expect(wordOverflowPunctuation(true, 'both', true, true, 'paragraphs')).toBe(true);
    expect(wordOverflowPunctuation(true, 'left', true, false, 'cells')).toBe(true);
    expect(wordOverflowPunctuation(true, 'both', false, false, 'everywhere')).toBe('east-asian-text-only');
    expect(wordOverflowPunctuation(false, 'both', false, false, 'everywhere')).toBe(false);
    expect(wordOverflowPunctuation(true, 'left', true, true, 'cells')).toBe('latin-marks-inside');
    expect(wordOverflowPunctuation(true, 'left', true, false, 'paragraphs')).toBe('latin-marks-inside');
    expect(wordLatinLineEndMarkStaysInside('latin-marks-inside', '.', 'H')).toBe(true);
    expect(wordLatinLineEndMarkStaysInside('latin-marks-inside', '.', '\u00e9')).toBe(true);
    expect(wordLatinLineEndMarkStaysInside('latin-marks-inside', ',', '4')).toBe(true);
    // Another mark, other text before it, or the plain setting keep the extension.
    expect(wordLatinLineEndMarkStaysInside('latin-marks-inside', ')', 'H')).toBe(false);
    for (const previous of ['\u05d6', '\u65e5', '\u0669', '\u2163', ')', undefined]) {
      expect(wordLatinLineEndMarkStaysInside('latin-marks-inside', '.', previous), String(previous)).toBe(false);
    }
    expect(wordLatinLineEndMarkStaysInside(true, '.', 'H')).toBe(false);
  });

  it('decides by the text the mark ends, across runs', () => {
    const settings = { compatibilityMode: 15 };
    // After other text word-justification-punctuation-hang decides: no hang
    // in mode 15, one mark below it.
    for (const [word, kept] of [
      ['\u05d0\u05d1\u05d2\u05d3\u05d4\u05d5\u05d6', ''], ['HHHHHH9', ''],
      ['\u65e5'.repeat(7), '\u65e5'.repeat(6)], ['\u7b2c123456', '\u7b2c'],
    ] as const) {
      const line = para(`${LEAD}${word}. tttt tttt`, 'left');
      expect(firstLine(line, settings), word).toBe(`${LEAD}${kept}`.trim());
      expect(firstLine(line, mode(14)).endsWith('.'), word).toBe(true);
    }
    // Measured: a Latin word and its mark in a run that also holds East Asian
    // text leave together, as in a run without it.
    expect(firstLine(para(`${LEAD}HHHHHHH. tttt \u65e5\u672c\u8a9e`, 'left'), settings)).toBe(PUSHED);
    // A right-to-left run in a left-to-right paragraph.
    const rtl = body('.', 'left') as unknown as DocParagraph;
    const rtlRun = { ...rtl.runs[0]!, rtl: true } as DocParagraph['runs'][number];
    expect(firstLine({ ...rtl, runs: [rtlRun] } as unknown as BodyElement, settings)).toBe(PUSHED);
    // A mark in its own run after a Latin word leaves with the word.
    const split = para(`${LEAD}HHHHHHH`, 'left') as unknown as DocParagraph;
    const mark = { ...split.runs[0]!, text: '. tttt tttt', bold: true } as DocParagraph['runs'][number];
    expect(firstLine({ ...split, runs: [split.runs[0]!, mark] } as unknown as BodyElement, settings)).toBe(PUSHED);
  });
});
