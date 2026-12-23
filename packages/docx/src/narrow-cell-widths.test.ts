import { describe, it, expect } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { BodyElement, DocSettings, SectionProps } from './types.js';

/** Stub advances in em: the space 0.25, East Asian text 1, everything else 0.5. */
function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      const em = (c: string): number => (c === ' ' ? 0.25 : c >= '\u3000' ? 1 : 0.5);
      return {
        width: [...s].reduce((sum, c) => sum + em(c) * p, 0),
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

const section: SectionProps = {
  pageWidth: 400, pageHeight: 20000,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

const TEXTS = ['word words', 'Total amount', 'a well-known  word ', '\u6570\u91cf amount\u3001total'];
/** 3 to 40.5 pt: letters of 5 pt, words of up to 25 to 50 pt. */
const WIDTHS = Array.from({ length: 76 }, (_, index) => 3 + index / 2);
const NO_BORDERS = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };

const cell = (text: string, widthPt: number, alignment: string) => ({
  content: [{
    type: 'paragraph', alignment, indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
    runs: [{
      type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null,
    }],
  }],
  colSpan: 1, vMerge: null, borders: NO_BORDERS, background: null, vAlign: 'top', widthPt,
});

const table = (widthPt: number, alignment: string): BodyElement => ({
  type: 'table', colWidths: TEXTS.map(() => widthPt),
  rows: [{ cells: TEXTS.map((text) => cell(text, widthPt, alignment)), rowHeight: null, rowHeightRule: 'auto', isHeader: false }],
  borders: NO_BORDERS, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
  jc: 'left', layout: 'fixed',
} as unknown as BodyElement);

/** The advance of every placed text below `value`. */
function advances(value: unknown, found: number[] = [], seen = new Set<unknown>()): number[] {
  if (value === null || typeof value !== 'object' || seen.has(value)) return found;
  seen.add(value);
  const placement = value as { kind?: unknown; advancePt?: unknown };
  if (placement.kind === 'text' && 'advancePt' in placement) found.push(placement.advancePt as number);
  for (const child of Object.values(value)) advances(child, found, seen);
  return found;
}

// A word that is cut keeps no width of the space that ends it: on a line that
// takes room from its spaces the width became NaN, and the layout stopped.
describe('words wider than their table cell', () => {
  it.each([undefined, 11, 12, 14, 15])('have finite widths in compatibility mode %s', (compatibilityMode) => {
    for (const alignment of ['left', 'both']) {
      const settings = {
        __eastAsianDefaultFont: true, characterSpacingControl: 'compressPunctuation',
        ...(compatibilityMode === undefined ? {} : { compatibilityMode }),
      } as DocSettings;
      const found = advances(layoutBodyModel(WIDTHS.map((width) => table(width, alignment)), section, makeCtx(), {}, settings).pages);
      expect(found.length).toBeGreaterThan(WIDTHS.length * TEXTS.length);
      expect(found.every(Number.isFinite), alignment).toBe(true);
    }
  });
});
