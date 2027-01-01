import { describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { BodyElement, DocxDocumentModel } from './types';

const ctx = {
  font: '10px serif',
  measureText: (text: string) => ({ width: [...text].length * 10, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }) as TextMetrics,
};
(globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class { getContext() { return ctx; } };

const none = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
const paragraph = (text: string, extra: object = {}) => ({ type: 'paragraph', alignment: 'left', indentLeft: 0,
  indentRight: 0, indentFirst: 0, spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs: text === '' ? [] : [{ type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null, vertAlign: null, hyperlink: null }],
  defaultFontSize: 10, defaultFontFamily: 'NotInMetrics', ...extra });

/** Lines on the first page of a three-line cell paragraph with room for two. */
function linesOnFirstPage(compatibilityMode: number | null, isHeader = false): number {
  const cell = { content: [paragraph('aaaaaa bbbbbb cccccc')], colSpan: 1, vMerge: null, borders: none, background: null, vAlign: 'top', widthPt: 80 };
  const table = { type: 'table', colWidths: [80], borders: none, jc: 'left', layout: 'fixed',
    cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    rows: [{ cells: [cell], rowHeight: null, rowHeightRule: 'auto', isHeader }] };
  const model = {
    section: { pageWidth: 200, pageHeight: 200, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
    body: [paragraph('', { lineSpacing: { rule: 'exact', value: 135 } }), table, paragraph('')] as unknown as BodyElement[],
    headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
    fontFamilyClasses: {}, settings: compatibilityMode === null ? {} : { compatibilityMode },
  } as unknown as DocxDocumentModel;
  const { pages } = layoutDocument(model, createLayoutServices(model), { currentDateMs: 0 });
  const text = JSON.stringify(pages[0]!.layers.body);
  return ['aaaaaa', 'bbbbbb', 'cccccc'].filter((word) => text.includes(word)).length;
}

// WORD_CELL_WIDOW_CONTROL
describe('widow control in a table cell', () => {
  it.each([[15, 0], [14, 2], [12, 2], [null, 2]])('mode %s leaves %s lines', (mode, lines) => {
    expect(linesOnFirstPage(mode)).toBe(lines);
  });

  it('holds in a header row', () => {
    expect(linesOnFirstPage(14, true)).toBe(0);
  });
});
