import { describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { BodyElement, DocxDocumentModel, TblpPr } from './types';

const ctx = {
  font: '10px serif',
  measureText: (text: string) => ({ width: [...text].length * 10, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }) as TextMetrics,
};
(globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class { getContext() { return ctx; } };

const none = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };

/** Left edge of an 80pt table in a text area from 20 to 180. */
function tableX(compatibilityMode: number | null, position: Partial<TblpPr>, extra: object = {}): number {
  const table = {
    type: 'table', colWidths: [80], borders: none, jc: 'left', layout: 'fixed',
    cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 7, cellMarginRight: 3,
    rows: [{ cells: [{ content: [], colSpan: 1, vMerge: null, borders: none, background: null, vAlign: 'top', widthPt: 80 }],
      rowHeight: 10, rowHeightRule: 'exact', isHeader: false }],
    tblpPr: { leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0, horzAnchor: 'margin',
      horzSpecified: true, vertAnchor: 'text', tblpX: 0, tblpY: 0, ...position },
    ...extra,
  };
  const after = { type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0, spaceBefore: 0,
    spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs: [], defaultFontSize: 10, defaultFontFamily: 'NotInMetrics' };
  const model = {
    section: { pageWidth: 200, pageHeight: 200, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
    body: [table, after] as unknown as BodyElement[],
    headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
    fontFamilyClasses: {}, settings: compatibilityMode === null ? {} : { compatibilityMode },
  } as unknown as DocxDocumentModel;
  const { pages } = layoutDocument(model, createLayoutServices(model), { currentDateMs: 0 });
  return pages[0]!.layers.body.find((node) => node.kind === 'table')!.flowBounds.xPt;
}

// WORD_POSITIONED_TABLE_MARGIN_HANG
describe('horizontal place of a positioned table', () => {
  it.each([
    [14, {}, 13], [12, {}, 13], [null, {}, 13], [15, {}, 20],
    [14, { tblpX: 30 }, 43], [14, { tblpXSpec: 'left' }, 13],
    [14, { tblpXSpec: 'right' }, 107], [15, { tblpXSpec: 'right' }, 100],
    [14, { tblpXSpec: 'center' }, 60],
  ] as const)('mode %s, %o: %s', (mode, position, expected) => {
    expect(tableX(mode, position)).toBeCloseTo(expected);
  });

  it('adds the indent of the table where it hangs', () => {
    expect(tableX(14, {}, { tblInd: 7 })).toBeCloseTo(20);
    expect(tableX(14, { tblpXSpec: 'right' }, { tblInd: 7 })).toBeCloseTo(107);
  });

  // WORD_TABLE_SIDE_RULE_SHIFT: half the left rule, as for a table in the text.
  it('moves by half its left rule in mode 15, where it stands at an offset or on the left', () => {
    const rule = { width: 3, color: '000000', style: 'single' };
    const borders = { ...none, left: rule, right: rule };
    expect(tableX(15, {}, { borders })).toBeCloseTo(21.5);
    expect(tableX(15, { tblpX: 30 }, { borders })).toBeCloseTo(51.5);
    expect(tableX(15, { tblpXSpec: 'left' }, { borders })).toBeCloseTo(21.5);
    expect(tableX(15, { tblpXSpec: 'right' }, { borders })).toBeCloseTo(100);
    expect(tableX(15, { tblpXSpec: 'center' }, { borders })).toBeCloseTo(60);
    expect(tableX(14, {}, { borders })).toBeCloseTo(13);
  });

  it('keeps a table that runs right to left', () => {
    expect(tableX(14, {}, { bidiVisual: true })).toBeCloseTo(20);
  });
});
