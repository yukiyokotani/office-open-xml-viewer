import { compatProfile } from '../test-support/compat-environment.test-support.js';
import { expect, it } from 'vitest';
import { createLayoutServices } from '../layout-runtime.js';
import { presentNativeRoutes } from '../test-support/present-face.test-support.js';
import { buildSegments, layoutLines, lineBoxHeight } from '../line-layout.js';
import type { DocRun, DocxDocumentModel } from '../types.js';

const context = {
  font: '10px serif', letterSpacing: '0px', fontKerning: 'auto',
  measureText: (text: string) => ({
    width: text.length * 5,
    actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
    fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
  }),
} as unknown as CanvasRenderingContext2D;

function measuredLine(text: string, eastAsia: string | null, lineGridActive: boolean) {
  const runs = [{
    type: 'text', text,
    fontFamily: 'Calibri', fontFamilyEastAsia: eastAsia,
    fontSize: 10, bold: false, italic: false, underline: false,
    strikethrough: false,
  }] as DocRun[];
  const document = {
    section: {
      pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72,
      marginBottom: 72, marginLeft: 72, headerDistance: 36,
      footerDistance: 36, titlePage: false, evenAndOddHeaders: false,
    },
    body: [{ type: 'paragraph', runs }], headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as unknown as DocxDocumentModel;
  // The East Asian face is installed: its route carries the face's measured
  // normal line (fixture: 1.34 em, taller than the stub Canvas box).
  const services = createLayoutServices(document, {
    measureContext: context,
    ...(eastAsia ? { nativeRouteMetrics: presentNativeRoutes(document, {
      [eastAsia]: { unitsPerEm: 2048, ascent: 2189, descent: 555, lineGap: 0 },
    }) } : {}),
  });
  const segments = buildSegments(runs, {
    pageIndex: 0, totalPages: 1, layoutServices: services,
    compat: compatProfile({ useFeLayout: true }), lineGridActive,
    lineSpacing: { rule: 'auto', value: 1 },
  });
  const line = layoutLines(context, segments, 400, 0, 1)[0]!;
  const grid = lineGridActive
    ? { type: 'lines', linePitchPt: 18 } as const
    : undefined;
  return { line, advance: lineBoxHeight({ rule: 'auto', value: 1 },
    line.ascent, line.descent, 1, grid, false, line.intendedSingle,
    line.eastAsian, line.gridCountSingle) };
}

it('does not inflate a Latin-only non-grid line from an unused inherited eastAsia font', () => {
  // A paragraph style can supply an East Asian slot even when the visible run
  // contains only Latin text and selects its own ASCII theme face. With no
  // active §17.6.5 line grid, that unused slot cannot set the auto-line floor.
  const latinOnly = measuredLine('The consortium develops panels.', null, false);
  const inheritedEastAsia = measuredLine('The consortium develops panels.',
    'Arial Unicode MS', false);
  expect(inheritedEastAsia.advance).toBeCloseTo(latinOnly.advance, 8);
  expect(inheritedEastAsia.line.intendedSingle)
    .toBeCloseTo(latinOnly.line.intendedSingle, 8);
});

it('counts an active line grid\'s cells from the Latin face, not the inherited East Asian axis', () => {
  const latin = measuredLine('A', 'Arial Unicode MS', false);
  const gridded = measuredLine('A', 'Arial Unicode MS', true);
  expect(gridded.line.intendedSingle).toBeCloseTo(latin.line.intendedSingle, 8);
  expect(gridded.line.eastAsian).toBe(true);
  expect(gridded.advance).toBe(18);
});

it('keeps an actual East Asian glyph on its selected face without a line grid', () => {
  const literalEastAsian = measuredLine('あ', 'Arial Unicode MS', false);
  expect(literalEastAsian.line.eastAsian).toBe(true);
  expect(literalEastAsian.line.intendedSingle).toBeGreaterThan(10);
});
