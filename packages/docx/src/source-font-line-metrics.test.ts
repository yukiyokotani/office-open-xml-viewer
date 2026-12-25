import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOpenTypeResourceMetrics } from '@silurus/ooxml-core';
import { parseVariableOpenTypeResourceMetrics } from '@silurus/ooxml-core/internal/font-sources';
import { sourceFontLayoutOptions } from './testing/font-sources.js';
import { createLayoutServices } from './layout-runtime.js';
import { buildSegments, layoutLines, lineBoxHeight, type LayoutTextSeg } from './line-layout.js';
import { wordOpenTypeAutoLineRatios } from './layout/line-compatibility.js';
import { shapeNumberingMarkerText } from './layout/numbering-marker.js';
import type { NumberingMarkerShapeInput } from './layout/types.js';
import { fontFamilyKey, fontFiles } from '@silurus/ooxml-core/internal/font-sources';
import type { DocRun, DocxDocumentModel } from './types.js';
import { sourceFontLineMetrics } from './source-font-metrics.js';
import type { PreparedServedFaceLines } from './served-face-lines.js';

// A face served through the `fonts` option paints the text, so its own tables
// size the line, exactly as an installed or embedded face with the same tables
// (Word: hhea ascender + descender + lineGap for a non-Far-East face). The
// Canvas font box below omits the line gap, as every browser's does.

const FIXTURE = readFileSync(new URL('../../../tests/fixtures/fonts/ooxml-fixture-gap.ttf', import.meta.url));
const TABLES = parseOpenTypeResourceMetrics(new Uint8Array(FIXTURE))!;
const VARIABLE = parseVariableOpenTypeResourceMetrics(new Uint8Array(readFileSync(
  new URL('../../../tests/fixtures/fonts/ooxml-fixture-gap-var.ttf', import.meta.url))))!;

const ASCENT = 0.8;
const DESCENT = 0.2;

function canvasBoxContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText: (text: string) => {
      const px = Number(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? 10);
      return {
        width: [...text].length * px * 0.6,
        actualBoundingBoxAscent: px * ASCENT,
        actualBoundingBoxDescent: px * DESCENT,
        fontBoundingBoxAscent: px * ASCENT,
        fontBoundingBoxDescent: px * DESCENT,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

/** The document names `family` (theme minor font), so the font plan demands it. */
function model(family: string): DocxDocumentModel {
  return {
    minorFont: family,
    section: {
      pageWidth: 612, pageHeight: 792,
      marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72,
      headerDistance: 36, footerDistance: 36,
      titlePage: false, evenAndOddHeaders: false,
    },
    body: [], headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as DocxDocumentModel;
}

function run(family: string, text = 'Hello'): Extract<DocRun, { type: 'text' }> {
  return {
    type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: family,
    isLink: false, background: null, vertAlign: null, hyperlink: null,
  } as Extract<DocRun, { type: 'text' }>;
}

type Face = Parameters<typeof sourceFontLayoutOptions>[1][number];

/** Single line of one 10pt run, in em. */
function lineEm(
  family: string,
  faces: readonly Face[],
  sources = [fontFiles({ faces: faces.map((face) => ({ family: face.family, url: `https://app.example/${face.family}.ttf` })) })],
  text = 'Hello',
): number {
  const doc = model(family);
  const ctx = canvasBoxContext();
  const services = createLayoutServices(doc, {
    measureContext: ctx,
    ...sourceFontLayoutOptions(doc, faces, { sources }),
  });
  const segments = buildSegments([run(family, text)], { pageIndex: 0, totalPages: 1, layoutServices: services });
  const [line] = layoutLines(ctx, segments, 400, 0, 1);
  return Math.round((line!.ascent + line!.descent) / 10 * 1e6) / 1e6;
}

describe('served font line metrics', () => {
  const word = wordOpenTypeAutoLineRatios({ ...TABLES, farEastCodePage: false })!;

  it('the fixture has a line gap the Canvas box cannot show', () => {
    expect(TABLES).toMatchObject({ unitsPerEm: 1000, hheaAscent: 800, hheaDescent: -200, hheaLineGap: 300, farEastCodePage: false });
    expect(word.lineHeightRatio).toBeCloseTo(1.3, 9);
  });

  it('sizes a served face from its own tables, line gap included', () => {
    const served = { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: TABLES };
    expect(lineEm('Ooxml Fixture Gap', [served])).toBeCloseTo(word.lineHeightRatio, 6);
  });

  it('hands the OS/2 average character width of a served face to the automatic gap', () => {
    const family = 'Ooxml Fixture Gap';
    const doc = model(family);
    const served = { family, weight: '400', style: 'normal', resourceMetrics: TABLES };
    const sources = [fontFiles({ faces: [{ family, url: 'https://app.example/gap.ttf' }] })];
    const gap = (faces: readonly Face[]) => (buildSegments([run(family, 'Hello甲')], {
      pageIndex: 0, totalPages: 1,
      layoutServices: createLayoutServices(doc, {
        measureContext: canvasBoxContext(), ...sourceFontLayoutOptions(doc, faces, { sources }),
      }),
    }).at(-1) as LayoutTextSeg).autoSpaceBeforePt;
    expect(TABLES.averageCharWidthRatio).not.toBeCloseTo(0.5, 2);
    expect(gap([served])).toBeCloseTo(10 * TABLES.averageCharWidthRatio! / 2, 6);
    expect(gap([])).toBeCloseTo(2.5, 6);
  });

  it('sizes a face served under an Office name from the served bytes', () => {
    // Metric-compatible substitutes are commonly served under the Office name.
    const served = { family: 'Calibri', weight: '400', style: 'normal', resourceMetrics: TABLES };
    expect(lineEm('Calibri', [served])).toBeCloseTo(word.lineHeightRatio, 6);
  });

  it('sizes a served substitute from the substitute face tables', () => {
    const served = { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: TABLES };
    const sources = [fontFiles({
      faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/gap.ttf' }],
      substitutions: [{ for: 'Authored Missing', use: 'Ooxml Fixture Gap' }],
    })];
    expect(lineEm('Authored Missing', [served], sources)).toBeCloseTo(word.lineHeightRatio, 6);
  });

  it('lays a served substitute out in the authored face\'s Far East class from the document', () => {
    // A usWin box unlike the hhea line, so the two classes differ.
    const tables = { ...TABLES, winAscent: 900, winDescent: 300 };
    const served = { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: tables };
    const sources = [fontFiles({
      faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/gap.ttf' }],
      substitutions: [{ for: 'Authored Missing', use: 'Ooxml Fixture Gap' }],
    })];
    // The parser keeps the font table records on the internal model.
    const lineFor = (record: { fontFamilyCharsets?: Record<string, string>; fontFamilyCodePages?: Record<string, string> }) => {
      const doc = { ...model('Authored Missing'), ...record } as DocxDocumentModel;
      const ctx = canvasBoxContext();
      const services = createLayoutServices(doc, { measureContext: ctx, ...sourceFontLayoutOptions(doc, [served], { sources }) });
      const segments = buildSegments([run('Authored Missing')], { pageIndex: 0, totalPages: 1, layoutServices: services });
      const [line] = layoutLines(ctx, segments, 400, 0, 1);
      return (line!.ascent + line!.descent) / 10;
    };
    // SHIFTJIS_CHARSET (w:charset 80): the authored face is Far East and
    // absent, so its line is 1.3 em whatever the substitute's tables
    // (LIBRARY_ABSENT_FAR_EAST_FACE_LINE).
    expect(lineFor({ fontFamilyCharsets: { 'Authored Missing': '80' } })).toBeCloseTo(1.3, 6);
    // w:sig@csb0 bit 17 says the same; the substitute's own class is kept
    // when the document records the authored face outside the class.
    expect(lineFor({ fontFamilyCodePages: { 'Authored Missing': '00020000' } })).toBeCloseTo(1.3, 6);
    expect(lineFor({ fontFamilyCharsets: { 'Authored Missing': '00' } })).toBeCloseTo(word.lineHeightRatio, 6);
  });

  it('applies to synthesized bold and italic of a regular-only served family', () => {
    const served = { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: TABLES };
    const doc = model('Ooxml Fixture Gap');
    const ctx = canvasBoxContext();
    const services = createLayoutServices(doc, {
      measureContext: ctx,
      ...sourceFontLayoutOptions(doc, [served], { sources: [fontFiles({ faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/gap.ttf' }] })] }),
    });
    const segments = buildSegments([{ ...run('Ooxml Fixture Gap'), bold: true, italic: true } as DocRun],
      { pageIndex: 0, totalPages: 1, layoutServices: services });
    const [line] = layoutLines(ctx, segments, 400, 0, 1);
    expect((line!.ascent + line!.descent) / 10).toBeCloseTo(word.lineHeightRatio, 6);
  });

  it('keeps its served metrics whatever another open document serves under the same family name', () => {
    // Another registration of the same name has its own measured line: it
    // neither joins this document's matched set nor declines
    // its served metrics.
    const served = { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: TABLES };
    const doc = model('Ooxml Fixture Gap');
    const options = sourceFontLayoutOptions(doc, [served], {
      sources: [fontFiles({ faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/gap.ttf' }] })],
    });
    const other: PreparedServedFaceLines = { faceLines: new Map(), familyLines: new Map([[fontFamilyKey('Ooxml Fixture Gap'),
      { ownershipFamily: 'Ooxml Fixture Gap', lines: { '400:normal': { ascentRatio: 2, descentRatio: 1, lineGapRatio: 0 } } }]]) };
    const alone = sourceFontLineMetrics(options.sourceFonts);
    expect(Object.keys(alone).length).toBeGreaterThan(0);
    expect(sourceFontLineMetrics(options.sourceFonts, other)).toEqual(alone);
  });

  it('keeps the Canvas box for a served face whose tables are unavailable', () => {
    // A face the browser fetched itself (or WOFF/WOFF2): no bytes to read.
    const served = { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal' };
    expect(lineEm('Ooxml Fixture Gap', [served])).toBeCloseTo(ASCENT + DESCENT, 6);
  });

  it('declines a matched face set when one of its subsets has no tables', () => {
    const faces = [
      { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', unicodeRange: 'U+0-7F', resourceMetrics: TABLES },
      { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', unicodeRange: 'U+80-FF' },
    ];
    expect(lineEm('Ooxml Fixture Gap', faces)).toBeCloseTo(ASCENT + DESCENT, 6);
  });

  it('lends a subset geometry only to text inside its declared range', () => {
    const faces = [{ family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', unicodeRange: 'U+0-40', resourceMetrics: TABLES }];
    expect(lineEm('Ooxml Fixture Gap', faces, undefined, '123')).toBeCloseTo(word.lineHeightRatio, 6);
    expect(lineEm('Ooxml Fixture Gap', faces, undefined, 'Hello')).toBeCloseTo(ASCENT + DESCENT, 6);
  });

  it('sizes a variable face at the instance CSS selects for each tuple', () => {
    // MVAR has no tag for the hhea values the Latin projection reads, so every
    // instance keeps the default hhea line: (800 + 200 + 300) / 1000.
    const served = { family: 'Ooxml Fixture Gap', weight: '100 900', style: 'normal', resourceMetrics: VARIABLE };
    const doc = model('Ooxml Fixture Gap');
    const ctx = canvasBoxContext();
    const services = createLayoutServices(doc, {
      measureContext: ctx,
      ...sourceFontLayoutOptions(doc, [served], { sources: [fontFiles({ faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/var.ttf' }] })] }),
    });
    const em = (bold: boolean) => {
      const segments = buildSegments([{ ...run('Ooxml Fixture Gap'), bold } as DocRun], { pageIndex: 0, totalPages: 1, layoutServices: services });
      const [line] = layoutLines(ctx, segments, 400, 0, 1);
      return (line!.ascent + line!.descent) / 10;
    };
    expect(em(false)).toBeCloseTo(1.3, 6);
    expect(em(true)).toBeCloseTo(1.3, 6);
  });

  it('applies the usWin deltas (hcla/hcld) of the instance to a Far East variable face', () => {
    // The fixture's usWinAscent masters are 800/900 (wght 400/900); wght 700
    // is 0.6 of the way: 860. The class is the parsed one, set Far East here.
    const farEast = { ...VARIABLE, farEastCodePage: true };
    const loaded = sourceFontLayoutOptions(model('V'), [{ family: 'V', weight: '100 900', style: 'normal', resourceMetrics: farEast }],
      { sources: [fontFiles({ faces: [{ family: 'V', url: 'https://app.example/v.ttf' }] })] }).sourceFonts;
    const metrics = Object.values(sourceFontLineMetrics(loaded));
    const at = (winAscent: number) => wordOpenTypeAutoLineRatios({ ...TABLES, winAscent, winDescent: 200, farEastCodePage: true })!.lineHeightRatio;
    const bold = metrics.find((metric) => metric.weight === 700 && metric.style === 'normal')!;
    const regular = metrics.find((metric) => metric.weight === 400 && metric.style === 'normal')!;
    expect(regular.lineHeightRatio).toBeCloseTo(at(800), 9);
    expect(bold.lineHeightRatio).toBeCloseTo(at(860), 9);
    expect(bold.farEastCodePage).toBe(true);
  });

  it('carries the parsed code-page class of a table-backed face', () => {
    const loaded = sourceFontLayoutOptions(model('Ooxml Fixture Gap'), [{ family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: TABLES }],
      { sources: [fontFiles({ faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/gap.ttf' }] })] }).sourceFonts;
    // Grid allocation (segment-builder.ts) reads an explicit false.
    expect(Object.values(sourceFontLineMetrics(loaded)).every((metric) => metric.farEastCodePage === false)).toBe(true);
    const doc = model('Ooxml Fixture Gap');
    const services = createLayoutServices(doc, {
      measureContext: canvasBoxContext(),
      ...sourceFontLayoutOptions(doc, [{ family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: TABLES }],
        { sources: [fontFiles({ faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/gap.ttf' }] })] }),
    });
    const [segment] = buildSegments([run('Ooxml Fixture Gap')], { pageIndex: 0, totalPages: 1, layoutServices: services });
    expect((segment as { resolvedLatinGridCellAllocation?: boolean }).resolvedLatinGridCellAllocation).toBe(true);
  });

  describe('w:noLeading (WORD_NO_LEADING_LINE)', () => {
    const settings = (compatibilityMode?: number, noLeading = true) => ({
      ...(noLeading ? { __noLeading: true } : {}), ...(compatibilityMode === undefined ? {} : { compatibilityMode }),
    });
    /** Ascent and descent in em of a text line and of a list label. */
    const boxes = (tables: Partial<typeof TABLES>, documentSettings: object, lineGridActive = false) => {
      const doc = { ...model('Ooxml Fixture Gap'), settings: documentSettings } as DocxDocumentModel;
      const served = { family: 'Ooxml Fixture Gap', weight: '400', style: 'normal', resourceMetrics: { ...TABLES, ...tables } };
      const ctx = canvasBoxContext();
      const services = createLayoutServices(doc, {
        measureContext: ctx,
        ...sourceFontLayoutOptions(doc, [served], { sources: [fontFiles({ faces: [{ family: 'Ooxml Fixture Gap', url: 'https://app.example/gap.ttf' }] })] }),
      });
      const [line] = layoutLines(ctx, buildSegments([run('Ooxml Fixture Gap')], {
        pageIndex: 0, totalPages: 1, layoutServices: services, lineGridActive,
      }), 400, 0, 1);
      const family = 'Ooxml Fixture Gap';
      const label = shapeNumberingMarkerText({
        fontSizePt: 10, fonts: { ascii: family, highAnsi: family, eastAsia: family, complexScript: family }, weight: 400, style: 'normal',
      } as NumberingMarkerShapeInput, '1.', 1, services.text)!.lineBox;
      const em = (value: number) => Math.round(value * 1e5) / 1e6;
      return { text: [em(line!.ascent), em(line!.descent)], label: [em(label.ascentPt), em(label.descentPt)] };
    };
    const natural = { text: [1.1, 0.2], label: [1.1, 0.2] };
    const withoutGap = { text: [0.8, 0.2], label: [0.8, 0.2] };

    it('leaves the line gap out of text and label lines, on a line grid too', () => {
      expect(boxes({}, settings(11, false))).toEqual(natural);
      expect(boxes({}, settings(11))).toEqual(withoutGap);
      expect(boxes({}, settings(11), true)).toEqual(withoutGap);
    });

    it('applies before compatibility mode 15 only', () => {
      for (const mode of [undefined, 12, 14]) expect(boxes({}, settings(mode))).toEqual(withoutGap);
      expect(boxes({}, settings(15))).toEqual(natural);
    });

    it('keeps the line of a Far East face and of a face without a gap', () => {
      for (const tables of [{ farEastCodePage: true, winAscent: 800, winDescent: 200 }, { hheaLineGap: 0 }]) {
        expect(boxes(tables, settings(11))).toEqual(boxes(tables, settings(11, false)));
      }
    });
  });

  it('clamps a variable instance to the weight descriptor (a 400-only face paints bold synthesized)', () => {
    const loaded = sourceFontLayoutOptions(model('V'), [{ family: 'V', weight: '400', style: 'normal', resourceMetrics: VARIABLE }],
      { sources: [fontFiles({ faces: [{ family: 'V', url: 'https://app.example/v.ttf' }] })] }).sourceFonts;
    const metrics = Object.values(sourceFontLineMetrics(loaded));
    expect(metrics.find((metric) => metric.weight === 700 && metric.style === 'normal')!.lineHeightRatio).toBeCloseTo(1.3, 9);
  });

  it('projects a measured normal line for a face without tables, owned by its private family', () => {
    const loaded = sourceFontLayoutOptions(model('Measured Face'), [{ family: 'Measured Face', weight: '400', style: 'normal', unicodeRange: 'U+0-FF' }],
      { sources: [fontFiles({ faces: [{ family: 'Measured Face', url: 'https://app.example/m.woff2' }] })] }).sourceFonts;
    const line = { ascentRatio: 0.8, descentRatio: 0.2, lineGapRatio: 0.3 };
    const prepared: PreparedServedFaceLines = {
      faceLines: new Map([[0, { ownershipFamily: '__probe', lines: { '400:normal': line, '700:normal': line, '400:italic': null, '700:italic': line } }]]),
      familyLines: new Map(),
    };
    const metrics = Object.values(sourceFontLineMetrics(loaded, prepared));
    const regular = metrics.find((metric) => metric.weight === 400 && metric.style === 'normal')!;
    expect(regular).toMatchObject({
      family: 'Measured Face', requiresGlyphCoverage: true, nativeRoutePrimaryFamily: '"__probe"',
      unicodeRanges: [[0, 0xff]],
    });
    // A CSS normal line cannot show the code pages: the class stays unknown.
    expect(regular.farEastCodePage).toBeUndefined();
    expect(regular.lineHeightRatio).toBeCloseTo(1.3, 9);
    expect(regular.designAscentRatio).toBeCloseTo(1.1, 9);
    // An unmeasurable tuple is declined (its spans keep the Canvas box).
    expect(metrics.some((metric) => metric.weight === 400 && metric.style === 'italic')).toBe(false);
    // Without its ownership sentinels (no DOM here) the line keeps the Canvas box.
    expect(lineEm('Measured Face', [{ family: 'Measured Face', weight: '400', style: 'normal' }])).toBeCloseTo(ASCENT + DESCENT, 6);
  });

  it('admits a measured face by its own line whatever family name it is served under', () => {
    // A CSS normal line shows neither the code pages nor usWin: the metric
    // keeps an unknown class, and layout decides the Far East projection from
    // the authored face's document data (font-metrics.ts
    // measuredMetricForAuthoredClass), never from the family name.
    const loaded = sourceFontLayoutOptions(model('Yu Gothic'), [{ family: 'Yu Gothic', weight: '400', style: 'normal' }],
      { sources: [fontFiles({ faces: [{ family: 'Yu Gothic', url: 'https://app.example/yu.woff2' }] })] }).sourceFonts;
    const prepared: PreparedServedFaceLines = {
      faceLines: new Map([[0, { ownershipFamily: '__probe', lines: { '400:normal': { ascentRatio: 0.8, descentRatio: 0.2, lineGapRatio: 0.3 } } }]]),
      familyLines: new Map(),
    };
    const [metric] = Object.values(sourceFontLineMetrics(loaded, prepared));
    expect(metric).toMatchObject({ family: 'Yu Gothic', nativeRoutePrimaryFamily: '"__probe"' });
    expect(metric?.farEastCodePage).toBeUndefined();
    expect(metric?.lineHeightRatio).toBeCloseTo(1.3, 9);
  });

  it.each(['served', 'app-registered'])('keeps the measured Noto Sans JP line and its grid cells for a %s face', (route) => {
    const family = 'Noto Sans JP';
    const doc = model(family);
    const { sourceFonts } = sourceFontLayoutOptions(doc, [{ family }]);
    // Chromium CSS normal line from a WOFF2 face with unreadable tables.
    const ownership = { ownershipFamily: family, lines: {
      '400:normal': { ascentRatio: 1.16, descentRatio: 0.288, lineGapRatio: 0 },
    } };
    const served = route === 'served';
    const prepared: PreparedServedFaceLines = {
      faceLines: served ? new Map([[0, ownership]]) : new Map(),
      familyLines: served ? new Map() : new Map([[fontFamilyKey(family), ownership]]),
    };
    const [metric] = Object.values(sourceFontLineMetrics(served ? sourceFonts : undefined, prepared));
    expect(metric?.lineHeightRatio).toBeCloseTo(1.448, 9);
    expect(metric?.farEastCodePage).toBeUndefined();

    // Feed the admitted resource geometry to the East Asian line accumulator.
    const ctx = canvasBoxContext();
    const services = createLayoutServices(doc, { measureContext: ctx, sourceFonts });
    const segments = buildSegments([{ ...run(family, '漢字'), fontSize: 13, fontFamilyEastAsia: family }],
      { pageIndex: 0, totalPages: 1, layoutServices: services });
    for (const segment of segments as LayoutTextSeg[]) {
      segment.resolvedLineHeightRatio = metric!.lineHeightRatio;
      segment.resolvedResourceVerticalMetric = true;
      segment.resolvedDesignAscentRatio = metric!.designAscentRatio;
      segment.resolvedDesignDescentRatio = metric!.designDescentRatio;
    }
    const [line] = layoutLines(ctx, segments, 400, 0, 1);
    expect(line!.gridCountSingle).toBeCloseTo(13 * 1.448, 9);
    expect(lineBoxHeight(null, line!.ascent, line!.descent, 1, { type: 'lines', linePitchPt: 18 },
      false, line!.intendedSingle, true, line!.gridCountSingle)).toBe(36);
  });
});
