import { describe, expect, it, vi } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { AnchorEdgesInput, AnchorAcquisitionInput } from './layout/anchor-input.js';
import type { PaintNode } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, ImageRun } from './types.js';

// Each pass over the body opens one kernel session.
const passes = vi.hoisted(() => ({ opened: 0 }));
vi.mock('./layout/runtime-state.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/runtime-state.js')>();
  return {
    ...actual,
    bodyLayoutKernelOf: (...args: Parameters<typeof actual.bodyLayoutKernelOf>) => {
      const kernel = actual.bodyLayoutKernelOf(...args);
      return kernel && { openBodyLayoutSession: (...input: Parameters<typeof kernel.openBodyLayoutSession>) => {
        passes.opened += 1;
        return kernel.openBodyLayoutSession(...input);
      } };
    },
  };
});

/** Glyphs one em wide, a font box of 0.8 and 0.2 em. */
function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText(text: string) {
      const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...text].length * px, fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2,
      };
    },
    save() {}, restore() {},
  } as unknown as CanvasRenderingContext2D;
}

// WORD_HEADER_ANCHOR_WRAP: a wp:wrapTopAndBottom picture (ECMA-376 §20.4.2.20)
// of a header. Page 400x300, margins 40, the header starts at y 10; 10pt lines.

type Run = DocParagraph['runs'][number];
const edges: AnchorEdgesInput = {
  topPt: null, topStatus: 'missing', rightPt: null, rightStatus: 'missing',
  bottomPt: null, bottomStatus: 'missing', leftPt: null, leftStatus: 'missing',
};

function logo(relativeFrom: 'page' | 'paragraph' | 'bottomMargin', heightPt: number, xPt = 0, yPt = 0,
  widthPt = 100, kind: 'topAndBottom' | 'square' = 'topAndBottom'): Run {
  const acquisition: AnchorAcquisitionInput = {
    occurrenceId: 'logo',
    simplePosition: { enabled: false, status: 'valid', xPt: 0, xStatus: 'valid', yPt: 0, yStatus: 'valid' },
    horizontal: { relativeFrom: 'page', relativeFromStatus: 'valid', choice: { kind: 'offset', valuePt: xPt } },
    vertical: { relativeFrom, relativeFromStatus: 'valid', choice: { kind: 'offset', valuePt: yPt } },
    extent: { widthPt, heightPt, widthStatus: 'valid', heightStatus: 'valid' },
    parentEffectExtent: edges,
    anchorDistances: edges,
    relativeSize: { horizontal: null, vertical: null },
    wrap: {
      kind, authoredKinds: [kind === 'square' ? 'wrapSquare' : 'wrapTopAndBottom'],
      side: kind === 'square' ? 'bothSides' : null,
      distances: edges, effectExtent: null, polygon: null,
    },
    behavior: {
      behindDoc: false, behindDocStatus: 'valid', relativeHeight: 1, relativeHeightStatus: 'valid',
      locked: false, lockedStatus: 'valid', allowOverlap: true, allowOverlapStatus: 'valid',
      layoutInCell: true, layoutInCellStatus: 'valid',
    },
    group: null,
  } as unknown as AnchorAcquisitionInput;
  return {
    type: 'image', imagePath: 'logo.png', mimeType: 'image/png', widthPt, heightPt,
    anchor: true, anchorXPt: xPt, anchorYPt: yPt, anchorXRelativeFrom: 'page', anchorYRelativeFrom: relativeFrom,
    wrapMode: kind, __anchorAcquisition: acquisition,
  } as unknown as Run & ImageRun;
}

function paragraph(text: string, ...drawings: Run[]): BodyElement {
  const run = {
    type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false, fontSize: 10,
    color: null, fontFamily: 'NotInMetrics', isLink: false, background: null, vertAlign: null, hyperlink: null,
  } as Run;
  return {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [...drawings.flatMap((run) => [
      { type: 'anchorHost', fontSize: 10, __anchorOccurrenceId: 'logo' } as unknown as Run, run]), ...(text ? [run] : [])], defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
  } as BodyElement;
}

function modelOf(header: BodyElement[], compatibilityMode: number, marginTop: number, texts: readonly string[],
  settings: object = {}): DocxDocumentModel {
  return {
    body: texts.map((text) => paragraph(text)),
    section: {
      pageWidth: 400, pageHeight: 300, marginTop, marginRight: 40, marginBottom: 40, marginLeft: 40,
      headerDistance: 10, footerDistance: 10, titlePage: false, evenAndOddHeaders: false,
    },
    settings: { compatibilityMode, ...settings },
    headers: { default: { body: header }, first: null, even: null },
    footers: { default: null, first: null, even: null },
    footnotes: [], endnotes: [], fontFamilyClasses: {},
  };
}

function tops(header: BodyElement[], compatibilityMode: number, marginTop = 40, settings: object = {}) {
  const model = modelOf(header, compatibilityMode, marginTop, ['body'], settings);
  const services = createLayoutServices(model, { measureContext: measureContext() });
  const { pages } = layoutDocument(model, services, { currentDateMs: 0 });
  const page = pages[0];
  const of = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => node.kind === 'paragraph'
    ? node.lines.map((line) => Math.round(line.bounds.yPt)) : []);
  return { header: of(page!.layers.header), body: of(page!.layers.body) };
}

/** Per page, the left and top edge of each body line. */
function bodyLines(header: BodyElement[], compatibilityMode: number, texts: string[]) {
  return bodyLinesOf(modelOf(header, compatibilityMode, 40, texts));
}

function bodyLinesOf(model: DocxDocumentModel) {
  const services = createLayoutServices(model, { measureContext: measureContext() });
  return layoutDocument(model, services, { currentDateMs: 0 }).pages.map((page) => page.layers.body.flatMap((node) => (
    node.kind === 'paragraph' ? node.lines.map((line) => [
      Math.round(line.placements?.[0]?.bounds?.xPt ?? line.bounds.xPt), Math.round(line.bounds.yPt)]) : [])));
}

describe('a topAndBottom drawing of a header', () => {
  it('counts from the page and moves the header text in mode 15', () => {
    expect(tops([paragraph('h', logo('page', 80))], 15)).toEqual({ header: [80], body: [90] });
    // Also the text before its anchor.
    expect(tops([paragraph('h1'), paragraph('h2', logo('page', 80))], 15)).toEqual({ header: [80, 90], body: [100] });
    expect(tops([paragraph('h', logo('page', 25))], 15)).toEqual({ header: [25], body: [40] });
    expect(tops([paragraph('h', logo('paragraph', 80))], 15)).toEqual({ header: [90], body: [100] });
  });

  it('moves the body and not the header text in mode 14', () => {
    expect(tops([paragraph('h1'), paragraph('h2', logo('page', 80))], 14)).toEqual({ header: [10, 20], body: [80] });
    expect(tops([paragraph('h', logo('paragraph', 80))], 14)).toEqual({ header: [10], body: [90] });
    expect(tops([paragraph('h', logo('page', 25))], 14)).toEqual({ header: [10], body: [40] });
    // Wholly beside the text column.
    expect(tops([paragraph('h', logo('page', 80, 370))], 14)).toEqual({ header: [10], body: [40] });
  });

  it('moves the body below a square drawing without room beside it', () => {
    expect(tops([paragraph('', logo('page', 60, 30, 0, 340, 'square'))], 15).body).toEqual([70]);
    // The header line, at 10 to 20, stays above this one.
    expect(tops([paragraph('', logo('page', 40, 30, 20, 340, 'square'))], 15)).toEqual({ header: [10], body: [60] });
    // 60pt are left to the right of it.
    expect(tops([paragraph('', logo('page', 60, 30, 0, 270, 'square'))], 15).body).toEqual([40]);
  });

  it('moves the body and never the header text where stories are shown whole', () => {
    const whole = { __wholeHeaderFooterStories: true };
    for (const kind of ['topAndBottom', 'square'] as const) {
      expect(tops([paragraph('h1'), paragraph('h2', logo('page', 80, 0, 0, 400, kind))], 15, 40, whole)).toEqual({ header: [10, 20], body: [80] });
      expect(tops([paragraph('h', logo('paragraph', 80, 0, 0, 400, kind))], 15, 40, whole)).toEqual({ header: [10], body: [90] });
    }
  });

  it('moves the body below it under an exact top margin', () => {
    expect(tops([paragraph('h', logo('paragraph', 60, 0, -10))], 15, -40).body).toEqual([60]);
  });

  // As in the Word PDFs of the control header-square, in both modes.
  it.each([14, 15])('wraps each line of the body around a square drawing (mode %i)', (mode) => {
    const five = ['aa', 'bb', 'cc', 'dd', 'ee'];
    // From 60 to 85 and up to x 240: two lines above it, three beside it.
    expect(bodyLines([paragraph('', logo('page', 25, 40, 60, 200, 'square'))], mode, five))
      .toEqual([[[40, 40], [40, 50], [240, 60], [240, 70], [240, 80]]]);
    // Over the column: the lines that meet it stand below it.
    expect(bodyLines([paragraph('', logo('page', 25, 40, 55, 320, 'square'))], mode, five))
      .toEqual([[[40, 40], [40, 80], [40, 90], [40, 100], [40, 110]]]);
    expect(bodyLines([paragraph('', logo('page', 25, 40, 55, 320, 'topAndBottom'))], mode, five))
      .toEqual([[[40, 40], [40, 80], [40, 90], [40, 100], [40, 110]]]);
  });

  it('leaves the header text over a square drawing before mode 15', () => {
    const header = [paragraph('h', logo('page', 80, 0, 0, 400, 'square'))];
    expect(tops(header, 14)).toEqual({ header: [10], body: [80] });
    expect(tops(header, 15)).toEqual({ header: [80], body: [90] });
  });

  // A logo at the left margin, x 40 to 90, in the second of three paragraphs.
  const storyPage = (story: 'header' | 'footer', mode: number, drawing: Run, texts = ['body'], settings: object = {}) => {
    const blocks = [paragraph('pp'), paragraph('ss', drawing), paragraph('nn')];
    const model = modelOf(story === 'header' ? blocks : [], mode, 60, texts, settings);
    if (story === 'footer') Object.assign(model.footers, { default: { body: blocks } });
    return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 }).pages[0]!;
  };
  const storyLines = (story: 'header' | 'footer', mode: number, drawing: Run, settings: object = {}) => (
    storyPage(story, mode, drawing, ['body'], settings).layers[story].flatMap((node) => (node.kind === 'paragraph' ? node.lines.map((line) => [
      Math.round(line.placements?.find(({ kind }) => kind === 'text')?.bounds?.xPt ?? line.bounds.xPt), Math.round(line.bounds.yPt)]) : [])));
  const drawingTops = (story: 'header' | 'footer', drawing: Run) => storyPage(story, 15, drawing).layers[story]
    .flatMap((node) => (node.kind === 'paragraph' ? node.drawings.map(({ flowBounds }) => Math.round(flowBounds.yPt)) : []));

  it.each(['square', 'topAndBottom'] as const)('does so wherever a %s logo is placed from', (kind) => {
    for (const mode of [12, 14]) {
      for (const drawing of [logo('paragraph', 20, 40, 0, 50, kind), logo('paragraph', 20, 40, -5, 50, kind),
        logo('page', 20, 40, 20, 50, kind), logo('page', 30, 40, 0, 50, kind)]) {
        expect(storyLines('header', mode, drawing)).toEqual([[40, 10], [40, 20], [40, 30]]);
      }
    }
  });

  it('wraps the header text around the same logo from mode 15 on', () => {
    expect(storyLines('header', 15, logo('paragraph', 20, 40, 0, 50, 'square'))).toEqual([[40, 10], [90, 20], [90, 30]]);
    expect(storyLines('header', 15, logo('page', 20, 40, 20, 50, 'square'))).toEqual([[40, 10], [90, 20], [90, 30]]);
    expect(storyLines('header', 15, logo('page', 25, 40, 0, 50, 'square'))).toEqual([[90, 10], [90, 20], [40, 30]]);
  });

  it('leaves the footer text over a logo before mode 15', () => {
    for (const mode of [12, 14]) {
      for (const kind of ['square', 'topAndBottom'] as const) {
        expect(storyLines('footer', mode, logo('paragraph', 20, 40, 0, 50, kind))).toEqual([[40, 260], [40, 270], [40, 280]]);
        expect(storyLines('footer', mode, logo('page', 20, 40, 270, 50, kind))).toEqual([[40, 260], [40, 270], [40, 280]]);
        expect(storyLines('footer', mode, logo('paragraph', 20, 40, -10, 50, kind))).toEqual([[40, 260], [40, 270], [40, 280]]);
      }
    }
    expect(storyLines('footer', 15, logo('paragraph', 20, 40, 0, 50, 'square'))).toEqual([[40, 260], [90, 270], [90, 280]]);
  });

  // The pages of the controls footer-wrap and footer-tall: 842 high, 12pt lines,
  // the tops of the footer lines and the number of body lines in Word's PDFs.
  const controlPage = (footer: BodyElement[], marginBottom: number, footerDistance: number, mode = 15) => {
    const model = modelOf([], mode, 72, Array.from({ length: 60 }, () => 'b'));
    Object.assign(model.section, { pageWidth: 595.3, pageHeight: 841.9, marginLeft: 72, marginRight: 72, marginBottom, footerDistance });
    Object.assign(model.footers, { default: { body: footer } });
    for (const block of [...model.body, ...footer] as DocParagraph[]) {
      for (const run of block.runs) if ('fontSize' in run) run.fontSize = 12;
      block.defaultFontSize = 12;
    }
    const layout = layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 });
    const { footer: shown, body } = layout.pages[0]!.layers;
    return {
      lines: shown.flatMap((node) => (node.kind === 'paragraph' ? node.lines.map(({ bounds }) => Math.round(bounds.yPt)) : [])),
      body: body.length,
    };
  };
  const footerOf = (lines: number, host: number, drawing: Run) => Array.from({ length: lines },
    (_, index) => (index === host ? paragraph('f', drawing) : paragraph('f')));

  it.each([
    // [case, lines, paragraph of the logo, logo, bottom margin, footer distance, line tops, body lines]
    ['the footer fits, clear of the logo', 3, 1, logo('page', 40, 72, 690, 90), 200, 30, [776, 788, 800], 47],
    ['the footer fits, the logo at the margin edge', 3, 1, logo('page', 40, 72, 655, 90), 200, 30, [735, 747, 759], 47],
    ['the body ends by the first layout', 3, 1, logo('page', 20, 72, 764, 90), 72, 30, [784, 796, 808], 57],
    // ef: the text ends above the logo.
    ['taller than the margin', 6, 2, logo('page', 40, 72, 763.9, 90), 60, 30, [690, 702, 714, 726, 738, 750], 53],
    ['taller, and the first lines stay above the logo', 6, 2, logo('page', 40, 72, 788, 90), 60, 30, [740, 752, 764, 776, 828, 840], 51],
    ['taller, from bottomMargin', 6, 2, logo('bottomMargin', 40, 72, 0, 90), 60, 30, [740, 752, 764, 776, 788, 800], 52],
    ['taller, below the edge of bottomMargin', 6, 2, logo('bottomMargin', 40, 72, 12.001, 90), 60, 30, [700, 752, 764, 776, 788, 800], 52],
    // Letterheads. Word too loses the lines past the page end.
    ['a letterhead of 3 lines', 3, 0, logo('page', 40, 72, 770, 90), 72, 36, [810, 822, 834], 54],
    ['a letterhead of 4 lines', 4, 0, logo('page', 50, 72, 790, 90), 72, 36, [758, 770, 840, 852], 52],
  ] as const)('places a footer with a logo on the page as Word: %s', (_, lines, host, drawing, marginBottom, distance, lineTops, bodyLines) => {
    expect(controlPage(footerOf(lines, host, drawing), marginBottom, distance)).toEqual({ lines: lineTops, body: bodyLines });
  });

  it('leaves the footer under a logo on the page in mode 14', () => {
    expect(controlPage(footerOf(6, 2, logo('page', 40, 72, 763.9, 90)), 60, 30, 14).lines).toEqual([740, 752, 764, 776, 788, 800]);
  });

  it('wraps the footer text beside a logo on the page, before and after its paragraph', () => {
    expect(storyLines('footer', 15, logo('page', 20, 40, 270, 50, 'square'))).toEqual([[40, 260], [90, 270], [90, 280]]);
    expect(storyLines('footer', 15, logo('page', 15, 40, 260, 50, 'square'))).toEqual([[90, 260], [90, 270], [40, 280]]);
  });

  it('wraps the lines before the paragraph around a logo placed over them', () => {
    expect(storyLines('header', 15, logo('paragraph', 15, 40, -10, 50, 'square'))).toEqual([[90, 10], [90, 20], [40, 30]]);
    expect(storyLines('footer', 15, logo('paragraph', 15, 40, -10, 50, 'square'))).toEqual([[90, 260], [90, 270], [40, 280]]);
    // The lines move its paragraph down; the logo keeps its first place.
    expect(storyLines('header', 15, logo('paragraph', 20, 40, -10))).toEqual([[40, 30], [40, 40], [40, 50]]);
    expect(drawingTops('header', logo('paragraph', 20, 40, -10))).toEqual([10]);
    expect(tops([paragraph('pp'), paragraph('ss', logo('paragraph', 40, 40, -10))], 15).body).toEqual([70]);
    // A footer rises with the lines it gains.
    expect(storyLines('footer', 15, logo('paragraph', 20, 40, -10))).toEqual([[40, 260], [40, 270], [40, 280]]);
    expect(drawingTops('footer', logo('paragraph', 20, 40, -10))).toEqual([240]);
  });

  it('leaves the footer text in place where stories are shown whole', () => {
    const whole = { __wholeHeaderFooterStories: true };
    for (const drawing of [logo('page', 20, 40, 270), logo('paragraph', 10, 40, -10)]) {
      expect(storyLines('footer', 15, drawing, whole)).toEqual([[40, 260], [40, 270], [40, 280]]);
    }
  });

  // WORD_COVERED_COLUMN_LINE. Two columns from 40 and 210, 150 wide; the body ends at 260.
  const twoColumns = { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] };
  const covered = (mode: number, drawings: Run[], texts: string[], columns: object | null = null, first: object = {}) => {
    const model = modelOf([paragraph('', ...drawings)], mode, 40, texts);
    Object.assign(model.body[0]!, first);
    return bodyLinesOf({ ...model, section: { ...model.section, columns } } as DocxDocumentModel);
  };
  const cover = (kind: 'square' | 'topAndBottom', yPt = 20, endPt = 300) => logo('page', endPt - yPt, 0, yPt, 400, kind);
  const bar = (endPt: number) => logo('page', endPt - 20, 30, 20, 165, 'square');

  it.each([[14, 'square'], [15, 'square'], [14, 'topAndBottom'], [15, 'topAndBottom']] as const)(
    'places one line at the end of a body that a drawing covers (mode %i, %s)', (mode, kind) => {
      expect(covered(mode, [cover(kind)], ['aa', 'bb'])).toEqual([[[40, 260]], [[40, 260]]]);
      // Less than a line is left above it or below it.
      expect(covered(mode, [cover(kind, 45)], ['aa', 'bb'])).toEqual([[[40, 260]], [[40, 260]]]);
      expect(covered(mode, [cover(kind, 20, 255)], ['aa', 'bb'])).toEqual([[[40, 255]], [[40, 255]]]);
      expect(covered(mode, [cover(kind, 20, 250)], ['aa', 'bb'])).toEqual([[[40, 250]], [[40, 250]]]);
      // With an empty paragraph, and space before the first line.
      expect(covered(mode, [cover(kind)], ['', 'bb'])).toHaveLength(2);
      expect(covered(mode, [cover(kind)], ['aa', 'bb'], null, { spaceBefore: 30 })).toEqual([[[40, 260]], [[40, 260]]]);
    });

  it.each([14, 15])('does so for a drawing of the body (mode %i)', (mode) => {
    const model = modelOf([], mode, 40, ['', 'bb', 'cc']);
    model.body[0] = paragraph('aa', cover('square'));
    expect(bodyLinesOf(model)).toEqual([[[40, 260]], [[40, 40], [40, 50]]]);
  });

  it('goes on beside a covered column', () => {
    const texts = ['aa', 'bb', 'cc'];
    for (const endPt of [300, 255]) {
      expect(covered(14, [bar(endPt)], texts, twoColumns)).toEqual([[[40, Math.min(endPt, 260)], [210, 40], [210, 50]]]);
      expect(covered(15, [bar(endPt)], texts, twoColumns)).toEqual([[[210, 40], [210, 50], [210, 60]]]);
      // An empty paragraph may stand past the end, as at any page end.
      expect(covered(15, [bar(endPt)], ['', 'bb'], twoColumns)).toEqual([[[210, 40]]]);
    }
    for (const mode of [14, 15]) {
      expect(covered(mode, [bar(250)], texts, twoColumns)).toEqual([[[40, 250], [210, 40], [210, 50]]]);
    }
    // No column is left: the last one takes the line.
    expect(covered(15, [cover('square')], ['aa', 'bb'], twoColumns)).toEqual([[[210, 260]], [[210, 260]]]);
  });

  it('follows the header that each page shows', () => {
    const model = modelOf([paragraph('', logo('page', 20, 40, 40, 100, 'square'))], 15, 40, Array.from({ length: 50 }, () => 'aa'));
    const section = { ...model.section, titlePage: true, evenAndOddHeaders: true };
    const headers = { ...model.headers, even: { body: [paragraph('', logo('page', 20, 0, 45, 400))] } };
    const pages = bodyLinesOf({ ...model, section, headers } as DocxDocumentModel);
    // The first page shows no header, page 2 the even one, page 3 the default.
    expect(pages.map((lines) => lines.slice(0, 3))).toEqual([
      [[40, 40], [40, 50], [40, 60]], [[40, 65], [40, 75], [40, 85]], [[140, 40], [140, 50], [40, 60]]]);
  });

  it('lays the body out once', () => {
    const count = (header: BodyElement[]) => {
      passes.opened = 0;
      const pages = bodyLines(header, 15, Array.from({ length: 50 }, () => 'aa'));
      return [passes.opened, pages[1]![1]![0]];
    };
    expect(count([paragraph('h')])).toEqual([1, 40]);
    expect(count([paragraph('h', logo('page', 25, 40, 40, 200, 'square'))])).toEqual([1, 240]);
    expect(count([paragraph('h', logo('paragraph', 25, 40, 30, 200, 'square'))])).toEqual([1, 240]);
    // Over the header line before its paragraph, above the body.
    expect(count([paragraph('h'), paragraph('', logo('paragraph', 15, 40, -10, 200, 'square'))])).toEqual([1, 40]);
    // Above the body, which starts at 40.
    expect(count([paragraph('h', logo('page', 20, 40, 15, 200, 'square'))])).toEqual([1, 40]);
  });
});
