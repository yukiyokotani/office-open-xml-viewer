import { describe, expect, it, vi } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type * as RuntimeState from './layout/runtime-state.js';
import type { AnchorEdgesInput, AnchorAcquisitionInput } from './layout/anchor-input.js';
import type { PaintNode } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, ImageRun } from './types.js';

/** The layout sessions opened, one a pass, and the header layouts they gave. */
const acquired = vi.hoisted(() => ({ sessions: 0, headers: new Set<unknown>() }));
vi.mock('./layout/runtime-state.js', async (original) => {
  const actual = await original<typeof RuntimeState>();
  return { ...actual, bodyLayoutKernelOf: (services: Parameters<typeof actual.bodyLayoutKernelOf>[0]) => {
    const kernel = actual.bodyLayoutKernelOf(services);
    return kernel && { ...kernel, openBodyLayoutSession: (...args: Parameters<typeof kernel.openBodyLayoutSession>) => {
      const session = kernel.openBodyLayoutSession(...args);
      acquired.sessions += 1;
      return { ...session, layoutStory: (request: Parameters<NonNullable<typeof session.layoutStory>>[0]) => {
        const story = session.layoutStory!(request);
        acquired.headers.add(story);
        return story;
      } };
    } };
  } };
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

function logo(relativeFrom: 'page' | 'paragraph', heightPt: number, xPt = 0, yPt = 0,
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

function headerModel(header: BodyElement[], compatibilityMode: number, marginTop = 40, settings: object = {}, body = [paragraph('body')]) {
  const model: DocxDocumentModel = {
    body,
    section: {
      pageWidth: 400, pageHeight: 300, marginTop, marginRight: 40, marginBottom: 40, marginLeft: 40,
      headerDistance: 10, footerDistance: 10, titlePage: false, evenAndOddHeaders: false,
    },
    settings: { compatibilityMode, ...settings },
    headers: { default: { body: header }, first: null, even: null },
    footers: { default: null, first: null, even: null },
    footnotes: [], endnotes: [], fontFamilyClasses: {},
  };
  return model;
}

function tops(...input: Parameters<typeof headerModel>) {
  const model = headerModel(...input);
  const services = createLayoutServices(model, { measureContext: measureContext() });
  const [page] = layoutDocument(model, services, { currentDateMs: 0 }).pages;
  const of = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => node.kind === 'paragraph'
    ? node.lines.map((line) => Math.round(line.bounds.yPt)) : []);
  return { header: of(page!.layers.header), body: of(page!.layers.body) };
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

  it('does not lay out the body or the header again on each page', () => {
    const body = Array.from({ length: 60 }, (_, index) => paragraph(`b${index}`));
    const counts = (heightPt: number, mode: number) => {
      const model = headerModel([paragraph('h', logo('page', heightPt))], mode, 40, {}, body);
      const services = createLayoutServices(model, { measureContext: measureContext() });
      acquired.sessions = 0;
      acquired.headers.clear();
      const { pages } = layoutDocument(model, services, { currentDateMs: 0 });
      return { pages: pages.length, sessions: acquired.sessions, headers: acquired.headers.size };
    };
    // One pass, after a session that measured the first page. Only the first
    // page lays the header out without its band too.
    expect(counts(80, 15)).toEqual({ pages: 4, sessions: 2, headers: 5 });
    expect(counts(80, 14)).toEqual({ pages: 4, sessions: 2, headers: 4 });
    // The header stays above the body.
    expect(counts(25, 15)).toEqual({ pages: 3, sessions: 1, headers: 4 });
  });
});
