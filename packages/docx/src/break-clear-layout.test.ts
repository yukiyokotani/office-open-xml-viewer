/// <reference types="node" />

import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import type { DocxDocumentModel } from './types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { storeZip } from './conformance/generate.js';
import { anchoredRectangle } from './test-support/vertical-section-upright.test-support.js';

/** Every line-window query the layout makes: its top, the top it returns,
 * and its work (`visits`: every counter of the search; `contourReads`: the
 * contour spans and span-index nodes read alone). */
const lineQueries: Array<{ topYPt: number; resultYPt: number; hinted: boolean; visits: number; indexWork: number; contourReads: number }> = [];
/** `on`: a clearing break's search runs without its cleared edges, so it
 * tests every candidate (the search the refusal cover must never cost
 * more than a constant times). */
const everyCandidate = vi.hoisted(() => ({ on: false }));
vi.mock('./layout/float-wrap.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/float-wrap.js')>();
  return {
    ...actual,
    computePreparedLineFloatWindow: (
      ...args: Parameters<typeof actual.computePreparedLineFloatWindow>
    ) => {
      const hints = args[11];
      if (everyCandidate.on && hints) {
        args[11] = { ...(hints.edgeXPts ? { edgeXPts: hints.edgeXPts } : {}),
          ...(hints.stopYPt === undefined ? {} : { stopYPt: hints.stopYPt }) };
      }
      const { window, diagnostics } = actual.computePreparedLineFloatWindowWithDiagnostics(...args);
      lineQueries.push({
        topYPt: args[0], resultYPt: window.topY, hinted: args[11] !== undefined,
        // The search's work, from independent counters: objects read,
        // contour reads, cover operations and schedule index work.
        visits: diagnostics.activeFloatVisitCount + diagnostics.contourReadCount
          + diagnostics.coverHeapOperationCount + diagnostics.coverSortComparisonCount + diagnostics.coverPassCount
          + diagnostics.coverTreeOperationCount + diagnostics.scheduleOperationCount,
        indexWork: diagnostics.scheduleOperationCount + diagnostics.coverTreeOperationCount,
        contourReads: diagnostics.contourReadCount,
      });
      return window;
    },
  };
});

// ECMA-376 §17.3.3.1 br@clear through the parser and the production
// paragraph layout: a 96 x 96 pt square-wrapped picture at the left margin,
// anchored in a paragraph of exact 24 pt lines, with "A", a break and "B".
// The line after the break starts 24 pt down, or below the picture when the
// break clears it.

const EMU = 12700;
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x44, 0x41, 0x54, 0x08, 0xd7, 0x63, 0xf8, 0xcf, 0xc0, 0xf0,
  0x1f, 0x00, 0x05, 0x00, 0x01, 0xff, 0x89, 0x99, 0x3d, 0x1d, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45,
  0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
]);

const encoder = new TextEncoder();
const xml = (body: string) => encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${body}`);

interface Placement {
  /** Picture offset from the left margin (pt). */
  readonly offsetPt?: number;
  /** Extra paragraph properties (indents, direction). */
  readonly pPr?: string;
  /** The wrap element (default: square on both sides). */
  readonly wrap?: string;
  /** Picture height (pt). */
  readonly heightPt?: number;
  /** Picture width (pt). */
  readonly widthPt?: number;
  /** Text before and after the break (default "A" and "B"). */
  readonly before?: string;
  readonly after?: string;
  /** Further anchor runs before "A". */
  readonly extra?: string;
  /** The exact line height (pt; default 24). */
  readonly linePt?: number;
  /** The bottom page margin (pt; default 72). */
  readonly bottomPt?: number;
}

function docx(
  clear: string | null,
  { offsetPt = 0, pPr = '', wrap = '<wp:wrapSquare wrapText="bothSides"/>', heightPt = 96, widthPt = 96, extra = '',
    before = 'A', after = 'B', linePt = 24, bottomPt = 72 }: Placement = {},
): Uint8Array {
  const size = widthPt * EMU;
  const height = heightPt * EMU;
  const picture = '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
    + 'relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${offsetPt * EMU}</wp:posOffset></wp:positionH>`
    + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    + `<wp:extent cx="${size}" cy="${height}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + `${wrap}<wp:docPr id="1" name="Picture 1"/>`
    + `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/>`
    + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
    + `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${size}" cy="${height}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
    + '</wp:anchor></w:drawing></w:r>';
  const brk = clear === null ? '<w:br/>' : `<w:br w:type="textWrapping" w:clear="${clear}"/>`;
  const document = `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}">`
    + `<w:body><w:p><w:pPr>${pPr}<w:spacing w:before="0" w:after="0" w:line="${linePt * 20}" w:lineRule="exact"/></w:pPr>`
    + `${picture}${extra}<w:r><w:t>${before}</w:t></w:r><w:r>${brk}<w:t>${after}</w:t></w:r></w:p>`
    + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
    + `<w:pgMar w:top="1440" w:right="1440" w:bottom="${bottomPt * 20}" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`
    + '</w:sectPr></w:body></w:document>';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  return storeZip(new Map([
    ['[Content_Types].xml', xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '</Types>')],
    ['_rels/.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rIdImg" Type="${rel}/image" Target="media/p.png"/></Relationships>`)],
    ['word/document.xml', xml(document)],
    ['word/media/p.png', PNG],
  ]));
}

function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'normal',
    measureText: (text: string) => {
      const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...text].length * px * 0.5,
        fontBoundingBoxAscent: px * 0.8,
        fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8,
        actualBoundingBoxDescent: px * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

function layoutPages(clear: string | null, placement?: Placement) {
  const archive = new DocxArchive(docx(clear, placement));
  let model: DocxDocumentModel;
  try {
    model = normalizeInternalDocumentModel(
      JSON.parse(new TextDecoder().decode(archive.parse())),
    ).document;
  } finally {
    archive.free();
  }
  return layoutDocument(
    model,
    createLayoutServices(model, { measureContext: measureContext() }),
    { currentDateMs: 0 },
  ).pages;
}

function layoutParagraph(clear: string | null, placement?: Placement) {
  const paragraph = layoutPages(clear, placement)[0]!.layers.body.find((node) => node.kind === 'paragraph');
  if (paragraph?.kind !== 'paragraph') throw new Error('no paragraph');
  return paragraph;
}

/** Top and start of each line of the paragraph, relative to its first line. */
function lines(clear: string | null): Array<readonly [number, number]> {
  const { lines: placed } = layoutParagraph(clear);
  const first = placed[0]!.bounds;
  return placed.map(({ bounds }) => [bounds.yPt - first.yPt, bounds.xPt - 72] as const);
}

/** Each text piece's baseline and start/end from the left margin. */
function texts(clear: string, placement: Placement): Record<string, readonly [number, number, number]> {
  const pieces: Record<string, readonly [number, number, number]> = {};
  for (const line of layoutParagraph(clear, placement).lines) {
    for (const piece of line.placements) {
      if (piece.kind !== 'text') continue;
      const advance = piece.clusters.reduce((sum, cluster) => sum + cluster.advancePt, 0);
      pieces[piece.text] = [piece.origin.yPt, piece.origin.xPt - 72, piece.origin.xPt + advance - 72];
    }
  }
  return pieces;
}

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

describe('w:br w:clear beside a left float', () => {
  it.each([
    [null, 24, 96],
    ['none', 24, 96],
    ['right', 24, 96],
    ['left', 96, 0],
    ['all', 96, 0],
  ] as const)('clear=%s puts the second line at %i pt, %i pt in', (clear, top, start) => {
    const placed = lines(clear);
    expect(placed).toHaveLength(2);
    expect(placed[0]![1]).toBeCloseTo(96, 1);
    expect(placed[1]![0]).toBeCloseTo(top, 1);
    expect(placed[1]![1]).toBeCloseTo(start, 1);
  });
});

describe('float queries without a clearing break', () => {
  // Only a clearing break's search carries sweep hints, and only a hinted
  // query reads the active-object view (float-wrap activeFloats); every
  // other query runs the ordinary search over the whole preparation.
  it.each([[null, false], ['none', false], ['all', true]] as const)(
    'clear=%s: hinted queries %s', (clear, hinted) => {
      lineQueries.length = 0;
      lines(clear);
      expect(lineQueries.length).toBeGreaterThan(0);
      expect(lineQueries.some((query) => query.hinted)).toBe(hinted);
    },
  );
});

describe('w:br w:clear on a hanging first line', () => {
  // A 40 pt hanging indent: the first line starts at the margin. The picture
  // stands 20 pt into it, so "A" takes the 20 pt region before the picture
  // and the break has no object on its start side (§17.18.3: the text
  // continues in the next region of the same line).
  const hanging = '<w:ind w:start="800" w:hanging="800"/>';
  it('clear=left continues after the picture on the same line, left to right', () => {
    const { A: a, B: b } = texts('left', { offsetPt: 20, pPr: hanging });
    expect(a![1]).toBeCloseTo(0, 1);
    expect(b![0]).toBeCloseTo(a![0], 1);
    expect(b![1]).toBeCloseTo(116, 1);
  });

  it('clear=right continues before the picture on the same line, right to left', () => {
    // The mirror: the picture 20 pt from the right margin (468 pt text width).
    const { A: a, B: b } = texts('right', { offsetPt: 468 - 20 - 96, pPr: `<w:bidi/>${hanging}` });
    expect(a![2]).toBeCloseTo(468, 1);
    expect(b![0]).toBeCloseTo(a![0], 1);
    expect(b![2]).toBeLessThanOrEqual(468 - 20 - 96 + 1e-6);
  });
});

describe('w:br w:clear beside an object without width', () => {
  // A 5 pt picture 100 pt in, from the paragraph's top (72) to 120, and a
  // square-wrapped DrawingML line at the same x, of no width, from 72 to
  // 192. A line window does not count an interval without width, so the
  // line keeps no text out: clear=all restarts below the picture, at 120,
  // as it does without the line.
  const line = anchoredRectangle(172, 72, 0, 120).replace('prst="rect"', 'prst="line"').replace('id="1"', 'id="9"');
  it.each([['without', ''], ['with', line]] as const)('clear=all restarts at 120 %s the line', (_, extra) => {
    const placed = layoutParagraph('all', { offsetPt: 100, widthPt: 5, heightPt: 48, extra }).lines
      .map((placedLine) => [placedLine.bounds.yPt, placedLine.placements
        .flatMap((piece) => piece.kind === 'text' ? [piece.text] : []).join('')] as const);
    expect(placed.find(([, text]) => text === 'B')?.[0]).toBeCloseTo(120, 1);
  });
});

describe('w:br w:clear beside overlapping pictures', () => {
  // A 5 pt picture from the paragraph's top (72) to 692, at the margin or
  // 100 pt in, and 80 to 640 more at the same x from 96, each 0.8 pt
  // taller than the last. The picture to 692 blocks the full-width line the
  // clear needs all along, so the clear's search goes to its bottom without
  // stepping through the end of every overlapping picture: the work grows
  // linearly with them.
  const stacked = (count: number, offsetPt: number, wrap = '<wp:wrapSquare wrapText="bothSides"/>',
    topPt = 96, widthPt = 5, heightPt?: number, firstId = 2) => Array.from({ length: count }, (_, index) => {
    const height = heightPt ?? 1 + 0.8 * index;
    return '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
      + `relativeHeight="${251659265 + index}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
      + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${offsetPt * EMU}</wp:posOffset></wp:positionH>`
      + `<wp:positionV relativeFrom="page"><wp:posOffset>${topPt * EMU}</wp:posOffset></wp:positionV>`
      + `<wp:extent cx="${widthPt * EMU}" cy="${Math.round(height * EMU)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
      + `${wrap}<wp:docPr id="${index + firstId}" name="Picture ${index + firstId}"/>`
      + `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${index + firstId}" name="p.png"/>`
      + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
      + `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthPt * EMU}" cy="${Math.round(height * EMU)}"/></a:xfrm>`
      + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
      + '</wp:anchor></w:drawing></w:r>';
  }).join('');
  // A tight-wrapped 5 pt rectangle: 470 pt from the margin, outside the
  // 468 pt text band, from 96 to 706 (its contour takes no line step of the
  // band, so it does not keep the search from the bottom), or 105 pt in,
  // inside the band, from 660 to 686 (late: the search goes to the last
  // event before it and steps through it down the line grid, to 696).
  const tightRect = (xPt: number, yPt: number, heightPt: number) =>
    '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
    + 'relativeHeight="251659000" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${xPt * EMU}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="page"><wp:posOffset>${yPt * EMU}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${5 * EMU}" cy="${heightPt * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/>'
    + '<wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/>'
    + '<wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight><wp:docPr id="9999" name="Tight"/>'
    + `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="9999" name="p.png"/>`
    + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
    + `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${5 * EMU}" cy="${heightPt * EMU}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
    + '</wp:anchor></w:drawing></w:r>';
  const tights = { none: '', outside: tightRect(470, 96, 610), late: tightRect(105, 660, 26) } as const;
  // The picture to 692 square, or through- or tight-wrapped (a rectangular
  // contour, which refuses the line by itself as the rectangle does; a
  // tight one steps the line to 696), with the stack beside it or 470 pt
  // from the margin, outside the band: the search reads only the objects
  // its band can meet, so that stack adds no candidates.
  const contourWrap = (element: string) => `<wp:${element} wrapText="bothSides"><wp:wrapPolygon edited="0">`
    + '<wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/>'
    + `<wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:${element}>`;
  const through = contourWrap('wrapThrough');
  it.each([
    [0, 'square', 0, 'none', 692], [100, 'square', 100, 'none', 692], [0, 'square', 0, 'outside', 692],
    [100, 'square', 100, 'late', 696], [100, 'through', 470, 'none', 692], [100, 'square', 470, 'none', 692],
    [100, 'through', 100, 'none', 692], [100, 'tight', 100, 'none', 696], [100, 'tight', 470, 'none', 696],
  ] as const)(
    'restarts clear=all with work linear in the pictures, %i pt in (%s), stack %i pt in (tight: %s) at %i',
    (offsetPt, wrap, stackPt, tight, restartPt) => {
    const visits = [80, 160, 320, 640].map((count) => {
      lineQueries.length = 0;
      const placed = layoutParagraph('all', {
        offsetPt, widthPt: 5, heightPt: 620, extra: stacked(count, stackPt) + tights[tight],
        ...(wrap === 'square' ? {} : { wrap: wrap === 'through' ? through : contourWrap('wrapTight') }),
      }).lines
        .map((line) => [line.bounds.yPt, line.placements
          .flatMap((piece) => piece.kind === 'text' ? [piece.text] : []).join('')] as const);
      expect(placed.find(([, text]) => text === 'B')?.[0], `${count}`).toBeCloseTo(restartPt, 1);
      return lineQueries.reduce((sum, query) => sum + query.visits, 0);
    });
    expect(visits[1]! / visits[0]!).toBeLessThan(2.5);
    expect(visits[2]! / visits[1]!).toBeLessThan(2.5);
    expect(visits[3]! / visits[2]!).toBeLessThan(2.5);
  }, 20_000);

  // The through-wrapped picture to 692, 100 pt in, keeps the full-width
  // line out all along, and the stack stands 464 pt in from 90,
  // through-wrapped with an L-shaped contour: a bar across its top
  // hundredth, then a column beyond the 468 pt band. The rectangles overlap
  // the band all the way down, the contours only at their top. The search
  // tests no top that one object refuses alone, so it goes to 692 whatever
  // objects its bands meet on the way, in O(n log n) work.
  const leftBand = '<wp:wrapThrough wrapText="bothSides"><wp:wrapPolygon edited="0">'
    + '<wp:start x="0" y="0"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="21600" y="21600"/>'
    + '<wp:lineTo x="18000" y="21600"/><wp:lineTo x="18000" y="216"/><wp:lineTo x="0" y="216"/>'
    + '<wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapThrough>';
  it('restarts clear=all below a through contour beside contours that left the band, with linear work', () => {
    const visits = [80, 160, 320, 640].map((count) => {
      lineQueries.length = 0;
      const placed = layoutParagraph('all', {
        offsetPt: 100, widthPt: 5, heightPt: 620, wrap: through, extra: stacked(count, 464, leftBand, 90),
      }).lines.map((line) => [line.bounds.yPt, line.placements
        .flatMap((piece) => piece.kind === 'text' ? [piece.text] : []).join('')] as const);
      expect(placed.find(([, text]) => text === 'B')?.[0], `${count}`).toBeCloseTo(692, 1);
      return lineQueries.reduce((sum, query) => sum + query.visits, 0);
    });
    expect(visits[1]! / visits[0]!).toBeLessThan(2.5);
    expect(visits[2]! / visits[1]!).toBeLessThan(2.5);
    expect(visits[3]! / visits[2]!).toBeLessThan(2.5);
    // O((n + E) log (n + E)) over the layout's queries: 641 pictures with
    // six contour points each.
    expect(visits[3]!).toBeLessThan(8 * 641 * 7 * Math.log2(641 * 7 + 2));
  }, 20_000);
});

describe('w:br w:clear after a region the text skipped', () => {
  // A 50 pt picture 30 pt from the start margin leaves a 30 pt region
  // before it, too narrow for the first word: the word goes after the
  // picture. That is a later region of the line (§17.18.3), so a clear of
  // the start side is the ordinary break there, whatever the text filled.
  const word = (letter: string) => letter.repeat(16);
  const breakTop = (clear: string | null, rtl: boolean) => {
    const placed = layoutParagraph(clear, {
      offsetPt: rtl ? 468 - 30 - 50 : 30, widthPt: 50, pPr: rtl ? '<w:bidi/>' : '',
      before: word('A'), after: word('B'),
    }).lines.map((line) => [line.bounds.yPt, line.placements
      .flatMap((piece) => piece.kind === 'text' ? [piece.text] : []).join('')] as const);
    return placed.find(([, text]) => text.includes('B'))![0];
  };
  it.each([[false, 'left'], [true, 'right']] as const)('rtl=%s, clear=%s is the ordinary break', (rtl, clear) => {
    expect(breakTop(clear, rtl)).toBeCloseTo(breakTop(null, rtl), 1);
    expect(breakTop(null, rtl)).toBeCloseTo(96, 1);
  });
});

describe('w:br w:clear beside a sloped through contour', () => {
  // A through-wrapped triangle 48 pt outside the text margin: its sloped
  // edge leaves the text band 48 pt below the break line, between two of
  // the contour's vertices. The first line the clear admits starts there.
  const through = (points: ReadonlyArray<readonly [number, number]>) =>
    '<wp:wrapThrough wrapText="bothSides"><wp:wrapPolygon edited="1">'
    + points.map(([x, y], index) => `<wp:${index === 0 ? 'start' : 'lineTo'} x="${x}" y="${y}"/>`).join('')
    + '</wp:wrapPolygon></wp:wrapThrough>';
  it.each(['all', 'left'])('clear=%s restarts where the edge leaves the band, left to right', (clear) => {
    const { A: a, B: b } = texts(clear, {
      offsetPt: -48, wrap: through([[0, 0], [21600, 0], [0, 21600], [0, 0]]),
    });
    expect(b![0] - a![0]).toBeCloseTo(48, 1);
    expect(b![1]).toBeCloseTo(0, 1);
  });

  it.each(['all', 'right'])('clear=%s restarts where the edge leaves the band, right to left', (clear) => {
    const { A: a, B: b } = texts(clear, {
      offsetPt: 468 - 48, pPr: '<w:bidi/>', wrap: through([[0, 0], [21600, 0], [21600, 21600], [0, 0]]),
    });
    expect(b![0] - a![0]).toBeCloseTo(48, 1);
    expect(b![2]).toBeCloseTo(468, 1);
  });
});

describe('w:br w:clear beside a picture that runs past the page', () => {
  it('moves the text after clear=all on to the next page', () => {
    // A 700 pt picture from the paragraph's top: every line left on the
    // page is interrupted, so the restart line does not fit the page.
    const pages = layoutPages('all', { heightPt: 700 });
    const text = (page: (typeof pages)[number] | undefined) => (page?.layers.body ?? [])
      .flatMap((node) => node.kind === 'paragraph' ? node.lines : [])
      .flatMap((line) => line.placements)
      .flatMap((piece) => piece.kind === 'text' ? [piece.text] : []);
    expect(text(pages[0])).toEqual(['A']);
    expect(text(pages[1])).toEqual(['B']);
    // B starts the next page's body (its 72 pt top margin).
    const first = pages[1]!.layers.body.find((node) => node.kind === 'paragraph');
    expect(first?.kind === 'paragraph' ? first.lines[0]!.bounds.yPt : null).toBeCloseTo(72, 1);
  });
});

describe('w:br w:clear at the end of the body', () => {
  // Letter page, 1 in margins: the body ends at 720 pt. A picture from the
  // paragraph's top (72) down to that end interrupts every line, and 10 to
  // 80 full-width pictures fill the bottom margin below it. The line
  // after clear=all reaches the body's end: B moves to the next page, and no
  // line query looks below 720 pt.
  const bottomMargin = (count: number, offsetPt = 0) => Array.from({ length: count }, (_, index) => {
    const height = 72 / count;
    const width = 468 - offsetPt;
    return '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
      + `relativeHeight="${251659265 + index}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
      + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${offsetPt * EMU}</wp:posOffset></wp:positionH>`
      + `<wp:positionV relativeFrom="page"><wp:posOffset>${Math.round((720 + index * height) * EMU)}</wp:posOffset></wp:positionV>`
      + `<wp:extent cx="${width * EMU}" cy="${Math.round(height * EMU)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
      + `<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${index + 2}" name="Picture ${index + 2}"/>`
      + `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${index + 2}" name="p.png"/>`
      + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
      + `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${width * EMU}" cy="${Math.round(height * EMU)}"/></a:xfrm>`
      + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
      + '</wp:anchor></w:drawing></w:r>';
  }).join('');
  it('restarts clear=left on its own baseline only, never below the body', () => {
    // The picture stands 40 pt from the margin and leaves a 3 pt region on
    // its right, too narrow for B: clear=left (no object on its start side)
    // continues in that region of the break's line (§17.18.3), finds no
    // room there and B takes the next line, as after a plain break. The
    // same-line restart reads only the break's baseline: no query returns a
    // top below the body's end (candidate tops strictly increase up to it).
    for (const count of [10, 20, 40, 80]) {
      for (const clear of [null, 'left'] as const) {
        lineQueries.length = 0;
        const pages = layoutPages(clear, {
          offsetPt: 40, widthPt: 425, heightPt: 648, extra: bottomMargin(count, 40),
        });
        const placed = pages[0]!.layers.body
          .flatMap((node) => node.kind === 'paragraph' ? node.lines : [])
          .map((line) => [line.bounds.yPt, line.placements
            .flatMap((piece) => piece.kind === 'text' ? [piece.text] : []).join('')] as const);
        expect(placed, `${clear} ${count}`).toEqual([[72, 'A'], [96, 'B']]);
        expect(Math.max(...lineQueries.map(({ resultYPt }) => resultYPt)), `${clear} ${count}`)
          .toBeLessThanOrEqual(720);
      }
    }
  }, 20_000);

  it('stops the clear at 720 pt and moves B to the next page', () => {
    for (const count of [10, 20, 40, 80]) {
      lineQueries.length = 0;
      const pages = layoutPages('all', { heightPt: 648, extra: bottomMargin(count) });
      const text = (page: (typeof pages)[number] | undefined) => (page?.layers.body ?? [])
        .flatMap((node) => node.kind === 'paragraph' ? node.lines : [])
        .flatMap((line) => line.placements)
        .flatMap((piece) => piece.kind === 'text' ? [piece.text] : []);
      expect(text(pages[0]), `${count}`).toEqual(['A']);
      expect(text(pages[1]), `${count}`).toEqual(['B']);
      const first = pages[1]!.layers.body.find((node) => node.kind === 'paragraph');
      expect(first?.kind === 'paragraph' ? first.lines[0]!.bounds.yPt : null).toBeCloseTo(72, 1);
      // A query's candidate tops strictly increase up to the top it
      // returns, so no query returning at most 720 tested a top below it.
      expect(lineQueries.length, `${count}`).toBeGreaterThan(0);
      expect(Math.max(...lineQueries.map(({ resultYPt }) => resultYPt)), `${count}`).toBeLessThanOrEqual(720);
      expect(lineQueries.some(({ resultYPt }) => resultYPt === 720), `${count}`).toBe(true);
    }
  }, 20_000);
});

describe('w:br w:clear above contours its line does not reach', () => {
  // Exact 240 pt lines. A 10 pt square-wrapped picture at the margin from
  // the paragraph's top (72) to 330 (or to 700), and eight through-wrapped
  // pictures from 620 to 684, 48 pt apart, each with a zigzag contour down
  // its right edge (up to the parser limit of 256 points). The line
  // band is 240 pt high, so each slab of a zigzag projects many of its spans.
  //
  // To 330: clear=all restarts at 330, where the band ends at 570 and no
  // zigzag can matter. The search reads none of them: its work does not
  // grow with the segments. To 400: every band from 400 meets the zigzags,
  // so the line restarts on the next page.
  //
  // The cost criterion, for n pictures with E contour points in all: the
  // search with cleared edges does, besides what the search that tests
  // every candidate does, O((n + E) log (n + E)) work (`withinCost`).
  const COVER_COST_C = 8;
  const withinCost = (covered: number, every: number, pictures: number, segments: number): void => {
    const size = pictures * (segments + 5);
    expect((covered - every) / (size * Math.log2(size + 2)), `${pictures} x ${segments}`).toBeLessThanOrEqual(COVER_COST_C);
  };
  const zigzag = (segments: number) => '<wp:wrapThrough wrapText="bothSides"><wp:wrapPolygon edited="1"><wp:start x="0" y="0"/>'
    + Array.from({ length: segments + 1 }, (_, index) =>
      `<wp:lineTo x="${index % 2 === 0 ? 16200 : 21600}" y="${Math.round(index * 21600 / segments)}"/>`).join('')
    + '<wp:lineTo x="0" y="21600"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapThrough>';
  const picture = (index: number, wrap: string, leftPt: number, topPt: number, heightPt: number) =>
    '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
    + `relativeHeight="${251659265 + index}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${leftPt * EMU}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="page"><wp:posOffset>${topPt * EMU}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${40 * EMU}" cy="${heightPt * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + `${wrap}<wp:docPr id="${index + 2}" name="Picture ${index + 2}"/>`
    + `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${index + 2}" name="p.png"/>`
    + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
    + `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${40 * EMU}" cy="${heightPt * EMU}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
    + '</wp:anchor></w:drawing></w:r>';
  const stackedZigzags = (segments: number) =>
    Array.from({ length: 8 }, (_, index) => picture(index, zigzag(segments), 48 * (index + 1), 620, 64)).join('');
  const restart = (segments: number, heightPt: number, every: boolean, bottomPt = 72, extra = stackedZigzags(segments)) => {
    everyCandidate.on = every;
    lineQueries.length = 0;
    try {
      const placed = layoutPages('all', { widthPt: 10, heightPt, linePt: 240, bottomPt, extra })
        .map((page) => page.layers.body.flatMap((node) => node.kind === 'paragraph' ? node.lines : []));
      const page = placed.findIndex((lines) => lines.some((candidate) =>
        candidate.placements.some((piece) => piece.kind === 'text' && piece.text === 'B')));
      const line = placed[page]?.find((candidate) => candidate.placements.some((piece) => piece.kind === 'text' && piece.text === 'B'));
      const hinted = lineQueries.filter((query) => query.hinted);
      return {
        page,
        yPt: line?.bounds.yPt,
        visits: hinted.reduce((sum, query) => sum + query.visits, 0),
        walkWork: hinted.reduce((sum, query) => sum + query.visits - query.indexWork, 0),
        contourReads: hinted.reduce((sum, query) => sum + query.contourReads, 0),
      };
    } finally {
      everyCandidate.on = false;
    }
  };

  it('reads no contour that a topAndBottom picture and the body end keep the line from', () => {
    // The body ends at 313. A topAndBottom picture from 314 to 800 and 8
    // zigzags from 315 to 379 stand below it: every band the search can
    // test before the body's end meets the topAndBottom picture, where a
    // line test ends without reading a contour. The search with a cover
    // reads none either, and B starts the next page in both.
    for (const segments of [16, 32, 64, 128, 252]) {
      const extra = picture(9997, '<wp:wrapTopAndBottom/>', 0, 314, 486)
        + Array.from({ length: 8 }, (_, index) => picture(index, zigzag(segments), 30 + index % 90, 315, 64)).join('');
      const covered = restart(segments, 100, false, 479, extra);
      const every = restart(segments, 100, true, 479, extra);
      expect([covered.page, covered.yPt], `${segments}`).toEqual([1, 72]);
      expect([every.page, every.yPt], `${segments}`).toEqual([1, 72]);
      expect(every.contourReads, `${segments}`).toBe(0);
      expect(covered.contourReads, `${segments}`).toBe(0);
      withinCost(covered.visits, every.visits, 9, segments);
    }
  }, 20_000);

  it('projects no contour below the line that fits', () => {
    const runs = [16, 32, 64, 128].map((segments) => {
      const covered = restart(segments, 258, false);
      const every = restart(segments, 258, true);
      expect(covered.yPt, `${segments}`).toBeCloseTo(330, 1);
      expect(every.yPt, `${segments}`).toBeCloseTo(330, 1);
      withinCost(covered.visits, every.visits, 9, segments);
      expect(covered.contourReads, `${segments}`).toBe(0);
      return covered.walkWork;
    });
    expect(runs[1]).toBe(runs[0]);
    expect(runs[2]).toBe(runs[0]);
    expect(runs[3]).toBe(runs[0]);
    expect(runs[0]!).toBeLessThan(64);
  }, 20_000);

  it('stays within the cost criterion where every band meets them', () => {
    for (const segments of [4, 8, 16, 32]) {
      const covered = restart(segments, 328, false);
      const every = restart(segments, 328, true);
      expect(covered.yPt, `${segments}`).toBeDefined();
      expect(covered.yPt, `${segments}`).toBe(every.yPt);
      withinCost(covered.visits, every.visits, 9, segments);
    }
  }, 20_000);
});
