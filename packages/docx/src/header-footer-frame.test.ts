import { describe, expect, it, vi } from 'vitest';
import { Canvas } from 'skia-canvas';
import { paintTableLayout } from './paint/canvas-table.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { PaintNode } from './layout/types.js';
import type {
  BodyElement,
  DocParagraph,
  DocxDocumentModel,
  DocxTextRun,
  FramePr,
  SectionProps,
} from './types';

// ECMA-376 §17.3.1.11 text frames in header/footer stories. A frame paragraph
// is positioned relative to its anchors and occupies no ordinary story flow;
// the following non-frame paragraph wraps around it. Word's classic footer page
// number is exactly this shape: `framePr wrap="around" vAnchor="text"
// hAnchor="margin" xAlign="right"` followed by an empty paragraph.
//
// Stub metrics: glyph advance = charCount × fontPx, font box = 0.8/0.2 em.

// Table fragments taken, observed as nested-whole-table-work.test.ts observes
// table work: a passthrough around the table layout engine, which every
// materialized fragment calls once. Every call still runs the real layout.
const tableWork = vi.hoisted(() => ({ layouts: 0 }));
vi.mock('./layout/table.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/table.js')>();
  return {
    ...actual,
    layoutTable: (...args: Parameters<typeof actual.layoutTable>) => {
      tableWork.layouts += 1;
      return actual.layoutTable(...args);
    },
  };
});

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8,
        fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8,
        actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, textAlign: 'left' as CanvasTextAlign,
    direction: 'ltr' as CanvasDirection,
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

// Page 200×140, margins 20 ⇒ text band x 20..180. Footer bottom edge at 130.
const section: SectionProps = {
  pageWidth: 200, pageHeight: 140,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 10, footerDistance: 10, titlePage: false, evenAndOddHeaders: false,
};

function textRun(text: string, fontSize = 10): BodyElement extends never ? never : DocParagraph['runs'][number] {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  return { type: 'text', ...run } as DocParagraph['runs'][number];
}

function paragraph(text: string, framePr?: FramePr): BodyElement {
  const value: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: text ? [textRun(text)] : [],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
    ...(framePr ? { framePr } : {}),
  };
  return { type: 'paragraph', ...value } as BodyElement;
}

function frame(over: Partial<FramePr> = {}): FramePr {
  return {
    dropCap: 'none', lines: 1, wrap: 'around', hAnchor: 'margin', vAnchor: 'text',
    hRule: 'auto', hSpace: 0, vSpace: 0, xAlign: 'right', y: 0.05, ...over,
  };
}

function layout(footer: BodyElement[], header: BodyElement[] = [], settings?: DocxDocumentModel['settings']) {
  const story = (body: BodyElement[]) => body.length ? { body } : null;
  const model: DocxDocumentModel = {
    body: [paragraph('body')],
    section,
    ...(settings ? { settings } : {}),
    headers: { default: story(header), first: null, even: null },
    footers: { default: story(footer), first: null, even: null },
    footnotes: [],
    endnotes: [],
    fontFamilyClasses: {},
  };
  const services = createLayoutServices(model, { measureContext: makeCtx() });
  return layoutDocument(model, services, { currentDateMs: 0 }).pages[0]!.layers;
}

const textOf = (node: PaintNode): string =>
  node.kind === 'paragraph'
    ? node.lines.flatMap((line) => line.placements)
        .filter((placement) => placement.kind === 'text')
        .map((placement) => placement.text).join('')
    : '';

const paragraphs = (nodes: readonly PaintNode[]) =>
  nodes.filter((node): node is Extract<PaintNode, { kind: 'paragraph' }> =>
    node.kind === 'paragraph');

describe('header/footer text frames (§17.3.1.11)', () => {
  it('positions a text-anchored footer frame beside its anchor without advancing the story', () => {
    const framed = layout([paragraph('12', frame()), paragraph('')]);
    const footer = paragraphs(framed.footer);
    const number = footer.find((node) => textOf(node) === '12')!;
    expect(number.ordinaryFlow).toBe(false);
    // xAlign="right" against the margin band [20, 180]: a 20pt-wide frame.
    expect(number.flowBounds.xPt).toBeCloseTo(160);
    expect(number.flowBounds.widthPt).toBeCloseTo(20);

    // The in-flow fallback stacked the number above the empty anchor line; a
    // positioned frame adds no story advance, so the footer is one line tall
    // and its frame sits on the anchor line (y = 0.05pt below its top).
    const inFlow = layout([paragraph('12'), paragraph('')]);
    const inFlowFooter = paragraphs(inFlow.footer);
    const inFlowNumber = inFlowFooter.find((node) => textOf(node) === '12')!;
    const anchor = footer.find((node) => node !== number)!;
    expect(number.flowBounds.yPt).toBeCloseTo(anchor.flowBounds.yPt + 0.05);
    expect(anchor.flowBounds.yPt).toBeCloseTo(inFlowNumber.flowBounds.yPt + 10);
  });

  it('wraps the anchor paragraph text around a header frame', () => {
    const header = layout([], [paragraph('77', frame({ xAlign: 'left' })), paragraph('abc')]);
    const nodes = paragraphs(header.header);
    const anchor = nodes.find((node) => textOf(node) === 'abc')!;
    const text = anchor.lines[0]!.placements.find((placement) => placement.kind === 'text')!;
    // The 20pt frame at the left margin excludes x 20..40 on the anchor line.
    expect(text.bounds.xPt).toBeGreaterThanOrEqual(40 - 1e-6);
  });

  it('lays out every member of a multi-paragraph header frame group as one frame', () => {
    const shared = frame({ xAlign: 'right' });
    const layers = layout([], [
      paragraph('11', { ...shared }),
      paragraph('22', { ...shared }),
      paragraph('33', { ...shared }),
      paragraph('abc'),
    ]);
    const nodes = paragraphs(layers.header);
    const members = ['11', '22', '33'].map((text) => nodes.find((node) => textOf(node) === text)!);
    for (const member of members) {
      expect(member.ordinaryFlow).toBe(false);
      // xAlign="right" in the margin band [20, 180]: a 20pt-wide frame.
      expect(member.flowBounds.xPt).toBeCloseTo(160);
    }
    // Members stack inside the frame, one 10pt line each.
    expect(members[1]!.flowBounds.yPt).toBeCloseTo(members[0]!.flowBounds.yPt + 10);
    expect(members[2]!.flowBounds.yPt).toBeCloseTo(members[1]!.flowBounds.yPt + 10);
    // The anchor starts at the frame's cursor and wraps beside the frame.
    const anchor = nodes.find((node) => textOf(node) === 'abc')!;
    expect(anchor.ordinaryFlow).toBe(true);
    expect(anchor.flowBounds.yPt).toBeCloseTo(members[0]!.flowBounds.yPt - 0.05);
    // Only the owner registers the group's single wrap exclusion.
    const exclusions = anchor.exclusions.filter((item) => item.id.includes('frame'));
    expect(exclusions.length).toBeLessThanOrEqual(1);
  });

  it('places a page-anchored header frame on the page without moving the header flow', () => {
    // Header flow starts at headerDistance 10; the frame is at page y 5.
    const layers = layout([], [paragraph('77', frame({ vAnchor: 'page', y: 5, xAlign: 'left' })), paragraph('abc')]);
    const nodes = paragraphs(layers.header);
    const framed = nodes.find((node) => textOf(node) === '77')!;
    const anchor = nodes.find((node) => textOf(node) === 'abc')!;
    expect(framed.ordinaryFlow).toBe(false);
    expect(framed.flowBounds.xPt).toBeCloseTo(20);
    expect(framed.flowBounds.yPt).toBeCloseTo(5);
    // The anchor keeps the header's flow top and wraps beside the frame,
    // which covers page y 5..15 on its first line (10..20).
    expect(anchor.flowBounds.yPt).toBeCloseTo(10);
    const text = anchor.lines[0]!.placements.find((placement) => placement.kind === 'text')!;
    expect(text.bounds.xPt).toBeGreaterThanOrEqual(40 - 1e-6);
    // The frame adds no story advance: the body keeps its top margin.
    const body = paragraphs(layers.body).find((node) => textOf(node) === 'body')!;
    expect(body.flowBounds.yPt).toBeCloseTo(20);
  });

  it('keeps a header table pushed below a page-anchored frame on the page', () => {
    // The frame covers page y 5..15 across the band; the table cannot sit
    // beside it, so it starts below it while the band stays at headerDistance.
    const shared = frame({ vAnchor: 'page', y: 5, xAlign: 'right', w: 60 });
    const noBorders = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
    const cell = (text: string) => ({
      content: [paragraph(text)], colSpan: 1, vMerge: null, borders: noBorders,
      background: null, vAlign: 'top', widthPt: 80,
    });
    const table = {
      type: 'table', colWidths: [80, 80],
      rows: [{ cells: [cell('c1'), cell('c2')], rowHeight: null, rowHeightRule: 'auto', isHeader: false }],
      borders: noBorders, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
      jc: 'left', layout: 'fixed',
    } as unknown as BodyElement;
    const layers = layout([], [paragraph('77', shared), table]);
    const framed = paragraphs(layers.header).find((node) => textOf(node) === '77')!;
    expect(framed.flowBounds.yPt).toBeCloseTo(5);
    const placed = layers.header.find((node) => node.kind === 'table')!;
    expect(placed.flowBounds.yPt).toBeGreaterThanOrEqual(15 - 1e-6);
  });

  it('places a margin-anchored header frame from the top margin', () => {
    const nodes = paragraphs(layout([], [paragraph('77', frame({ vAnchor: 'margin', y: 3 })), paragraph('')]).header);
    // Margin band top = marginTop 20.
    expect(nodes.find((node) => textOf(node) === '77')!.flowBounds.yPt).toBeCloseTo(23);
  });

  // WORD_FOOTER_PAGE_FRAME_FIXED_BAND. Footer edge 130; the one-line anchor
  // sits at 120..130 when nothing displaces it.
  const footerFrame = (over: Partial<FramePr>, anchor = 'ab') => {
    const nodes = paragraphs(layout([paragraph('12', frame({ xAlign: 'left', ...over })), paragraph(anchor)]).footer);
    return {
      framed: nodes.find((node) => textOf(node) === '12')!,
      anchor: nodes.find((node) => textOf(node) === anchor)!,
    };
  };

  it('places page- and margin-anchored footer frames on the page', () => {
    const page = footerFrame({ vAnchor: 'page', y: 100 });
    expect(page.framed.ordinaryFlow).toBe(false);
    expect(page.framed.flowBounds.yPt).toBeCloseTo(100);
    expect(page.anchor.flowBounds.yPt).toBeCloseTo(120);
    // Margin band top = marginTop 20.
    expect(footerFrame({ vAnchor: 'margin', y: 3 }).framed.flowBounds.yPt).toBeCloseTo(23);
  });

  it('pushes footer text a notBeside frame covers below it without moving the band', () => {
    for (const y of [112, 115, 118, 120, 121, 125]) {
      const { framed, anchor } = footerFrame({ vAnchor: 'page', y, wrap: 'notBeside' });
      expect(framed.flowBounds.yPt).toBeCloseTo(y);
      // The band is the unwrapped footer's: the anchor line moves to the
      // frame bottom (one 10pt line below the frame's) and may extend below
      // the footer edge.
      const top = (node: typeof anchor) =>
        node.lines[0]!.placements.find((placement) => placement.kind === 'text')!.bounds.yPt;
      expect(top(anchor)).toBeCloseTo(top(framed) + 10);
    }
  });

  it('keeps footer text beside an around frame and under a none frame', () => {
    for (const wrap of ['around', 'none'] as const) {
      for (const y of [115, 120]) {
        const { anchor } = footerFrame({ vAnchor: 'page', y, wrap });
        const top = anchor.lines[0]!.placements.find((placement) => placement.kind === 'text')!.bounds.yPt;
        const free = footerFrame({ vAnchor: 'page', y: 60, wrap }).anchor;
        expect(top).toBeCloseTo(free.lines[0]!.placements.find((placement) => placement.kind === 'text')!.bounds.yPt);
      }
    }
  });

  it('lets a margin-anchored footer frame extend into the bottom margin', () => {
    // Margin box 20..120; the frame at 20 + 103 ends at 133, inside the page.
    expect(footerFrame({ vAnchor: 'margin', y: 103 }).framed.flowBounds.yPt).toBeCloseTo(123);
  });

  it('keeps the body reserve of a footer whose frame pushes its text', () => {
    const layers = layout([paragraph('12', frame({ vAnchor: 'page', y: 112, wrap: 'notBeside' })), paragraph('')]);
    const body = paragraphs(layers.body).find((node) => textOf(node) === 'body')!;
    expect(body.flowBounds.yPt).toBeCloseTo(20);
  });

  it('keeps page-anchored drop caps of a story in ordinary flow', () => {
    const footer = paragraphs(layout([paragraph('12', frame({ vAnchor: 'page', dropCap: 'drop' })), paragraph('x')]).footer);
    expect(footer.find((node) => textOf(node) === '12')!.ordinaryFlow).toBe(true);
  });
});

describe('aligned page and margin frames in a footer (§17.3.1.11)', () => {
  // The footer story keeps its physical page (140pt, margins 20) although its
  // flow is unbounded, so a yAlign frame resolves exactly as in a header.
  it.each([
    ['page', 'bottom', 130],
    ['page', 'center', 65],
    ['margin', 'bottom', 110],
  ] as const)('places a %s-anchored yAlign=%s frame at %dpt', (vAnchor, yAlign, yPt) => {
    const framed = (nodes: readonly PaintNode[]) =>
      paragraphs(nodes).find((node) => textOf(node) === '12')!.flowBounds.yPt;
    const make = () => [paragraph('12', frame({ vAnchor, yAlign, xAlign: 'left' })), paragraph('ab')];
    expect(framed(layout(make()).footer)).toBeCloseTo(yPt);
    expect(framed(layout([], make()).header)).toBeCloseTo(yPt);
  });
});

// ECMA-376 §17.10 sets no limit on a header or footer's extent (#2436). Page
// 140pt, margins 20, distances 10, 10pt lines: the body area is 20..120 and
// a header of N lines ends at 10 + 10N. Public specimen docx-095 holds the
// same cases at A4 size in compatibility mode 15, which these cases set
// (word-header-footer-displayed-extent: 40% shown, the whole story reserved).
const mode15: DocxDocumentModel['settings'] = { compatibilityMode: 15 };
describe('headers and footers taller than the body area', () => {
  function pagesWith(headerLines: number, footerLines: number, spaceAfter = 0, settings: DocxDocumentModel['settings'] = mode15) {
    const lines = (prefix: string, count: number) =>
      Array.from({ length: count }, (_, index) => ({ ...paragraph(`${prefix}${index + 1}`), spaceAfter }) as BodyElement);
    const story = (body: BodyElement[]) => body.length ? { body } : null;
    const model: DocxDocumentModel = {
      body: [paragraph('b1'), paragraph('b2'), paragraph('b3')],
      section,
      ...(settings ? { settings } : {}),
      headers: { default: story(lines('h', headerLines)), first: null, even: null },
      footers: { default: story(lines('f', footerLines)), first: null, even: null },
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    const services = createLayoutServices(model, { measureContext: makeCtx() });
    return layoutDocument(model, services, { currentDateMs: 0 }).pages;
  }
  const bodyTops = (pages: ReturnType<typeof pagesWith>) =>
    pages.map((page) => paragraphs(page.layers.body).map((node) => [textOf(node), node.flowBounds.yPt]));

  it('places one body line per page at the header bottom when the header fills the body area', () => {
    // 11 lines end at 120, the body bottom; 12 lines end below it.
    for (const [lines, top] of [[11, 120], [12, 130]] as const) {
      expect(bodyTops(pagesWith(lines, 0))).toEqual([[['b1', top]], [['b2', top]], [['b3', top]]]);
    }
  });

  it('puts the body below a header taller than the page and shows only the lines within 40% of the page height', () => {
    const pages = pagesWith(20, 0);
    expect(bodyTops(pages)).toEqual([[['b1', 140]], [['b2', 140]], [['b3', 140]]]);
    // 40% of 140pt is 56pt: five 10pt lines (50pt) fit, a sixth does not.
    const header = paragraphs(pages[0]!.layers.header);
    expect(header.map(textOf)).toEqual(['h1', 'h2', 'h3', 'h4', 'h5']);
    expect(header.at(-1)!.flowBounds.yPt).toBeCloseTo(50);
  });

  it('shows the first lines of a tall footer within 40% of the page height, ending at the footer distance', () => {
    const footer = paragraphs(pagesWith(0, 20)[0]!.layers.footer);
    expect(footer.map(textOf)).toEqual(['f1', 'f2', 'f3', 'f4', 'f5']);
    expect(footer[0]!.flowBounds.yPt).toBeCloseTo(80);
    expect(footer.at(-1)!.flowBounds.yPt).toBeCloseTo(120);
  });

  // Word (word-header-footer-displayed-extent): a line is shown when its line
  // box ends within the extent, whatever its space after; the footer is placed
  // by its last shown paragraph with that space after.
  it('judges a line without its space after and places the footer by the space after it keeps', () => {
    // 10pt lines, 4pt after: line k ends at 14(k-1) + 10, so four fit 56pt.
    const footer = paragraphs(pagesWith(0, 20, 4)[0]!.layers.footer);
    expect(footer.map(textOf)).toEqual(['f1', 'f2', 'f3', 'f4']);
    expect(footer.at(-1)!.flowBounds.yPt).toBeCloseTo(130 - 4 - 10);
    expect(footer[0]!.flowBounds.yPt).toBeCloseTo(130 - 4 - 10 - 42);
    const header = paragraphs(pagesWith(4, 0, 30)[0]!.layers.header);
    // 30pt after: lines end at 10, 50 and 90 from the story top, so two fit.
    expect(header.map(textOf)).toEqual(['h1', 'h2']);
  });

  it('ends a cut footer at its last kept line when an earlier contextual space after is suppressed', () => {
    // LEAD (10pt) has 60pt after, suppressed by contextualSpacing before the
    // same-style LONG; LONG wraps to 10pt lines. The 56pt extent keeps LEAD
    // and LONG's lines ending at 20..50, and the last kept line ends at 130.
    const styled = (text: string, spaceAfter: number) => ({
      ...paragraph(text), styleId: 'S', contextualSpacing: true, spaceAfter,
    }) as BodyElement;
    const footer = paragraphs(layout([styled('LEAD', 60), styled('x'.repeat(160), 0)], [], mode15).footer);
    const last = footer.at(-1)!;
    const lastLine = last.kind === 'paragraph' ? last.lines.at(-1)!.bounds : last.flowBounds;
    expect(footer).toHaveLength(2);
    expect(lastLine.yPt + lastLine.heightPt).toBeCloseTo(130);
  });

  it('keeps a footer whose only line is taller than the extent intact, with its space after', () => {
    // One 80pt line (past the 56pt extent) with 10pt after: the line stays,
    // and the footer ends with its space after at the footer distance.
    const tall = { ...paragraph(''), runs: [textRun('T', 80)], defaultFontSize: 80, spaceAfter: 10 } as BodyElement;
    const footer = paragraphs(layout([tall], [], mode15).footer);
    expect(footer.map(textOf)).toEqual(['T']);
    expect(footer[0]!.advancePt).toBeCloseTo(footer[0]!.flowBounds.heightPt + 10);
    expect(footer[0]!.flowBounds.yPt + footer[0]!.advancePt).toBeCloseTo(130);
  });

  it('keeps the body at the top margin, one line per page, under a footer taller than the body area', () => {
    for (const lines of [13, 20]) {
      expect(bodyTops(pagesWith(0, lines))).toEqual([[['b1', 20]], [['b2', 20]], [['b3', 20]]]);
    }
  });

  it('puts the body at the header bottom when the header and footer together cover the body area', () => {
    // Header ends at 80, the footer starts at 60.
    expect(bodyTops(pagesWith(7, 7))).toEqual([[['b1', 80]], [['b2', 80]], [['b3', 80]]]);
  });
});

// #2443: a body table under a header or footer that covers the body area (an
// exactly empty body interval). Library policy (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP):
// the table is laid out the way a paragraph is (above), one whole row per page
// at the interval start, and the following paragraph takes the next page.
// Under a 13- or 25-line header that start is the page bottom (140), where
// the rows, like the paragraph lines above, are not visible; Word's docx-095
// PDF draws no body text in that case either.
describe('body tables under headers and footers taller than the body area', () => {
  const noBorders = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
  const cell = (text: string) => ({
    content: [paragraph(text)], colSpan: 1, vMerge: null, borders: noBorders,
    background: null, vAlign: 'top', widthPt: 80,
  });
  const row = (text: string, cantSplit: boolean, isHeader: boolean) => ({
    cells: [cell(text)], rowHeight: null, rowHeightRule: 'auto', isHeader,
    ...(cantSplit ? { cantSplit: true } : {}),
  });
  const tableOf = (rows: readonly object[]) => ({
    type: 'table', colWidths: [80], rows,
    borders: noBorders, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
  }) as unknown as BodyElement;
  function pagesOf(body: BodyElement[], headerLines: number, footerLines: number, settings: DocxDocumentModel['settings'] = mode15) {
    const lines = (prefix: string, count: number) =>
      Array.from({ length: count }, (_, index) => paragraph(`${prefix}${index + 1}`));
    const story = (content: BodyElement[]) => content.length ? { body: content } : null;
    const model: DocxDocumentModel = {
      body,
      section,
      ...(settings ? { settings } : {}),
      headers: { default: story(lines('h', headerLines)), first: null, even: null },
      footers: { default: story(lines('f', footerLines)), first: null, even: null },
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    const services = createLayoutServices(model, { measureContext: makeCtx() });
    return layoutDocument(model, services, { currentDateMs: 0 }).pages;
  }
  const pagesWith = (headerLines: number, footerLines: number, cantSplit: boolean, tblHeader: boolean) => pagesOf([
    tableOf(['r1', 'r2', 'r3'].map((text, index) => row(text, cantSplit, tblHeader && index === 0))),
    paragraph('p'),
  ], headerLines, footerLines);
  // Each page's body paragraphs and table rows (by their cell text), at their
  // flow tops.
  const bodyTops = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.flatMap((node) => {
    if (node.kind === 'paragraph') return [[textOf(node), node.flowBounds.yPt]];
    if (node.kind !== 'table') return [];
    return node.rows.map((placed) => [
      placed.cells.flatMap((placedCell) => placedCell.blocks.map((block) => textOf(block.layout as PaintNode))).join(''),
      placed.flowBounds.yPt,
    ]);
  }));

  // [header lines, footer lines, body interval start]: a header ends at the
  // smaller of 10 + 10N and the page bottom (140); under a footer alone the
  // body starts at the top margin (20).
  const bands = [[13, 0, 140], [25, 0, 140], [0, 25, 20], [8, 8, 90]] as const;
  it.each(bands.flatMap((band) => [false, true].flatMap((cantSplit) =>
    [false, true].map((tblHeader) => [...band, cantSplit, tblHeader] as const))))(
    'places one row per page, then the paragraph (header %i lines, footer %i lines, top %i, cantSplit %s, tblHeader %s)',
    (headerLines, footerLines, top, cantSplit, tblHeader) => {
      const pages = pagesWith(headerLines, footerLines, cantSplit, tblHeader);
      expect(bodyTops(pages)).toEqual([[['r1', top]], [['r2', top]], [['r3', top]], [['p', top]]]);
      // Painted like the paragraph line: whole, with no flow extent and no
      // clip (a page-end clip in an empty interval would paint nothing).
      for (const node of pages.slice(0, 3).map((page) => page.layers.body[0]!)) {
        expect(node.kind).toBe('table');
        expect(node.flowBounds.heightPt).toBe(0);
        expect(node.clipBounds).toBeUndefined();
        expect(node.inkBounds.heightPt).toBeCloseTo(10);
      }
    },
  );

  // One unit per page holds wherever the table starts: after a paragraph, or
  // as the second of two tables (8-line header and footer, interval at 90).
  it.each([
    ['after a paragraph', [paragraph('p0'), tableOf([row('a', false, false), row('b', false, false)]), paragraph('p')], [['p0'], ['a'], ['b'], ['p']]],
    ['after another table', [tableOf([row('a', false, false)]), tableOf([row('b', false, false)]), paragraph('p')], [['a'], ['b'], ['p']]],
  ] as const)('starts a table %s on a fresh page', (_name, body, expected) => {
    expect(bodyTops(pagesOf([...body], 8, 8))).toEqual(expected.map((texts) => texts.map((text) => [text, 90])));
  });

  // The row is placed whole, so content stacked in one cell keeps its own
  // offsets: two paragraphs, or two sibling nested tables and a paragraph.
  const cellTexts = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.flatMap((node) => node.kind !== 'table' ? [] : node.rows
    .flatMap((placed) => placed.cells.flatMap((placedCell) => placedCell.blocks.flatMap(({ layout, offsetPt }) => {
      if (layout.kind !== 'table') return [[textOf(layout as PaintNode), offsetPt]];
      expect(layout.clipBounds).toBeUndefined();
      return layout.rows.flatMap((inner) => inner.cells.flatMap((innerCell) =>
        innerCell.blocks.map((block) => [textOf(block.layout as PaintNode), offsetPt + inner.flowBounds.yPt - layout.flowBounds.yPt + block.offsetPt])));
    })))));
  it('places a row of two paragraphs whole on one page', () => {
    const tall = tableOf([{ ...row('', false, false), cells: [{ ...cell(''), content: [paragraph('x1'), paragraph('x2')] }] }, row('y', false, false)]);
    const pages = pagesOf([tall, paragraph('p')], 8, 8);
    expect(cellTexts(pages)).toEqual([[['x1', 0], ['x2', 10]], [['y', 0]], []]);
    expect(pages[0]!.layers.body[0]!.clipBounds).toBeUndefined();
    expect(pages[0]!.layers.body[0]!.inkBounds.heightPt).toBeCloseTo(20);
  });

  it('lays out sibling nested tables whole and apart inside the row', () => {
    const nested = (text: string) => tableOf([row(text, false, false)]);
    const outer = tableOf([{ ...row('', false, false), cells: [{ ...cell(''), content: [nested('n1'), nested('n2'), paragraph('after')] }] }]);
    const pages = pagesOf([outer, paragraph('p')], 8, 8);
    expect(cellTexts(pages)).toEqual([[['n1', 0], ['n2', 10], ['after', 20]], []]);
    expect(bodyTops(pages).at(-1)).toEqual([['p', 90]]);
  });

  // One logical row per empty-band page, whatever else would fit with it.
  const rowTexts = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.flatMap((node) =>
    node.kind === 'paragraph' ? [textOf(node)] : node.kind !== 'table' ? [] : node.rows.map((placed) =>
      placed.cells.flatMap((placedCell) => placedCell.blocks.map((block) => textOf(block.layout as PaintNode))).join(''))));

  it('does not place a zero-height exact row on the page of the row before it', () => {
    const zero = { ...row('z', false, false), rowHeight: 0, rowHeightRule: 'exact' };
    const pages = pagesOf([tableOf([row('r1', false, false), zero, row('r2', false, false)]), paragraph('p')], 8, 8);
    expect(rowTexts(pages)).toEqual([['r1'], ['z'], ['r2'], ['p']]);
  });

  it('ends a row continued onto an empty-band page with that row', () => {
    // titlePage: page 1 has a one-line footer and a 100pt band; every later
    // page has a 25-line footer and an empty interval at the top margin. A
    // 16-line row puts its first 10 lines on page 1 and the other 6 on page 2.
    const long = { ...row('', false, false), cells: [{ ...cell(''), content: Array.from({ length: 16 }, (_, index) => paragraph(`l${index + 1}`)) }] };
    const model: DocxDocumentModel = {
      body: [tableOf([long, row('a', false, false), row('b', false, false)]), paragraph('p')],
      section: { ...section, titlePage: true },
      settings: mode15,
      headers: { default: null, first: null, even: null },
      footers: {
        default: { body: Array.from({ length: 25 }, (_, index) => paragraph(`f${index + 1}`)) },
        first: { body: [paragraph('first')] },
        even: null,
      },
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
    const lines = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, index) => `l${from + index}`).join('');
    expect(rowTexts(pages)).toEqual([[lines(1, 10)], [lines(11, 16)], ['a'], ['b'], ['p']]);
  });

  // A positive interval keeps the ordinary clipped pagination, however
  // small: only an exactly empty interval takes the policy above. There the
  // row is clipped to the 0.00001pt band and its 10pt hidden overflow
  // (WORD_OVER_PAGE_CELL_BREAK_OCCUPANCY) is charged page by page, which
  // exceeds the page budget, exactly as before this policy.
  it('keeps clipped pagination in a body interval of 0.00001pt', () => {
    const model: DocxDocumentModel = {
      body: [tableOf([row('r1', false, false)])],
      section: { ...section, pageHeight: 40.00001 },
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    expect(() => layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }))
      .toThrow('Document page budget exceeded');
  });

  // The first page keeps a body band (titlePage, a one-line first header);
  // later pages are covered by a 13-line header. A row unit taller than the
  // first page's band is clipped there, and its hidden overflow
  // (WORD_OVER_PAGE_CELL_BREAK_OCCUPANCY) cannot occupy an empty interval.
  it.each([
    ['a 150pt line', [{ ...paragraph(''), runs: [textRun('T', 150)], defaultFontSize: 150 } as BodyElement], false],
    ['a cantSplit row of 15 lines', Array.from({ length: 15 }, (_, index) => paragraph(`c${index}`)), true],
  ] as const)('stops charging hidden overflow of %s at a page whose body interval is empty', (_name, content, cantSplit) => {
    const table = {
      type: 'table', colWidths: [80],
      rows: [{ ...row('', cantSplit, false), cells: [{ ...cell(''), content }] }],
      borders: noBorders, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
      jc: 'left', layout: 'fixed',
    } as unknown as BodyElement;
    const model: DocxDocumentModel = {
      body: [table, paragraph('p')],
      section: { ...section, titlePage: true },
      settings: mode15,
      headers: {
        default: { body: Array.from({ length: 13 }, (_, index) => paragraph(`h${index + 1}`)) },
        first: { body: [paragraph('first')] },
        even: null,
      },
      footers: { default: null, first: null, even: null },
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
    expect(pages.map((page) => page.layers.body.map((node) => [node.kind, node.flowBounds.yPt, node.flowBounds.heightPt])))
      .toEqual([[['table', 20, 100]], [['paragraph', 140, 0]]]);
  });
});

// word-header-footer-displayed-extent before compatibility mode 15 (an
// earlier authored mode, or none at all): the page shows the leading lines
// that end within 50% of the page height from the story top, and the body is
// reserved only that shown part, so it flows directly below a tall header or
// above a tall footer. Page 140pt, margins 20, distances 10, 10pt lines: the
// extent is 70pt, so seven lines show (the seventh ends at 70, an eighth
// would end at 80). Windows Word controls (#2483): a 140x200pt page shows 8
// Arial 10pt lines (the eighth ends 92pt below the story top, the ninth
// would end at 103.5pt), A4 shows 36, an exact-12pt variant 8, and every
// body item fits on page 1.
describe('headers and footers taller than the body area before compatibility mode 15', () => {
  const noBorders = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
  const cell = (text: string) => ({
    content: [paragraph(text)], colSpan: 1, vMerge: null, borders: noBorders,
    background: null, vAlign: 'top', widthPt: 80,
  });
  const row = (text: string, cantSplit = false, isHeader = false) => ({
    cells: [cell(text)], rowHeight: null, rowHeightRule: 'auto', isHeader,
    ...(cantSplit ? { cantSplit: true } : {}),
  });
  const table = (cantSplit = false, tblHeader = false) => ({
    type: 'table', colWidths: [80],
    rows: ['r1', 'r2', 'r3'].map((text, index) => row(text, cantSplit, tblHeader && index === 0)),
    borders: noBorders, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
  }) as unknown as BodyElement;
  type Options = Readonly<{
    headerLines?: number; footerLines?: number; body?: BodyElement[];
    settings?: DocxDocumentModel['settings']; sectionOver?: Partial<SectionProps>;
    lineOver?: Partial<DocParagraph>;
  }>;
  function pagesOf({ headerLines = 0, footerLines = 0, body, settings, sectionOver, lineOver }: Options) {
    const lines = (prefix: string, count: number) =>
      Array.from({ length: count }, (_, index) => ({ ...paragraph(`${prefix}${index + 1}`), ...lineOver }) as BodyElement);
    const story = (content: BodyElement[]) => content.length ? { body: content } : null;
    const model: DocxDocumentModel = {
      body: body ?? [paragraph('b1'), paragraph('b2'), paragraph('b3')],
      section: { ...section, ...sectionOver },
      ...(settings ? { settings } : {}),
      headers: { default: story(lines('h', headerLines)), first: null, even: null },
      footers: { default: story(lines('f', footerLines)), first: null, even: null },
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    const services = createLayoutServices(model, { measureContext: makeCtx() });
    return layoutDocument(model, services, { currentDateMs: 0 }).pages;
  }
  // Each page's body paragraphs and table rows (by cell text), at flow tops.
  const bodyTops = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.flatMap((node) => {
    if (node.kind === 'paragraph') return [[textOf(node), node.flowBounds.yPt]];
    if (node.kind !== 'table') return [];
    return node.rows.map((placed) => [
      placed.cells.flatMap((placedCell) => placedCell.blocks.map((block) => textOf(block.layout as PaintNode))).join(''),
      placed.flowBounds.yPt,
    ]);
  }));
  const shown = (nodes: readonly PaintNode[]) => paragraphs(nodes).map(textOf);
  const header7 = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'h7'];

  it.each([
    ['no compatibilityMode', undefined],
    ['compatibilityMode 14', { compatibilityMode: 14 }],
    ['compatibilityMode 12', { compatibilityMode: 12 }],
  ] as const)('shows the header lines within half the page height and flows the body below them (%s)', (_name, settings) => {
    const pages = pagesOf({ headerLines: 25, ...(settings ? { settings } : {}) });
    expect(shown(pages[0]!.layers.header)).toEqual(header7);
    expect(bodyTops(pages)).toEqual([[['b1', 80], ['b2', 90], ['b3', 100]]]);
  });

  it('keeps compatibility mode 15 at 40% with the whole story reserved', () => {
    const pages = pagesOf({ headerLines: 25, settings: { compatibilityMode: 15 } });
    expect(shown(pages[0]!.layers.header)).toEqual(['h1', 'h2', 'h3', 'h4', 'h5']);
    expect(bodyTops(pages)).toEqual([[['b1', 140]], [['b2', 140]], [['b3', 140]]]);
  });

  it('measures the extent from the page height (a taller page shows more lines)', () => {
    // A 200pt page: 100pt shows ten lines, and the body starts at 110.
    const pages = pagesOf({ headerLines: 40, sectionOver: { pageHeight: 200 } });
    expect(shown(pages[0]!.layers.header)).toHaveLength(10);
    expect(bodyTops(pages)).toEqual([[['b1', 110], ['b2', 120], ['b3', 130]]]);
  });

  it('judges exact lines by their line box', () => {
    // Exact 12pt lines end at 12k: five end within 70pt, a sixth at 72.
    const pages = pagesOf({ headerLines: 25, lineOver: { lineSpacing: { value: 12, rule: 'exact', explicit: true } } });
    expect(shown(pages[0]!.layers.header)).toEqual(['h1', 'h2', 'h3', 'h4', 'h5']);
    expect(bodyTops(pages)).toEqual([[['b1', 70], ['b2', 80], ['b3', 90]]]);
  });

  it('keeps the body at the top margin above the shown footer lines', () => {
    const pages = pagesOf({ footerLines: 25 });
    const footer = paragraphs(pages[0]!.layers.footer);
    expect(footer.map(textOf)).toEqual(['f1', 'f2', 'f3', 'f4', 'f5', 'f6', 'f7']);
    expect(footer[0]!.flowBounds.yPt).toBeCloseTo(60);
    expect(bodyTops(pages)).toEqual([[['b1', 20], ['b2', 30], ['b3', 40]]]);
  });

  it.each([[false, false], [true, false], [false, true]])(
    'flows a body table below the shown header lines on one page (cantSplit %s, tblHeader %s)',
    (cantSplit, tblHeader) => {
      const pages = pagesOf({ headerLines: 25, body: [table(cantSplit, tblHeader), paragraph('p')] });
      expect(bodyTops(pages)).toEqual([[['r1', 80], ['r2', 90], ['r3', 100], ['p', 110]]]);
    },
  );

  it('flows a body table above the shown footer lines on one page', () => {
    const pages = pagesOf({ footerLines: 25, body: [table(), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['r1', 20], ['r2', 30], ['r3', 40], ['p', 50]]]);
  });

  // WORD_STORY_NARROWED_BAND_ROW_FIRST_UNIT (#2491). Windows Word controls:
  // an 8-line header and an 8-line footer on the 140x200pt page leave a band
  // of about 6pt; each row is placed whole at the band start, one per page,
  // and the paragraph after the table on the page after the last row. Here a
  // 26pt header distance puts five header lines at 26..76 and five footer
  // lines at 80..130 (both shown whole in either mode), leaving a 4pt band
  // for 10pt rows: a row is taller than the band, and its overflow than the
  // band. The cantSplit row is unmeasured and placed whole the same way.
  const narrow = { headerLines: 5, footerLines: 5, sectionOver: { headerDistance: 26 } } as const;
  const tableOf = (rows: readonly object[]) => ({
    type: 'table', colWidths: [80], rows,
    borders: noBorders, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
  }) as unknown as BodyElement;
  const sized = (text: string, fontSize: number) => ({
    ...row(''), cells: [{ ...cell(''), content: [{ ...paragraph(''), runs: [textRun(text, fontSize)] }] }],
  });
  const bodyTables = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.filter((node) => node.kind === 'table'));
  it.each([[false], [true]])('places one whole row per page at a story-narrowed band start (cantSplit %s)', (cantSplit) => {
    const pages = pagesOf({ ...narrow, body: [table(cantSplit), paragraph('p')] });
    expect(shown(pages[0]!.layers.header)).toHaveLength(5);
    expect(bodyTops(pages)).toEqual([[['r1', 76]], [['r2', 76]], [['r3', 76]], [['p', 76]]]);
    for (const node of pages.slice(0, 3).map((page) => page.layers.body[0]!)) {
      expect(node.kind).toBe('table');
      expect(node.clipBounds).toBeUndefined();
      expect(node.inkBounds.heightPt).toBeCloseTo(10);
      expect(node.flowBounds.heightPt).toBeCloseTo(4);
    }
  });

  // The rule is measured before mode 15 only: mode 15 and a producer that
  // shows stories whole keep the clipped pagination (each 10pt row clipped at
  // the 4pt band, its hidden overflow taking a page).
  it.each([
    ['compatibilityMode 15', { compatibilityMode: 15 }],
    ['whole stories', { __wholeHeaderFooterStories: true }],
  ] as const)('keeps clipped rows at a story-narrowed band with %s', (_name, settings) => {
    const pages = pagesOf({ ...narrow, body: [table(), paragraph('p')], settings: settings as DocxDocumentModel['settings'] });
    expect(bodyTops(pages)).toEqual([[['r1', 76]], [], [['r2', 76]], [], [['r3', 76]], [], [['p', 76]]]);
    expect(pages[0]!.layers.body[0]!.clipBounds).toBeDefined();
  });

  // Word control (a row whose cell holds three paragraphs): the whole row is
  // on page 1, its three lines at the band start and below, past the band.
  it('places a row of several lines whole at a story-narrowed band start', () => {
    const lines = { ...row(''), cells: [cell('a1'), { ...cell(''), content: [paragraph('b1'), paragraph('b2'), paragraph('b3')] }] };
    const pages = pagesOf({ ...narrow, body: [tableOf([lines, row('r2'), row('r3')]), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['a1b1b2b3', 76]], [['r2', 76]], [['r3', 76]], [['p', 76]]]);
    const tables = bodyTables(pages).flat();
    expect(tables.map((node) => node.clipBounds)).toEqual([undefined, undefined, undefined]);
    expect(tables.map((node) => [node.flowBounds.heightPt, node.inkBounds.heightPt])).toEqual([[4, 30], [4, 10], [4, 10]]);
  });

  // Word control (exact rows of 150pt and of 250pt, the second taller than
  // the page): each is placed whole at the band start, one per page.
  it('places exact rows taller than the band and than the page whole, one per page', () => {
    const exact = (text: string, heightPt: number) => ({ ...row(text), rowHeight: heightPt, rowHeightRule: 'exact' });
    const pages = pagesOf({ ...narrow, body: [tableOf([exact('r1', 150), exact('r2', 250), row('r3')]), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['r1', 76]], [['r2', 76]], [['r3', 76]], [['p', 76]]]);
    const tables = bodyTables(pages).flat();
    expect(tables.map((node) => node.clipBounds)).toEqual([undefined, undefined, undefined]);
    expect(tables.map((node) => [node.flowBounds.heightPt, node.inkBounds.heightPt])).toEqual([[4, 150], [4, 250], [4, 10]]);
  });

  // The same content taller than the band the margins give (a 110pt line,
  // margin band 100pt) is placed whole too.
  it('places a row taller than the margin band whole', () => {
    const pages = pagesOf({ ...narrow, body: [tableOf([sized('X', 110), row('z')]), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['X', 76]], [['z', 76]], [['p', 76]]]);
    expect(bodyTables(pages).flat().map((node) => node.clipBounds)).toEqual([undefined, undefined]);
  });

  // The reserve-free first pass, which opens the page with its margin band,
  // recognises the story-narrowed page from an exact row that band clips
  // (#2495) as from one it keeps whole: the row is placed whole, and no
  // hidden track is charged on the way.
  it('recognises a story-narrowed page from an exact row clipped at the margin band', () => {
    const exact = { ...row('x'), rowHeight: 2_000_000, rowHeightRule: 'exact' };
    const pages = pagesOf({ headerLines: 2, body: [tableOf([exact, row('z')]), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['x', 30]], [['z', 30], ['p', 40]]]);
    expect(pages[0]!.layers.body[0]!.clipBounds).toBeUndefined();
  });

  // A band that holds other rows (30..120): the row before the exact row
  // keeps the ordinary pagination, and the exact row the band does not hold
  // is placed whole at the next page start and charges the band.
  it('places an exact row taller than the story-narrowed band whole', () => {
    const exact = { ...row('x'), rowHeight: 95, rowHeightRule: 'exact' };
    const pages = pagesOf({ headerLines: 2, body: [tableOf([row('q'), exact, row('a')]), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['q', 30]], [['x', 30]], [['a', 30], ['p', 40]]]);
    const placed = pages[1]!.layers.body[0]!;
    expect([placed.clipBounds, placed.flowBounds.heightPt, placed.inkBounds.heightPt]).toEqual([undefined, 90, 95]);
  });

  // A table reached below other content starts the next page, where the rule
  // places its rows.
  it('places the rows of a table that follows a paragraph from the next page start', () => {
    const pages = pagesOf({ ...narrow, body: [paragraph('q'), table(), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['q', 76]], [['r1', 76]], [['r2', 76]], [['r3', 76]], [['p', 76]]]);
  });

  // Ordinary pagination, unchanged: the next page offers a taller band (only
  // the first page's stories narrow it), so the table moves there.
  it('moves the table to a following page with a taller band', () => {
    const story = (prefix: string) => ({ body: Array.from({ length: 5 }, (_, index) => paragraph(`${prefix}${index + 1}`)) });
    const model: DocxDocumentModel = {
      body: [table(), paragraph('p')],
      section: { ...section, headerDistance: 26, titlePage: true },
      headers: { default: null, first: story('h'), even: null },
      footers: { default: null, first: story('f'), even: null },
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
    expect(bodyTops(pages)).toEqual([[], [['r1', 20], ['r2', 30], ['r3', 40], ['p', 50]]]);
  });

  // Ordinary pagination, unchanged: a table nested in the row is clipped in
  // its own cell band, one nested row per page, and the pagination ends.
  it('keeps a nested table clipped in its cell band', () => {
    const nested = { ...row(''), cells: [{ ...cell(''), content: [tableOf([row('n1'), row('n2')]), paragraph('after')] }] };
    const pages = pagesOf({ ...narrow, body: [tableOf([nested, row('z')]), paragraph('p')] });
    expect(bodyTops(pages).slice(2)).toEqual([[['after', 76]], [['z', 76]], [['p', 76]]]);
    expect(pages[0]!.layers.body[0]!.inkBounds.heightPt).toBeCloseTo(4);
  });

  // The page start is in the first column the page populates. A table that
  // starts a later column keeps the ordinary pagination (unmeasured),
  // however it got there: a leading column break, ...
  it('keeps clipped rows for a table that starts the second column after a column break', () => {
    const columnBreak = { ...paragraph(''), runs: [{ type: 'break', breakType: 'column' }] } as unknown as BodyElement;
    const pages = pagesOf({
      ...narrow, body: [columnBreak, table(), paragraph('p')],
      sectionOver: { headerDistance: 26, columns: { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] } },
    });
    const firstTable = pages.flatMap((page) => page.layers.body).find((node) => node.kind === 'table')!;
    expect(firstTable.flowBounds.xPt).toBeGreaterThan(100);
    expect(firstTable.clipBounds).toBeDefined();
  });

  // ... a leading nextColumn section break, ...
  it('keeps clipped rows for a table that a leading nextColumn section break puts in the second column', () => {
    const columns = { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] };
    const story = (prefix: string) => ({ body: Array.from({ length: 5 }, (_, index) => paragraph(`${prefix}${index + 1}`)) });
    const stories = { headers: { default: story('h'), first: null, even: null }, footers: { default: story('f'), first: null, even: null } };
    const sectionBreak = { type: 'sectionBreak', kind: 'continuous', columns, ...stories, titlePage: false } as unknown as BodyElement;
    const model: DocxDocumentModel = {
      body: [sectionBreak, table(), paragraph('p')],
      section: { ...section, headerDistance: 26, columns, sectionStart: 'nextColumn' } as SectionProps,
      ...stories,
      footnotes: [],
      endnotes: [],
      fontFamilyClasses: {},
    };
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
    const firstTable = pages.flatMap((page) => page.layers.body).find((node) => node.kind === 'table')!;
    expect(firstTable.flowBounds.xPt).toBeGreaterThan(100);
    expect(firstTable.clipBounds).toBeDefined();
  });

  // Word control (two columns, a table one column wide, then a paragraph of
  // two lines): every row is in the first column, one per page; the second
  // column is never used, and the paragraph lines follow one per page too.
  // Mode 15 keeps the clipped rows.
  it('places each row in the first column of a two-column page and skips the other columns', () => {
    const twoColumnPages = (settings?: DocxDocumentModel['settings']) => pagesOf({
      ...narrow, body: [table(), paragraph('aaaa bbbb')], ...(settings ? { settings } : {}),
      sectionOver: { headerDistance: 26, columns: { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] } },
    });
    const pages = twoColumnPages();
    expect(bodyTops(pages)).toEqual([[['r1', 76]], [['r2', 76]], [['r3', 76]], [['aaaa ', 76]], [['bbbb', 76]]]);
    expect(pages.flatMap((page) => page.layers.body.map((node) => node.flowBounds.xPt))).toEqual([20, 20, 20, 20, 20]);
    expect(bodyTables(pages).flat().map((node) => node.clipBounds)).toEqual([undefined, undefined, undefined]);
    expect(bodyTables(twoColumnPages({ compatibilityMode: 15 })).flat().map((node) => node.clipBounds !== undefined)).toEqual([true, true, true]);
  });

  // The page ends with the row whatever follows it: a continuous section
  // start after the table opens the next page.
  it('starts a continuous section that follows the table on the next page', () => {
    const columns = { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] };
    const story = (prefix: string) => ({ body: Array.from({ length: 5 }, (_, index) => paragraph(`${prefix}${index + 1}`)) });
    const stories = { headers: { default: story('h'), first: null, even: null }, footers: { default: story('f'), first: null, even: null } };
    const geometry = { ...section, headerDistance: 26 };
    const model = {
      body: [table(), { type: 'sectionBreak', kind: 'continuous', geom: geometry, columns, ...stories, titlePage: false }, paragraph('p'), paragraph('q')],
      section: { ...geometry, columns, sectionStart: 'continuous' }, ...stories,
      footnotes: [], endnotes: [], fontFamilyClasses: {},
    } as unknown as DocxDocumentModel;
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
    expect(bodyTops(pages)).toEqual([[['r1', 76]], [['r2', 76]], [['r3', 76]], [['p', 76]], [['q', 76]]]);
    expect(pages.flatMap((page) => page.layers.body.map((node) => node.flowBounds.xPt))).toEqual([20, 20, 20, 20, 20]);
  });

  // A row wider than its column and taller than the band (a 70pt line in a
  // 150pt table on a 60pt band of two 70pt columns), then a paragraph with a
  // footnote: the row is placed whole in the first column and ends the
  // page, so the paragraph and its note are on page 2, not in the second
  // column beside the row, and the layout completes.
  it('puts a footnoted paragraph after the row on the next page of a two-column page', () => {
    const wide = {
      ...(tableOf([sized('X', 70)]) as object), colWidths: [150],
    };
    const noted = { ...paragraph(''), runs: [textRun('n'), { ...textRun('1'), noteRef: { kind: 'footnote', id: 'f1' }, vertAlign: 'super' }] };
    const story = { body: Array.from({ length: 5 }, (_, index) => paragraph(`f${index + 1}`)) };
    const model = {
      body: [wide, noted],
      section: { ...section, columns: { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] } },
      settings: { compatibilityMode: 14 },
      headers: { default: null, first: null, even: null }, footers: { default: story, first: null, even: null },
      footnotes: [{ id: 'f1', content: [paragraph('note')] }], endnotes: [], fontFamilyClasses: {},
    } as unknown as DocxDocumentModel;
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
    expect(bodyTops(pages)).toEqual([[['X', 20]], [['n1', 20]]]);
    const first = pages[0]!.layers.body[0]!;
    expect([first.clipBounds, first.flowBounds.heightPt, first.inkBounds.heightPt]).toEqual([undefined, 60, 70]);
    expect(pages[1]!.layers.body[0]!.flowBounds.xPt).toBeCloseTo(20);
    expect(pages.map((page) => page.layers.notes.length)).toEqual([0, 1]);
  });

  // Word control (the first row is a header row, §17.4.49, on the band that
  // holds no row): the header row is placed once, as the first row, and is
  // not repeated on the pages of the rows after it.
  it('does not repeat a header row at a story-narrowed band that holds no row', () => {
    const pages = pagesOf({ ...narrow, body: [table(false, true), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['r1', 76]], [['r2', 76]], [['r3', 76]], [['p', 76]]]);
    expect(bodyTables(pages).flat().map((node) => node.clipBounds)).toEqual([undefined, undefined, undefined]);
  });

  // Unmeasured, the same rule on a band that holds the header rows (30..120,
  // a 10pt header row): they are repeated wherever the band also holds the
  // first unit below them. Above a row it does not, they are left out: an
  // 85pt line then fits the band, a 95pt line is placed whole past it.
  it.each([[85, 85], [95, 90]])('leaves the repeated header row out above a %spt row the band does not hold below it', (fontSize, flowHeightPt) => {
    const pages = pagesOf({
      headerLines: 2,
      body: [tableOf([row('hd', false, true), row('a'), sized('X', fontSize), row('b')]), paragraph('p')],
    });
    expect(bodyTops(pages)).toEqual([[['hd', 30], ['a', 40]], [['X', 30]], [['hd', 30], ['b', 40], ['p', 50]]]);
    const placed = pages[1]!.layers.body[0]!;
    expect([placed.clipBounds, placed.flowBounds.heightPt, placed.inkBounds.heightPt]).toEqual([undefined, flowHeightPt, fontSize]);
  });

  // Unmeasured: a 95pt exact header row on the 90pt band is placed whole as
  // the first row; the band never holds it again, so the rows after it are
  // paginated without it (on main the pagination did not end).
  it('does not repeat a header row taller than the band above the rows after it', () => {
    const header = { ...row('hd', false, true), rowHeight: 95, rowHeightRule: 'exact' };
    const pages = pagesOf({ headerLines: 2, body: [tableOf([header, row('a'), row('b')]), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([[['hd', 30]], [['a', 30], ['b', 40], ['p', 50]]]);
  });

  // A row split across pages keeps its repeated header above the rest: the
  // ordinary pagination advances with it. Band 30..120 (90pt), a 10pt header
  // row and a row of ten 10pt lines: eight lines fit on page 1.
  it('repeats the header above the rest of a row continued from a story-narrowed page', () => {
    const lines = { ...row('', false, false), cells: [{ ...cell(''), content: Array.from({ length: 10 }, (_, index) => paragraph(`l${index + 1}`)) }] };
    const pages = pagesOf({ headerLines: 2, body: [tableOf([row('hd', false, true), lines]), paragraph('p')] });
    expect(bodyTops(pages)).toEqual([
      [['hd', 30], ['l1l2l3l4l5l6l7l8', 40]],
      [['hd', 30], ['l9l10', 40], ['p', 60]],
    ]);
  });

  // A custom model on the 4pt band (five header and five footer lines).
  const narrowStories = () => {
    const story = (prefix: string) => ({ body: Array.from({ length: 5 }, (_, index) => paragraph(`${prefix}${index + 1}`)) });
    return { headers: { default: story('h'), first: null, even: null }, footers: { default: story('f'), first: null, even: null } };
  };
  const narrowPages = (over: object, settings?: DocxDocumentModel['settings'], measureContext = makeCtx()) => {
    const model = {
      section: { ...section, headerDistance: 26 }, ...narrowStories(),
      footnotes: [], endnotes: [], fontFamilyClasses: {}, ...(settings ? { settings } : {}), ...over,
    } as unknown as DocxDocumentModel;
    return layoutDocument(model, createLayoutServices(model, { measureContext }), { currentDateMs: 0 }).pages;
  };
  const placements = (pages: ReturnType<typeof pagesOf>) => [bodyTops(pages), pages.map((page) => page.layers.body.map((node) =>
    [node.clipBounds?.heightPt, node.flowBounds.xPt, node.flowBounds.yPt, node.flowBounds.heightPt, node.inkBounds.heightPt]))];

  // Unmeasured beside footnotes, whose area starts at the band end (80pt):
  // a row that refers to a note keeps the clip there; the next row, on a
  // page without notes, is placed whole.
  it('keeps the clip for a row whose footnote is placed below the band', () => {
    const noted = { ...row(''), cells: [{ ...cell(''), content: [{
      ...paragraph(''), runs: [textRun('r1'), { ...textRun('1'), noteRef: { kind: 'footnote', id: 'f1' }, vertAlign: 'super' }],
    }] }] };
    const pages = narrowPages({
      body: [tableOf([noted, row('r2')]), paragraph('p')],
      footnotes: [{ id: 'f1', content: [paragraph('note')] }],
    });
    expect(pages[0]!.layers.notes).toHaveLength(1);
    const first = pages[0]!.layers.body[0]!;
    expect(first.clipBounds?.heightPt).toBeCloseTo(4);
    expect(first.inkBounds.yPt + first.inkBounds.heightPt).toBeLessThanOrEqual(80 + 1e-6);
    const second = bodyTables(pages).flat()[1]!;
    expect([second.clipBounds, second.inkBounds.heightPt]).toEqual([undefined, 10]);
  });

  // The first column is a fact of the physical page: a one-column section
  // that a leading nextColumn break starts where the outgoing section's
  // second column was (x 110) is in a later column of the page.
  it('keeps the clip in a one-column section that starts in the second column of the page', () => {
    const columns = { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] };
    const sectionBreak = {
      type: 'sectionBreak', kind: 'continuous', geom: { ...section, headerDistance: 26 }, columns, ...narrowStories(), titlePage: false,
    };
    const pages = narrowPages({
      body: [sectionBreak, table(), paragraph('p')],
      section: { ...section, headerDistance: 26, marginLeft: 110, sectionStart: 'nextColumn' },
    });
    const tables = bodyTables(pages).flat();
    expect(tables[0]!.flowBounds.xPt).toBeCloseTo(110);
    // The first row starts the second column; the rows after it start pages.
    expect(tables.map((node) => node.clipBounds !== undefined)).toEqual([true, false, false]);
  });

  // Unmeasured table paths keep the ordinary pagination, here the one mode
  // 15 has on the same band: a table split into owner segments (a row whose
  // first cell starts with a page-anchored frame), a floating table and an
  // upright table of a vertical section.
  it.each([
    ['an owner-segmented table', () => {
      const framed = { ...row(''), cells: [{ ...cell(''), content: [paragraph('fr', frame({ vAnchor: 'page', hAnchor: 'page', y: 30 })), paragraph('x')] }] };
      return { body: [tableOf([row('r1'), framed]), paragraph('p')] };
    }],
    ['a floating table', () => ({
      body: [{
        ...(table() as object),
        tblpPr: {
          leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0,
          horzAnchor: 'text', horzSpecified: true, vertAnchor: 'text', tblpX: 0, tblpY: 0,
        },
      }, paragraph('p')],
    })],
    ['an upright table of a vertical section', () => ({
      body: [table(), paragraph('p')], section: { ...section, headerDistance: 26, textDirection: 'tbRl' },
    })],
  ] as const)('keeps the ordinary pagination of %s on a story-narrowed band', (_name, over) => {
    const pages = narrowPages(over());
    expect(bodyTables(pages).flat().length).toBeGreaterThan(0);
    expect(placements(pages)).toEqual(placements(narrowPages(over(), { compatibilityMode: 15 })));
  });

  // The first column, the page start and the narrowing are facts of the
  // physical page (body-paginator.ts storyNarrowedPageStart), whatever
  // sections start on it. Each case: the clip of the table fragments in page
  // order, and the header and footer lines page 1 shows.
  const geom = { ...section, headerDistance: 26 };
  const twoColumns = { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] };
  const noStories = { headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null } };
  it.each([
    // A nextColumn start puts a one-column section where the second column
    // was (x 110), and a continuous start follows at once at the same
    // place: page 1 still holds the two-column section.
    ['a nextColumn then a continuous section start in the second column', () => ({
      body: [
        { type: 'sectionBreak', kind: 'continuous', geom, columns: twoColumns, ...narrowStories(), titlePage: false },
        { type: 'sectionBreak', kind: 'nextColumn', geom: { ...geom, marginLeft: 110 }, ...narrowStories(), titlePage: false },
        table(), paragraph('p'),
      ],
      section: { ...geom, marginLeft: 110, sectionStart: 'continuous' },
    }), [true, false, false], 110, [5, 5]],
    // The one-column section that owns page 1 sits at x 110; a continuous
    // start brings two columns at x 20 and x 110, and a nextColumn start a
    // one-column section at x 110 again, the inline origin the page began
    // at: page 1 holds the two-column section all the same.
    ['a later column at the inline origin of the page owner', () => ({
      body: [
        { type: 'sectionBreak', kind: 'continuous', geom: { ...geom, marginLeft: 110 }, ...narrowStories(), titlePage: false },
        { type: 'sectionBreak', kind: 'continuous', geom, columns: twoColumns, ...narrowStories(), titlePage: false },
        table(), paragraph('p'),
      ],
      section: { ...geom, marginLeft: 110, sectionStart: 'nextColumn' },
    }), [true, false, false], 110, [5, 5]],
    // The section that owns page 1 has 76pt and 60pt margins and no
    // stories: the 4pt band is its margins', not a story's. The section
    // that starts on it has the stories, shown from page 2.
    ['a band that only the margins of the page narrow', () => ({
      body: [
        { type: 'sectionBreak', kind: 'continuous', geom: { ...section, marginTop: 76, marginBottom: 60 }, ...noStories, titlePage: false },
        table(), paragraph('p'),
      ],
      section: { ...geom, sectionStart: 'continuous' },
    }), [true, false, false], 20, [0, 0]],
    // A continuous section start at the very start of the page leaves the
    // flow at the page start of the same story-narrowed band.
    ['a continuous section start at the page start', () => ({
      body: [
        { type: 'sectionBreak', kind: 'continuous', geom, ...narrowStories(), titlePage: false },
        table(), paragraph('p'),
      ],
      section: { ...geom, sectionStart: 'continuous' },
    }), [false, false, false], 20, [5, 5]],
  ] as const)('decides the page start and the narrowing from the physical page: %s', (_name, over, clipped, xPt, stories) => {
    const pages = narrowPages(over());
    const tables = bodyTables(pages).flat();
    expect(tables.map((node) => node.clipBounds !== undefined)).toEqual(clipped);
    expect(tables[0]!.flowBounds.xPt).toBeCloseTo(xPt);
    expect([pages[0]!.layers.header.length, pages[0]!.layers.footer.length]).toEqual(stories);
    // Mode 15 clips every row in each case.
    expect(bodyTables(narrowPages(over(), { compatibilityMode: 15 })).flat().every((node) => node.clipBounds !== undefined)).toBe(true);
  });

  // The band is the one of the stories each page shows: with stories on odd
  // pages only, page 2 offers a taller band, so the table moves there.
  it('moves the table to an even page that shows no stories', () => {
    const stories = narrowStories();
    const pages = narrowPages({
      body: [table(), paragraph('p')],
      section: { ...geom, evenAndOddHeaders: true },
      headers: { ...stories.headers, even: null }, footers: { ...stories.footers, even: null },
    });
    expect(bodyTops(pages)).toEqual([[], [['r1', 20], ['r2', 30], ['r3', 40], ['p', 50]]]);
  });

  // The page a whole row ends is ended for the document-end notes too: a
  // final table (a 70pt line with an endnote reference in a 150pt table on
  // a 60pt band of two 70pt columns) is placed whole in the first column,
  // and its endnote starts page 2, not the second column beside the row.
  it('starts the document-end notes on the page after a final whole row', () => {
    const reference = { ...textRun('1'), noteRef: { kind: 'endnote', id: 'e1' }, vertAlign: 'super' };
    const wide = {
      ...(tableOf([{ ...row(''), cells: [{ ...cell(''), content: [{ ...paragraph(''), runs: [textRun('X', 70), reference] }] }] }]) as object),
      colWidths: [150],
    };
    const story = { body: Array.from({ length: 5 }, (_, index) => paragraph(`f${index + 1}`)) };
    const model = {
      body: [wide], section: { ...section, columns: twoColumns }, settings: { compatibilityMode: 14 },
      headers: { default: null, first: null, even: null }, footers: { default: story, first: null, even: null },
      footnotes: [], endnotes: [{ id: 'e1', content: [paragraph('note')] }], fontFamilyClasses: {},
    } as unknown as DocxDocumentModel;
    const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
    expect(pages.map((page) => page.layers.body.length)).toEqual([1, 0]);
    expect(pages[0]!.layers.body[0]!.clipBounds).toBeUndefined();
    expect(pages.map((page) => page.layers.notes.map((note) => [note.flowBounds.xPt, note.flowBounds.yPt]))).toEqual([[], [[20, 20]]]);
  });

  // Rows with footnotes keep the page-end clip (above). The repeated header
  // row the band does not hold stays left out there as well, or the row
  // would ask for a fresh page on every page: a 10pt header row, then a row
  // with a footnote reference, on the 4pt band.
  const footnoted = (fontSize?: number) => ({ ...cell(''), content: [{
    ...paragraph(''), runs: [textRun('r', fontSize), { ...textRun('1'), noteRef: { kind: 'footnote', id: 'f1' }, vertAlign: 'super' }],
  }] });
  const oneFootnote = [{ id: 'f1', content: [paragraph('note')] }];
  it('keeps the header row left out above a clipped row with a footnote', () => {
    const pages = narrowPages({
      body: [tableOf([row('hd', false, true), { ...row(''), cells: [footnoted()] }, row('r3')]), paragraph('p')],
      footnotes: oneFootnote,
    });
    // The clipped row charges no hidden continuation page at this page start.
    expect(bodyTops(pages)).toEqual([[['hd', 76]], [['r1', 76]], [['r3', 76]], [['p', 76]]]);
    expect(bodyTables(pages).flat().map((node) => node.clipBounds?.heightPt)).toEqual([undefined, 4, undefined]);
    expect(pages.map((page) => page.layers.notes.length)).toEqual([0, 1, 0, 0]);
  });

  // A 4pt exact header row fills the 4pt band: repeated above the footnoted
  // row it would leave the row no room inside the clip, and the row would be
  // consumed unpainted while its footnote is shown. It stays left out.
  it('leaves out a repeated header row that fills the clip above a row with a footnote', () => {
    const header = { ...row('hd', false, true), rowHeight: 4, rowHeightRule: 'exact' };
    const pages = narrowPages({
      body: [tableOf([header, { ...row(''), cells: [footnoted()] }, row('r3')]), paragraph('p')],
      footnotes: oneFootnote,
    });
    expect(bodyTops(pages)).toEqual([[['hd', 76]], [['r1', 76]], [['r3', 76]], [['p', 76]]]);
    const noted = pages[1]!.layers.body[0]!;
    expect([noted.clipBounds?.yPt, noted.clipBounds?.heightPt]).toEqual([76, 4]);
    expect(pages.map((page) => page.layers.notes.length)).toEqual([0, 1, 0, 0]);
  });

  // A 3pt header row above a footnoted cell with a 2pt top margin: the row
  // starts inside the 4pt clip, its line past it. The header row stays left
  // out, so the line is painted with its footnote.
  it('leaves out a repeated header row whose footnoted row content would start past the clip', () => {
    const header = { ...row('hd', false, true), rowHeight: 3, rowHeightRule: 'exact' };
    const pages = narrowPages({
      body: [tableOf([header, { ...row(''), cells: [{ ...footnoted(), marginTop: 2 }] }, row('r3')]), paragraph('p')],
      footnotes: oneFootnote,
    });
    expect(bodyTops(pages).map((page) => page.map(([text]) => text))).toEqual([['hd'], ['r1'], ['r3'], ['p']]);
    const noted = pages[1]!.layers.body[0]!;
    const line = noted.kind === 'table' ? noted.rows[0]!.cells[0]! : undefined;
    expect(line!.contentBounds.yPt).toBeLessThan(noted.clipBounds!.yPt + noted.clipBounds!.heightPt);
    expect(pages.map((page) => page.layers.notes.length)).toEqual([0, 1, 0, 0]);
  });

  // The story-narrowed page start before mode 15: a 250pt exact row keeps
  // the clip because of its footnote and, like the whole row, charges no
  // hidden continuation page.
  it('clips a 250pt exact row with a footnote once at a story-narrowed page start', () => {
    const exact = { ...row(''), cells: [footnoted()], rowHeight: 250, rowHeightRule: 'exact' };
    const pages = narrowPages({ body: [tableOf([exact, row('r2')]), paragraph('p')], footnotes: oneFootnote });
    expect(bodyTops(pages)).toEqual([[['r1', 76]], [['r2', 76]], [['p', 76]]]);
    expect(pages[0]!.layers.body[0]!.clipBounds?.heightPt).toBeCloseTo(4);
    expect(pages.map((page) => page.layers.notes.length)).toEqual([1, 0, 0]);
  });

  // Every path of the rule runs only at a pre-15 story-narrowed page start.
  // A page no story narrows (band 20..120) keeps the ordinary pagination in
  // every mode; each case is the geometry of the renderer before the rule.
  const ordinaryPages = (rows: readonly object[], settings?: DocxDocumentModel['settings']) => narrowPages({
    ...noStories, section, body: [tableOf(rows), paragraph('p')], footnotes: oneFootnote,
  }, settings);
  const bothModes = [undefined, { compatibilityMode: 15 }] as const;
  const tall = (heightPt: number, content: object) => ({ ...row(''), cells: [content], rowHeight: heightPt, rowHeightRule: 'exact' });

  // A 250pt exact row holding a 110pt line: clipped at the band end, its
  // 150pt overflow one hidden page, the next row on page 3.
  it('keeps the hidden overflow of a clipped exact row on an ordinary page', () => {
    for (const settings of bothModes) {
      const pages = ordinaryPages([tall(250, { ...cell(''), content: [{ ...paragraph(''), runs: [textRun('X', 110)] }] }), row('r2')], settings);
      expect(bodyTops(pages)).toEqual([[['X', 20]], [], [['r2', 20], ['p', 30]]]);
      expect(pages[0]!.layers.body[0]!.clipBounds?.heightPt).toBeCloseTo(100);
    }
  });

  // An 84pt exact repeated header row, then a row of one 110pt line with a
  // footnote reserving 16pt: page 2 repeats the header and paints the first
  // 16pt of the row below it, with its footnote.
  it('repeats the header above a clipped footnoted row on an ordinary page', () => {
    for (const settings of bothModes) {
      const header = { ...row('hd', false, true), rowHeight: 84, rowHeightRule: 'exact' };
      const pages = ordinaryPages([header, { ...row(''), cells: [footnoted(110)] }, row('r3')], settings);
      expect(bodyTops(pages)).toEqual([[['hd', 20]], [['hd', 20], ['r1', 104]], [['hd', 20], ['r3', 104]], [['p', 20]]]);
      expect(bodyTables(pages).flat().map((node) => node.clipBounds?.heightPt)).toEqual([undefined, 100, undefined]);
      expect(pages.map((page) => page.layers.notes.length)).toEqual([0, 1, 0, 0]);
    }
  });

  // #2495, ordinary pages in every mode. An exact row holding one 10pt line
  // whose track exceeds the 100pt band that every page offers is clipped at
  // the band end like a cell unit taller than the band (above), but charges
  // only the band: its overflow takes no further page, as at a story-narrowed
  // page start, so the next row starts page 2 whatever the track (kept whole,
  // admission could never place it).
  it.each([110, 250])('clips a %spt exact row of one line at the band and charges only the band', (heightPt) => {
    for (const settings of bothModes) {
      const pages = ordinaryPages([tall(heightPt, cell('x')), row('r2')], settings);
      expect(bodyTops(pages)).toEqual([[['x', 20]], [['r2', 20], ['p', 30]]]);
      expect(pages[0]!.layers.body[0]!.clipBounds?.heightPt).toBeCloseTo(100);
    }
  });

  // Its footnote reference (exact or atLeast) keeps the clip, which the
  // retry moves to the band the note leaves: a note of three 10pt lines
  // leaves 64pt, and it lies whole on the page below the clipped row.
  it.each(['exact', 'atLeast'])('clips a footnoted %s row taller than the band above its note', (rule) => {
    for (const settings of bothModes) {
      const pages = narrowPages({
        ...noStories, section, body: [tableOf([{ ...tall(110, footnoted()), rowHeightRule: rule }, row('r2')]), paragraph('p')],
        footnotes: [{ id: 'f1', content: [paragraph('n1'), paragraph('n2'), paragraph('n3')] }],
      }, settings);
      expect(bodyTops(pages)).toEqual([[['r1', 20]], [['r2', 20], ['p', 30]]]);
      const clip = pages[0]!.layers.body[0]!.clipBounds!;
      expect(clip.yPt + clip.heightPt).toBeCloseTo(84);
      const notes = pages[0]!.layers.notes;
      expect(notes).toHaveLength(1);
      expect(notes[0]!.flowBounds.yPt).toBeGreaterThanOrEqual(84 - 1e-6);
      expect(notes[0]!.flowBounds.yPt + notes[0]!.flowBounds.heightPt).toBeLessThanOrEqual(120 + 1e-6);
      expect(pages[1]!.layers.notes).toHaveLength(0);
    }
  });

  // A line that the band holds but the band its note leaves does not (an
  // 80pt line, 64pt left) is recovered on the retry, and the row still
  // charges only its band: a 2,000,000pt track takes no further page.
  it('keeps charging only the band when the note retry recovers the first line of an over-band row', () => {
    const pages = narrowPages({
      ...noStories, section, body: [tableOf([tall(2_000_000, footnoted(80)), row('r2')]), paragraph('p')],
      footnotes: [{ id: 'f1', content: [paragraph('n1'), paragraph('n2'), paragraph('n3')] }],
    });
    expect(bodyTops(pages)).toEqual([[['r1', 20]], [['r2', 20], ['p', 30]]]);
    expect(pages.map((page) => page.layers.notes.length)).toEqual([1, 0]);
  });

  // The band shows the top of the clipped track, so a centred or bottom
  // vAlign (§17.4.83) cell is laid out from its top there, as a recovered
  // unit is: aligned against the 110pt track, its line would lie past the
  // clip and never be painted.
  it.each(['center', 'bottom'])('lays out a %s-aligned cell of a clipped exact row from its top', (vAlign) => {
    for (const settings of bothModes) {
      const pages = ordinaryPages([tall(110, { ...cell('x'), vAlign }), row('r2')], settings);
      const placed = pages[0]!.layers.body[0]!;
      expect(placed.kind === 'table' && placed.rows[0]!.cells[0]!.contentBounds.yPt).toBeCloseTo(20);
      const line = placed.kind === 'table' ? placed.rows[0]!.cells[0]!.blocks[0]! : undefined;
      expect(line?.offsetPt).toBeCloseTo(0);
      expect(bodyTops(pages)).toEqual([[['x', 20]], [['r2', 20], ['p', 30]]]);
    }
  });

  // A repeated header row whose authored height exceeds the margin band no
  // page can repeat: it is placed once as the first row (clipped at the band
  // end), and the rows after it are paginated without it. Before #2495 every
  // page asked for a fresh one.
  it.each([
    ['exact', { ...row('hd', false, true), rowHeight: 110, rowHeightRule: 'exact' }],
    ['atLeast', { ...row('hd', false, true), rowHeight: 110, rowHeightRule: 'atLeast' }],
  ] as const)('does not repeat an %s header row taller than the band on an ordinary page', (_rule, header) => {
    for (const settings of bothModes) {
      const pages = ordinaryPages([header, row('a'), row('b')], settings);
      expect(bodyTops(pages).slice(1)).toEqual([[['a', 20], ['b', 30], ['p', 40]]]);
      expect(pages[0]!.layers.body[0]!.clipBounds?.heightPt).toBeCloseTo(100);
    }
  });

  // A 190pt exact row of one 110pt line with a footnote reserving 16pt:
  // clipped at the 100pt band, its 90pt overflow within the next page, where
  // the next row starts.
  it('keeps the overflow accounting of a clipped footnoted exact row on an ordinary page', () => {
    for (const settings of bothModes) {
      const pages = ordinaryPages([tall(190, footnoted(110)), row('r2')], settings);
      expect(bodyTops(pages)).toEqual([[['r1', 20]], [['r2', 20], ['p', 30]]]);
      expect(pages[0]!.layers.body[0]!.clipBounds?.heightPt).toBeCloseTo(100);
      expect(pages.map((page) => page.layers.notes.length)).toEqual([1, 0]);
    }
  });

  // #2501. Repeated header rows (§17.4.49) that the band does not hold ask
  // for a fresh page only while it offers a taller band, as a source row
  // does (canGainPageSpace); a band no fresh page enlarges leaves them out
  // of that fragment, whatever their height rule or table path, so every
  // page places a source row and the pagination ends. Before, each of these
  // asked for a fresh page on every page (until the page budget threw) or
  // threw at once. Each case: the texts of every page, nested tables
  // included.
  const pageTexts = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => {
    const walk = (node: PaintNode): string[] => node.kind === 'paragraph'
      ? [textOf(node)].filter((text) => text.length > 0)
      : node.kind === 'table'
        ? node.rows.flatMap((placed) => placed.cells.flatMap((placedCell) => (
          placedCell.blocks.flatMap((block) => walk(block.layout as PaintNode)))))
        : [];
    return page.layers.body.flatMap(walk).join(',');
  });
  // The texts of the lines that start inside every clip around them, placed
  // as canvas-table.ts paints them: content consumed past a clip is missing.
  const paintedTexts = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => {
    const walk = (node: PaintNode, dyPt: number, clipEndPt: number): string[] => {
      if (node.kind === 'paragraph') {
        // Each line on its own: a paragraph cut by a clip shows its first lines.
        const text = node.lines.filter((line) => dyPt + line.bounds.yPt + 1e-6 < clipEndPt)
          .flatMap((line) => line.placements).filter((placement) => placement.kind === 'text')
          .map((placement) => placement.text).join('');
        return text.length > 0 ? [text] : [];
      }
      if (node.kind !== 'table') return [];
      const endPt = node.clipBounds === undefined
        ? clipEndPt : Math.min(clipEndPt, dyPt + node.clipBounds.yPt + node.clipBounds.heightPt);
      return node.rows.flatMap((placed) => placed.cells.flatMap((placedCell) => placedCell.blocks.flatMap((block) => {
        const blockDyPt = dyPt + placedCell.flowBounds.yPt + block.offsetPt;
        const layout = block.layout as PaintNode;
        return walk(layout, layout.kind === 'table' ? blockDyPt : blockDyPt - layout.flowBounds.yPt, endPt);
      })));
    };
    return page.layers.body.flatMap((node) => walk(node, 0, Number.POSITIVE_INFINITY)).join(',');
  });
  const rowsFrom = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, index) => `r${from + index}`).join(',');
  const sourceRows = (count: number, cantSplit = false) => Array.from({ length: count }, (_, index) => row(`r${index}`, cantSplit));
  const linesOf = (prefix: string, count: number) => Array.from({ length: count }, (_, index) => paragraph(`${prefix}${index + 1}`));
  const lineTexts = (count: number) => Array.from({ length: count }, (_, index) => `l${index + 1}`).join(',');
  // An auto header row of twelve lines (120pt), taller than every 100pt band.
  const autoHeader = (cantSplit = false) => ({
    ...row('', cantSplit, true), cells: [{ ...cell(''), content: linesOf('l', 12) }],
  });
  // An exact 95pt header row: the margin band (100pt) holds it, the 80pt band
  // a three-line page header leaves does not.
  const exactHeader = (cantSplit = false) => ({ ...row('hd', cantSplit, true), rowHeight: 95, rowHeightRule: 'exact' });
  const threeLineHeader = { headers: { default: { body: linesOf('h', 3) }, first: null, even: null } };
  const floating = (rows: readonly object[]) => ({
    ...(tableOf(rows) as object),
    tblpPr: {
      leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0,
      horzAnchor: 'text', horzSpecified: true, vertAnchor: 'text', tblpX: 0, tblpY: 0,
    },
  });
  const nested = (rows: readonly object[]) => tableOf([{
    ...row(''), cells: [{ ...cell(''), content: [tableOf(rows), paragraph('')] }],
  }]);
  const ownerSegmented = () => tableOf([exactHeader(), {
    ...row(''),
    cells: [{ ...cell(''), content: [paragraph('fr', frame({ vAnchor: 'page', hAnchor: 'page', y: 30 })), paragraph('x')] }],
  }, ...sourceRows(15)]);
  const twelveThenRows = [lineTexts(10), `l11,l12,${rowsFrom(0, 7)}`, `${rowsFrom(8, 14)},p`];
  const headerThenRows = ['hd', rowsFrom(0, 7), `${rowsFrom(8, 14)},p`];
  it.each([
    // The auto header row splits on page 1; pages 2 and 3 leave it out.
    ['an auto header row taller than every band', () => ({ body: [tableOf([autoHeader(), ...sourceRows(15)]), paragraph('p')] }), twelveThenRows],
    // Every page of the section offers the 80pt band (mode 15), or a
    // story-narrowed page start places whole rows (before mode 15).
    ['a header row between the story-narrowed band and the margin band', () => ({
      ...threeLineHeader, body: [tableOf([exactHeader(), ...sourceRows(15)]), paragraph('p')],
    }), headerThenRows],
    ['a cantSplit header row between the two bands', () => ({
      ...threeLineHeader, body: [tableOf([exactHeader(true), ...sourceRows(15, true)]), paragraph('p')],
    }), headerThenRows],
    // Kept whole, the cantSplit row is clipped at the band end on page 1.
    ['a cantSplit auto header row taller than every band', () => ({
      body: [tableOf([autoHeader(true), ...sourceRows(15, true)]), paragraph('p')],
    }), [lineTexts(12), rowsFrom(0, 9), `${rowsFrom(10, 14)},p`]],
    ['a floating table with a header row between the two bands', () => ({
      ...threeLineHeader, body: [floating([exactHeader(), ...sourceRows(15)]), paragraph('p')],
    }), headerThenRows],
    ['a floating table with an auto header row taller than every band', () => ({
      body: [floating([autoHeader(), ...sourceRows(15)]), paragraph('p')],
    }), [lineTexts(12), rowsFrom(0, 9), `${rowsFrom(10, 14)},p`]],
    // The nested table's fresh band is its cell's band on a fresh page.
    ['a nested table with an auto header row taller than every band', () => ({
      body: [nested([autoHeader(), ...sourceRows(15)]), paragraph('p')],
    }), twelveThenRows],
    ['an owner-segmented table with a header row between the two bands', () => ({
      ...threeLineHeader, body: [ownerSegmented(), paragraph('p')],
    }), ['hd,fr,x', rowsFrom(0, 7), `${rowsFrom(8, 14)},p`]],
  ] as const)('ends the pagination of %s', (_name, over, expected) => {
    for (const settings of bothModes) {
      expect(pageTexts(narrowPages({ ...noStories, section, ...over() }, settings))).toEqual(expected);
    }
  });

  // A 100pt exact header row fills the 100pt band that every page offers:
  // repeated, it would leave the source row recovered below it past the
  // band end, consumed without being painted. It is left out of those
  // fragments, as at a story-narrowed page start.
  it('leaves out a repeated header row that fills a band no fresh page enlarges', () => {
    const header = { ...row('hd', false, true), rowHeight: 100, rowHeightRule: 'exact' };
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [tableOf([header, ...sourceRows(15)]), paragraph('p')] }, settings);
      expect(pageTexts(pages)).toEqual(['hd', rowsFrom(0, 9), `${rowsFrom(10, 14)},p`]);
    }
  });

  // The same with a 95pt exact header row and a 6pt top cell margin: the
  // source row starts inside the band (115pt), its content past the band end
  // (121pt). Its line is painted on page 2, inside the clip.
  it('leaves out a repeated header row whose source content would start past the band end', () => {
    const header = { ...row('hd', false, true), rowHeight: 95, rowHeightRule: 'exact' };
    for (const settings of bothModes) {
      const table = { ...(tableOf([header, ...sourceRows(15)]) as object), cellMarginTop: 6 };
      const pages = narrowPages({ ...noStories, section, body: [table, paragraph('p')] }, settings);
      const texts = paintedTexts(pages);
      expect(texts).toEqual(pageTexts(pages));
      expect(texts[0]).toBe('hd');
      expect(texts.slice(1).join(',')).toBe(`${rowsFrom(0, 14)},p`);
      for (const page of pages.slice(1)) {
        const placed = page.layers.body[0]!;
        if (placed.kind !== 'table' || placed.clipBounds === undefined) continue;
        const clipEnd = placed.clipBounds.yPt + placed.clipBounds.heightPt;
        for (const placedRow of placed.rows) {
          expect(placedRow.cells[0]!.contentBounds.yPt).toBeLessThan(clipEnd);
        }
      }
    }
  });

  // Round-3 shapes of the same loss, each painted on page 2 without the
  // header row: a second cell whose 6pt top margin puts its content past
  // the band end while the first cell's starts inside it; 6pt of paragraph
  // spacing before the line; a nested 110pt exact row under a 100pt header
  // row (clipped to nothing in the nested table); a nested table whose own
  // 95pt header row and 6pt top margin leave its content past its clip.
  const marginCell = (text: string) => ({ ...cell(text), marginTop: 6 });
  it.each([
    ['a second cell with a top margin', 95, () => [...sourceRows(1).map((source) => ({
      ...source, cells: [{ ...cell('r0'), widthPt: 40 }, { ...marginCell('s0'), widthPt: 40 }],
    })), ...sourceRows(3).slice(1)], 'r0,s0'],
    ['paragraph spacing before the line', 95, () => [{
      ...row(''), cells: [{ ...cell(''), content: [{ ...paragraph('r0'), spaceBefore: 6 }] }],
    }, ...sourceRows(3).slice(1)], 'r0'],
    ['a hidden paragraph and a top margin', 95, () => [{
      ...row(''), cells: [{ ...marginCell(''), content: [{ ...paragraph(''), markVanish: true }, paragraph('r0')] }],
    }, ...sourceRows(3).slice(1)], 'r0'],
    ['a nested exact header row taller than the band', 100, () => [{
      ...row(''), cells: [{ ...cell(''), content: [tableOf([{ ...row('x', false, true), rowHeight: 110, rowHeightRule: 'exact' }, row('y')]), paragraph('')] }],
    }, ...sourceRows(3).slice(1)], 'x'],
    ['a nested exact row taller than the band', 100, () => [{
      ...row(''), cells: [{ ...cell(''), content: [tableOf([{ ...row('x'), rowHeight: 110, rowHeightRule: 'exact' }, row('y')]), paragraph('')] }],
    }, ...sourceRows(3).slice(1)], 'x'],
  ] as const)('leaves out a repeated header row above %s past the band end', (_name, headerPt, rows, firstShown) => {
    const header = { ...row('hd', false, true), rowHeight: headerPt, rowHeightRule: 'exact' };
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [tableOf([header, ...rows()]), paragraph('p')] }, settings);
      const texts = paintedTexts(pages);
      expect(texts).toEqual(pageTexts(pages));
      expect(texts[0]).toBe('hd');
      expect(texts[1]!.startsWith(firstShown)).toBe(true);
      expect(texts.join(',')).not.toMatch(/hd,.*hd/);
    }
  });

  // A cantSplit row of rotated text (§17.4.72) with a 6pt top margin below
  // a 95pt header row: the text box starts past the band end. The row is
  // painted on page 2 without the header row, its text inside the clip.
  it('leaves out a repeated header row above rotated cell text past the band end', () => {
    const header = { ...row('hd', false, true), rowHeight: 95, rowHeightRule: 'exact' };
    const rotated = { ...row('', true), cells: [{ ...marginCell('rotated'), textDirection: 'tbRl' }] };
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [tableOf([header, rotated, row('r1')]), paragraph('p')] }, settings);
      const placed = pages[1]!.layers.body[0]!;
      expect(placed.kind).toBe('table');
      if (placed.kind !== 'table') continue;
      expect(placed.rows.map((placedRow) => placedRow.repeatedHeader === true)).not.toContain(true);
      // The rotated content box, mapped into the table as canvas-table.ts paints it.
      const placedCell = placed.rows[0]!.cells[0]!;
      const m = placedCell.verticalText!.transform;
      const box = placedCell.contentBounds;
      const topPt = Math.min(m.b * box.xPt + m.d * box.yPt + m.f, m.b * (box.xPt + box.widthPt) + m.d * box.yPt + m.f,
        m.b * box.xPt + m.d * (box.yPt + box.heightPt) + m.f, m.b * (box.xPt + box.widthPt) + m.d * (box.yPt + box.heightPt) + m.f);
      expect(placed.clipBounds === undefined || topPt < placed.clipBounds.yPt + placed.clipBounds.heightPt).toBe(true);
      expect(pageTexts(pages).join(',')).toContain('rotated');
    }
  });

  // #2505: on a band that cell margins, rules or cell spacing exhaust, a
  // nested table would be consumed under a zero-height clip. Mode 15 keeps
  // the 4pt band of the narrow stories (no whole-row rule there).
  // A recovery stands only on ink that the band holds whole: a clip that
  // cuts an ink box may show a gap of the glyph. So the nested rows hold a
  // 2pt glyph here, and the same inputs with a 10pt "x", which the 4pt
  // band can only cut, are pinned to the renderer before #2505 (`cutByBand`
  // below, snapshots written on its sources, a pagination that did not
  // converge included).
  type Inked = (text: string) => object;
  const small: Inked = (text) => ({ ...row(''), cells: [{ ...cell(''), content: [{ ...paragraph(''), runs: [textRun(text, 2)] }] }] });
  const pinned = (pages: ReturnType<typeof pagesOf>) => [pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)];
  const marginAbove = (inked: Inked) => {
    const inner = { ...inked('x'), rowHeight: 20, rowHeightRule: 'exact' };
    const outer = tableOf([{ ...row('', true), cells: [{ ...cell(''), marginTop: 4, content: [tableOf([inner]), paragraph('')] }] }]);
    return narrowPages({ body: [outer, paragraph('p')] }, { compatibilityMode: 15 });
  };
  it('reclaims a margin above a nested row even when the outer row cannot split', () => {
    expect(paintedTexts(marginAbove(small))[0]).toBe('x');
  });

  const borderInBand = (inked: Inked, cantSplit: boolean) => {
    const inner = { ...inked('x'), rowHeight: 20, rowHeightRule: 'exact' };
    const borders = { ...noBorders, top: { style: 'single', width: 1, color: null } };
    const outerRow = { ...row('', cantSplit), cells: [{ ...cell(''), content: [tableOf([inner]), paragraph('')] }],
      ...(cantSplit ? { rowHeight: 20, rowHeightRule: 'exact' } : {}) };
    const outer = { ...tableOf([outerRow]), cellMarginTop: 3, borders };
    return narrowPages({ body: [outer, paragraph('p')] }, { compatibilityMode: 15 });
  };
  it.each([false, true])('reserves the top border inside the cell band (cantSplit %s)', (cantSplit) => {
    expect(paintedTexts(borderInBand(small, cantSplit))[0]).toBe('x');
  });

  const clippedNestedPages = (inked: Inked, cantSplit: boolean, labels: string[], rule = 'exact') => {
    const exact = { rowHeight: 20, rowHeightRule: 'exact' };
    const inner = tableOf(labels.map(label => ({ ...inked(label), ...exact })));
    const height = rule === 'auto' ? {} : { rowHeight: 20, rowHeightRule: rule };
    const outer = { ...row('', cantSplit), ...height, cells: [{ ...cell(''), content: [inner, paragraph('')] }] };
    const top = { style: 'single', width: 1, color: null };
    const borders = { ...noBorders, top, bottom: { ...top, width: 3 } };
    const table = { ...tableOf([outer]), cellMarginTop: 4, borders };
    return narrowPages({ body: [table, paragraph('p')] }, { compatibilityMode: 15 });
  };

  it.each([false, true])('ignores the bottom rule below the page clip for an exact row (cantSplit %s)', (cantSplit) => {
    const pages = clippedNestedPages(small, cantSplit, ['x']);
    expect(paintedTexts(pages)[0]).toBe('x');
    const placed = bodyTables(pages)[0]![0]!;
    const placedCell = placed.rows[0]!.cells[0]!;
    expect(placedCell.blocks[0]!.offsetPt).toBeCloseTo(1);
    expect(placedCell.clipBounds?.heightPt).toBeCloseTo(20);
    expect(placed.clipBounds?.heightPt).toBeCloseTo(4);
  });

  it.each(['atLeast', 'auto'])('clips the %s row when both borders exhaust the band', (rule) => {
    const pages = clippedNestedPages(small, false, ['x'], rule);
    expect(paintedTexts(pages)).toEqual(['x', 'p']);
    expect(bodyTables(pages)[0]![0]!.clipBounds?.heightPt).toBeCloseTo(4);
  });

  const spacedCells = (inked: Inked) => {
    const inner = { ...inked('x'), rowHeight: 20, rowHeightRule: 'exact' };
    const outer = { ...row(''), cells: [{ ...cell(''), content: [tableOf([inner]), paragraph('')] }] };
    const table = { ...tableOf([outer]), cellMarginTop: 4, __tableLayout: {
      effectiveStyleId: null, ordinaryFlow: true,
      grid: { authored: false, columns: [], requiredColumnCount: 0 },
      preferredWidth: null, layout: { kind: 'fixed' }, cellSpacing: { kind: 'dxa', value: '40' },
    } };
    return narrowPages({ body: [table, paragraph('p')] }, { compatibilityMode: 15 });
  };
  it('leaves room for nested content when separated spacing exhausts the band', () => {
    expect(paintedTexts(spacedCells(small))).toEqual(['x', 'p']);
  });

  it('keeps the trailing border outside the clip as nested rows continue', () => {
    const pages = clippedNestedPages(small, false, ['x', 'y']);
    expect(paintedTexts(pages)).toEqual(['x', 'y', 'p']);
  });

  // A 4pt margin fills the 4pt band; beside a footnote the nested table
  // keeps its clip above the note area. A 5pt margin exceeds the band:
  // before mode 15 the whole-row rule already shows the row, and in mode
  // 15 the pagination did not converge. Before mode 15 the footnoted row
  // is left as it was (`cutByBand`): retaken, it is the whole 20pt row,
  // which with its note would not be admitted to a 4pt page.
  const marginFills = (inked: Inked, settings: (typeof bothModes)[number], marginTop = 4) => {
    const inner = { ...inked('x'), rowHeight: 20, rowHeightRule: 'exact' };
    return narrowPages({ body: [{ ...nested([inner, inked('y')]), cellMarginTop: marginTop }, paragraph('p')] }, settings);
  };
  const notedPages = (fontSize: number | undefined, settings: (typeof bothModes)[number]) => {
    const held = { ...cell(''), content: [{ ...paragraph(''), runs: [
      textRun('r', fontSize), { ...textRun('1', fontSize), noteRef: { kind: 'footnote', id: 'f1' }, vertAlign: 'super' },
    ] }] };
    const noted = { ...nested([{ ...row(''), rowHeight: 20, rowHeightRule: 'exact', cells: [held] }]), cellMarginTop: 4 };
    return narrowPages({ body: [noted, paragraph('p')], footnotes: oneFootnote }, settings);
  };
  it('keeps nested rows visible when the outer margin exhausts the band', () => {
    expect(paintedTexts(marginFills(small, mode15))).toEqual(['x', 'y', 'p']);
    // Before mode 15 retaking the first fragment gives the whole 20pt row,
    // taller than the fragment it would replace, so that one stays; the
    // second row is recovered on its page.
    expect(paintedTexts(marginFills(small, undefined))).toEqual(['', 'y', 'p']);
    const pages = notedPages(2, mode15);
    expect(paintedTexts(pages)).toEqual(['r1', 'p']);
    expect(pages.map((page) => page.layers.notes.length)).toEqual([1, 0]);
    const placed = bodyTables(pages)[0]![0]!;
    const block = placed.rows[0]!.cells[0]!.blocks[0]!;
    const clip = block.layout.clipBounds!;
    const top = placed.rows[0]!.cells[0]!.flowBounds.yPt + block.offsetPt + clip.yPt;
    expect(top).toBeCloseTo(76);
    expect(top + clip.heightPt).toBeLessThanOrEqual(pages[0]!.layers.notes[0]!.flowBounds.yPt);
    expect(paintedTexts(marginFills(row, undefined, 5))).toEqual(['x,y', 'p']);
    expect(paintedTexts(marginFills(small, { compatibilityMode: 15 }, 5))).toEqual(['x', 'y', 'p']);
  });

  const mode15 = { compatibilityMode: 15 } as const;
  const cutByBand = {
    'a nested row below a margin of a cantSplit row': () => marginAbove(row),
    'a nested row below a top border (cantSplit false)': () => borderInBand(row, false),
    'a nested row below a top border (cantSplit true)': () => borderInBand(row, true),
    'a nested row between two rules (exact, cantSplit false)': () => clippedNestedPages(row, false, ['x']),
    'a nested row between two rules (exact, cantSplit true)': () => clippedNestedPages(row, true, ['x']),
    'a nested row between two rules (atLeast)': () => clippedNestedPages(row, false, ['x'], 'atLeast'),
    'a nested row between two rules (auto)': () => clippedNestedPages(row, false, ['x'], 'auto'),
    'a nested row below cell spacing': () => spacedCells(row),
    'two nested rows between two rules': () => clippedNestedPages(row, false, ['x', 'y']),
    'two nested rows below a 4pt margin': () => marginFills(row, mode15),
    'two nested rows below a 4pt margin, before mode 15': () => marginFills(row, undefined),
    'two nested rows below a 5pt margin': () => marginFills(row, mode15, 5),
    'a footnoted nested row below a 4pt margin': () => notedPages(undefined, mode15),
    'a footnoted nested row below a 4pt margin, before mode 15': () => notedPages(undefined, undefined),
    'a footnoted nested row of 2pt glyphs below a 4pt margin, before mode 15': () => notedPages(2, undefined),
  } as const;
  it.each(Object.keys(cutByBand) as (keyof typeof cutByBand)[])('leaves %s as it was where the band would cut the glyph', (name) => {
    let outcome: unknown;
    try {
      outcome = pinned(cutByBand[name]());
    } catch (error) {
      outcome = String(error);
    }
    expect(outcome).toMatchSnapshot();
  });

  // A cell beside the recovered one. The 4pt band (y 76..80), a 20pt exact
  // row of two cells: a nested 20pt exact row "x" below a 4pt top margin,
  // and a 2pt "V". Where the renderer before #2505 already showed "V", the
  // cell that holds it, the rows, the fragments and the page of the
  // paragraph after the table are its output (merge base 327b7040b; the
  // snapshot leaves out the recovered cell alone); "x" is recovered where
  // that leaves them so. Where "V" was lost as well, both are recovered.
  const besideNested = (cantSplit: boolean, sibling: object, inked: Inked = small) => {
    const inner = { ...inked('x'), rowHeight: 20, rowHeightRule: 'exact' };
    const data = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact', cells: [
      { ...cell(''), widthPt: 40, marginTop: 4, content: [tableOf([inner]), paragraph('')] },
      { ...cell(''), widthPt: 40, content: [{ ...paragraph(''), runs: [textRun('V', 2)] }], ...sibling },
    ] };
    return narrowPages({ body: [tableOf([data]), paragraph('p')] }, { compatibilityMode: 15 });
  };
  const besideRecovered = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.map((node) => node.kind !== 'table'
    ? [node.kind, node.flowBounds.yPt]
    : [node.clipBounds?.heightPt ?? null, node.flowBounds.heightPt, ...node.rows.map((placed) => [
      placed.flowBounds.yPt, placed.flowBounds.heightPt, placed.cells[1]!.flowBounds, placed.cells[1]!.contentBounds,
      placed.cells[1]!.blocks.map((block) => placed.cells[1]!.flowBounds.yPt + block.offsetPt),
    ])]));
  const visibleSiblings = {
    'no margins': {},
    'a 1pt top and a 4pt bottom margin': { marginTop: 1, marginBottom: 4 },
    'a 4pt bottom margin': { marginBottom: 4 },
    'a 2pt top margin': { marginTop: 2 },
  } as const;
  describe.each([false, true])('beside a recovered nested table (cantSplit %s)', (cantSplit) => {
    it.each(Object.keys(visibleSiblings) as (keyof typeof visibleSiblings)[])('leaves a visible cell with %s as it was', (name) => {
      const pages = besideNested(cantSplit, visibleSiblings[name]);
      expect(besideRecovered(pages)).toMatchSnapshot();
      expect(paintedTexts(pages)[0]).toBe('x,V');
    });
    it.each([
      ['a 4pt top margin', { marginTop: 4 }],
      ['a 4pt top and a 4pt bottom margin', { marginTop: 4, marginBottom: 4 }],
      ['a 6pt top margin', { marginTop: 6 }],
    ] as const)('recovers a cell hidden by %s as well', (_name, sibling) => {
      expect(paintedTexts(besideNested(cantSplit, sibling))[0]).toBe('x,V');
    });
    it('recovers the nested table beside an empty cell with margins', () => {
      expect(paintedTexts(besideNested(cantSplit, { content: [paragraph('')], marginTop: 4, marginBottom: 4 }))[0]).toBe('x');
    });
    // The nested row holding a 10pt "x", which the band would cut.
    it.each([
      ...Object.entries(visibleSiblings),
      ['a 4pt top margin', { marginTop: 4 }],
      ['a 4pt top and a 4pt bottom margin', { marginTop: 4, marginBottom: 4 }],
      ['a 6pt top margin', { marginTop: 6 }],
      ['no content and margins', { content: [paragraph('')], marginTop: 4, marginBottom: 4 }],
    ] as const)('leaves a glyph the band would cut beside a cell with %s as it was', (_name, sibling) => {
      expect(pinned(besideNested(cantSplit, sibling, row))).toMatchSnapshot();
    });
  });

  // Content inside the nested table itself. The 4pt band (y 76..80), a 20pt
  // exact outer row of one cell with a top and a 4pt bottom margin, holding
  // a nested table one or two levels down. A cell is recovered only when
  // the page clip shows nothing of it at any depth: a nested header row or
  // one nested cell that the renderer before #2505 already showed keeps
  // the whole fragment as it was (snapshots of merge base 327b7040b).
  const tiny = (text: string, over: object = {}) => ({
    ...cell(''), widthPt: 40, content: [{ ...paragraph(''), runs: [textRun(text, 2)] }], ...over,
  });
  const exactRow = (cells: readonly object[], rowHeight = 20) => ({ ...row(''), cells, rowHeight, rowHeightRule: 'exact' });
  const nestedContents = {
    'a header row above a row': [{ ...exactRow([{ ...tiny('H'), widthPt: 80 }], 3), isHeader: true }, exactRow([cell('x')])],
    'a cell beside a cell with a margin': [exactRow([tiny('H'), tiny('X', { marginTop: 2 })])],
    'one row': [exactRow([cell('x')])],
    'one row of a 2pt glyph': [exactRow([tiny('x', { widthPt: 80 })])],
    'two cells with 4pt margins': [exactRow([tiny('H', { marginTop: 4 }), tiny('X', { marginTop: 4 })])],
  } as const;
  const deepGeometry = (node: PaintNode): unknown => node.kind !== 'table' ? [node.kind, node.flowBounds.yPt] : [
    node.clipBounds ?? null, node.flowBounds, ...node.rows.map((placed) => [placed.flowBounds, ...placed.cells.map((placedCell) => [
      placedCell.flowBounds, placedCell.contentBounds, placedCell.clipBounds ?? null,
      placedCell.blocks.map((block) => [block.offsetPt, deepGeometry(block.layout as PaintNode)]),
    ])]),
  ];
  const insideNested = (name: keyof typeof nestedContents, depth: number, marginTop: number, cantSplit: boolean) => {
    const inner = tableOf(nestedContents[name]);
    const held = depth === 1 ? inner : tableOf([exactRow([{ ...cell(''), content: [inner, paragraph('')] }])]);
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact',
      cells: [{ ...cell(''), marginTop, marginBottom: 4, content: [held, paragraph('')] }] };
    return narrowPages({ body: [tableOf([outer]), paragraph('p')] }, { compatibilityMode: 15 });
  };
  const nestedCases = (Object.keys(nestedContents) as (keyof typeof nestedContents)[]).flatMap((name) => (
    [1, 2].flatMap((depth) => [2, 4].flatMap((marginTop) => [true, false].map((cantSplit) => [name, depth, marginTop, cantSplit] as const)))));
  // Unchanged: a cantSplit row whose nested table already showed content
  // below the 2pt margin, and one whose nested cells are hidden by their
  // own margins (a cantSplit row keeps its nested tables whole).
  // Unchanged as well: the row of a 10pt "x", which the band would cut.
  const nestedUnchanged = (name: string, marginTop: number, cantSplit: boolean) => (
    name === 'one row' || (cantSplit && (marginTop === 2 || name === 'two cells with 4pt margins')));
  it.each(nestedCases.filter(([name, , marginTop, cantSplit]) => nestedUnchanged(name, marginTop, cantSplit)))(
    'leaves a nested table of %s as it was (depth %s, %spt top margin, cantSplit %s)', (name, depth, marginTop, cantSplit) => {
      const pages = insideNested(name, depth, marginTop, cantSplit);
      expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
    });
  // Recovered: nothing of the cell was shown (the renderer before #2505
  // painted no text, or did not converge for the split header row).
  const nestedRecovered = {
    'a header row above a row': [['H,x', '', '', '', 'p'], ['H', 'H,x', 'p']],
    'a cell beside a cell with a margin': [['H,X', '', '', '', 'p'], ['H,X', 'p']],
    'one row': [[], []],
    'one row of a 2pt glyph': [['x', '', '', '', 'p'], ['x', 'p']],
    'two cells with 4pt margins': [[], ['H,X', 'p']],
  } as const;
  // A split header row two levels down does not converge, as before.
  const nestedThrows = (name: string, depth: number, cantSplit: boolean) => (
    name === 'a header row above a row' && depth === 2 && !cantSplit);
  it.each(nestedCases.filter(([name, depth, marginTop, cantSplit]) => (
    !nestedUnchanged(name, marginTop, cantSplit) && !nestedThrows(name, depth, cantSplit))))(
    'recovers a nested table of %s (depth %s, %spt top margin, cantSplit %s)', (name, depth, marginTop, cantSplit) => {
      expect(paintedTexts(insideNested(name, depth, marginTop, cantSplit))).toEqual(nestedRecovered[name][cantSplit ? 0 : 1]);
    });
  it.each([2, 4])('still fails to paginate a split nested header row two levels down (%spt top margin)', (marginTop) => {
    expect(() => insideNested('a header row above a row', 2, marginTop, false)).toThrow('did not converge');
  });

  // A block that paints without ink (a fill, a border) above a nested
  // table that the clip hides, in a cell with a 2pt top and a 4pt bottom
  // margin: the block is shown at y=78..80, so the cell is left as it was,
  // and the block does not move. The split row recovers "x" only where the
  // renderer before #2505 leaves the painted block where it was.
  const rule = { width: 1, color: '000000', style: 'single' };
  const inklessAbove = {
    'a nested table of a shaded cell': tableOf([exactRow([{ ...cell(''), background: 'FFFF00' }], 2)]),
    'a nested table of a bordered cell': {
      ...(tableOf([exactRow([cell('')], 2)]) as object),
      borders: { top: rule, bottom: rule, left: rule, right: rule, insideH: null, insideV: null },
    },
    'a shaded paragraph': { ...paragraph(''), shading: 'FFFF00' },
    'a bordered paragraph': { ...paragraph(''), borders: { top: rule, bottom: rule, left: null, right: null, between: null } },
  } as const;
  const belowInkless = (name: keyof typeof inklessAbove, cantSplit: boolean) => {
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact', cells: [{
      ...cell(''), marginTop: 2, marginBottom: 4,
      content: [inklessAbove[name], tableOf([exactRow([cell('x')])]), paragraph('')],
    }] };
    return narrowPages({ body: [tableOf([outer]), paragraph('p')] }, { compatibilityMode: 15 });
  };
  describe.each([true, false])('below a block that paints without ink (cantSplit %s)', (cantSplit) => {
    it.each(Object.keys(inklessAbove) as (keyof typeof inklessAbove)[])('leaves %s and the row as they were', (name) => {
      const pages = belowInkless(name, cantSplit);
      expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
    });
  });

  // Ink that an indent or a table offset leaves beside the clip is not
  // shown: a 2pt "x" in a 40pt nested cell below a 4pt top margin. Indented
  // 50pt it lies past the content clip of its cell, and in a nested table
  // offset by 100pt past the clip of the 80pt exact-height cell around it;
  // retaking the fragment would show nothing, so it is left as it was. An
  // indent of 30pt keeps the glyph inside the clip, and it is recovered.
  const offsetInk = (indentLeft: number, tblInd: number, cantSplit: boolean, fontSize = 2) => {
    const inked = { ...paragraph(''), indentLeft, runs: [textRun('x', fontSize)] };
    const inner = { ...(tableOf([exactRow([{ ...cell(''), widthPt: 40, content: [inked] }])]) as object), colWidths: [40], tblInd };
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact',
      cells: [{ ...cell(''), marginTop: 4, marginBottom: 4, content: [inner, paragraph('')] }] };
    return narrowPages({ body: [tableOf([outer]), paragraph('p')] }, { compatibilityMode: 15 });
  };
  it.each([[50, 0, true], [50, 0, false], [0, 100, true], [0, 100, false]])(
    'leaves ink beside the clip as it was (indent %spt, table offset %spt, cantSplit %s)', (indentLeft, tblInd, cantSplit) => {
      const pages = offsetInk(indentLeft, tblInd, cantSplit);
      expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
    });
  it.each([[true, ['x', '', '', '', 'p']], [false, ['x', 'p']]])(
    'recovers ink that an indent keeps inside the clip (cantSplit %s)', (cantSplit, texts) => {
      expect(paintedTexts(offsetInk(30, 0, cantSplit))).toEqual(texts);
    });

  // Clips are intersected, not read one by one: an 8pt "x" in the 40pt
  // nested table offset towards the right edge of the 80pt exact-height
  // cell, with or without a negative indent that pulls it back.
  const straddling = [70, 76, 82, 90].flatMap((tblInd) => [-4, 0].flatMap((indentLeft) => (
    [true, false].map((cantSplit) => [tblInd, indentLeft, cantSplit] as const))));
  // Offset 82pt with a -4pt indent, the glyph spans x=78..86 of the cell:
  // it overlaps the cell clip (to 80) and the nested content clip (from
  // 82), which do not meet, so nothing of it is painted. The 4pt band cuts
  // the 8pt glyph down the page at every offset, so every case is left as
  // it was; a 2pt glyph that every clip holds whole is recovered.
  it.each(straddling)(
    'leaves ink between clips that do not meet (table offset %spt, indent %spt, cantSplit %s)', (tblInd, indentLeft, cantSplit) => {
      const pages = offsetInk(indentLeft, tblInd, cantSplit, 8);
      expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
    });
  it.each([70, 76].flatMap((tblInd) => [true, false].map((cantSplit) => [tblInd, cantSplit] as const)))(
    'recovers ink inside every clip at once (table offset %spt, cantSplit %s)', (tblInd, cantSplit) => {
      const pages = offsetInk(0, tblInd, cantSplit);
      expect(paintedTexts(pages)[0]).toBe('x');
      expect(pages).toHaveLength(cantSplit ? 5 : 2);
    });

  // A sibling cell that paints only itself: a cell without content, with a fill, with
  // borders or with both, beside a cell whose 4pt margins hide a nested 2pt
  // row of "x". Where that paint is shown in the band, the row is recovered
  // inside the geometry the paint has, or not at all: the fragments, their
  // clips and borders, the rows, and the box and fill of every cell are
  // pinned to the renderer before #2505 (snapshots written on its sources).
  const ownPaints = {
    'a fill': { background: 'FFFF00' },
    borders: { borders: { ...noBorders, top: rule, bottom: rule, left: rule, right: rule } },
    'a fill and borders': { background: 'FFFF00', borders: { ...noBorders, top: rule, bottom: rule, left: rule, right: rule } },
  } as const;
  const besideOwnPaint = (name: keyof typeof ownPaints, cantSplit: boolean, heightRule: string) => {
    const hidden = { ...cell(''), widthPt: 40, marginTop: 4, marginBottom: 4,
      content: [{ ...(tableOf([exactRow([tiny('x')], 2)]) as object), colWidths: [40] }, paragraph('')] };
    const outer = { ...row('', cantSplit), cells: [hidden, { ...cell(''), widthPt: 40, content: [], ...ownPaints[name] }],
      ...(heightRule === 'auto' ? {} : { rowHeight: 20, rowHeightRule: heightRule }) };
    return narrowPages({
      body: [{ ...(tableOf([outer]) as object), colWidths: [40, 40] } as unknown as BodyElement, paragraph('p')],
    }, { compatibilityMode: 15 });
  };
  const ownPaintCases = (Object.keys(ownPaints) as (keyof typeof ownPaints)[]).flatMap((name) => (
    [true, false].flatMap((cantSplit) => ['auto', 'atLeast', 'exact'].map((heightRule) => [name, cantSplit, heightRule] as const))));
  const ownPaintOf = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.map((node) => (
    node.kind !== 'table' ? [node.kind, node.flowBounds.yPt] : [
      node.flowBounds, node.clipBounds ?? null, node.borderClipBounds ?? null, node.borders,
      node.rows.map((placed) => [placed.flowBounds, placed.cells.map((placedCell) => [placedCell.flowBounds, placedCell.background ?? null])]),
    ])));
  // A split auto row of this shape does not paginate, as before #2505.
  const ownPaintThrows = (cantSplit: boolean, heightRule: string) => !cantSplit && heightRule === 'auto';
  it.each(ownPaintCases.filter(([, cantSplit, heightRule]) => !ownPaintThrows(cantSplit, heightRule)))(
    'keeps a sibling cell of %s as it was (cantSplit %s, %s row)', (name, cantSplit, heightRule) => {
      const pages = besideOwnPaint(name, cantSplit, heightRule);
      expect(ownPaintOf(pages)).toMatchSnapshot();
      // Inside that geometry "x" is shown in the atLeast row. The auto row
      // would shrink from 10pt to 2pt and the exact row lose 4pt, under the
      // shown fill or rules, so they are left as they were.
      expect(paintedTexts(pages)[0]).toBe(heightRule === 'atLeast' ? 'x' : '');
    });
  it.each(ownPaintCases.filter(([, cantSplit, heightRule]) => ownPaintThrows(cantSplit, heightRule)))(
    'still fails to paginate a split auto row beside a cell of %s', (name, cantSplit, heightRule) => {
      expect(() => besideOwnPaint(name, cantSplit, heightRule)).toThrow('did not converge');
    });

  // The painter snaps rules to device pixels (canvas-border.ts), so a rule
  // of a nested table stored just below the band can paint inside it. A
  // nested 20pt exact row of a 1pt "x" under a blue top rule, in a 20pt
  // exact row with 1pt top and 3pt bottom rules and a top margin that puts
  // the nested table half a point above the band end, at it, or half a
  // point below. What the production painter draws in blue on every page,
  // at one and two device pixels per point, is compared with the renderer
  // before #2505 (snapshots written on its sources) wherever that renderer
  // shows any of the rule in the band of the first page.
  const ruledNested = (style: string, width: number, marginTop: number, cantSplit: boolean) => {
    const inner = { ...(tableOf([exactRow([{ ...cell(''), content: [{ ...paragraph(''), runs: [textRun('x', 1)] }] }])]) as object),
      borders: { ...noBorders, top: { style, width, color: '0000FF' } } };
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact',
      cells: [{ ...cell(''), marginTop, marginBottom: 4, content: [inner, paragraph('')] }] };
    const top = { style: 'single', width: 1, color: null };
    const table = { ...(tableOf([outer]) as object), borders: { ...noBorders, top, bottom: { ...top, width: 3 } } } as unknown as BodyElement;
    return narrowPages({ body: [table, paragraph('p')] }, { compatibilityMode: 15 });
  };
  const bluePixelRows = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => [1, 2].map((dpr) => {
    const canvas = new Canvas(200 * dpr, 140 * dpr);
    const ctx = canvas.getContext('2d');
    ctx.scale(dpr, dpr);
    for (const node of page.layers.body) {
      if (node.kind === 'table') {
        paintTableLayout(node, { ctx: ctx as unknown as CanvasRenderingContext2D, scale: 1, dpr, resources: { paint() {} } } as never);
      }
    }
    const data = ctx.getImageData(50 * dpr, 0, 1, 140 * dpr).data;
    const rows: number[] = [];
    for (let index = 0; index < data.length; index += 4) {
      if (data[index + 2]! > 200 && data[index]! < 80 && data[index + 3]! > 20) rows.push(index / 4 / dpr);
    }
    return rows;
  }));
  const ruledCases = ['single', 'thick', 'double', 'triple'].flatMap((style) => [1, 2, 3].flatMap((width) => (
    [2.5, 3, 3.5].flatMap((marginTop) => [true, false].map((cantSplit) => [style, width, marginTop, cantSplit] as const)))));
  // Recovered: a split row under a 1pt or 2pt rule, of which the renderer
  // before #2505 shows no pixel in the band at either ratio (its nested
  // fragment is clipped to nothing). Every other case is left as it was.
  const ruledRecovered = (width: number, cantSplit: boolean) => !cantSplit && width < 3;
  it.each(ruledCases.filter(([, width, , cantSplit]) => !ruledRecovered(width, cantSplit)))(
    'paints a nested %s rule of %spt where it was (%spt top margin, cantSplit %s)', (style, width, marginTop, cantSplit) => {
      const pages = ruledNested(style, width, marginTop, cantSplit);
      expect([bluePixelRows(pages), paintedTexts(pages)]).toMatchSnapshot();
    });
  it.each(ruledCases.filter(([, width, , cantSplit]) => ruledRecovered(width, cantSplit)))(
    'recovers a split row under a nested %s rule of %spt (%spt top margin, cantSplit %s)', (style, width, marginTop, cantSplit) => {
      expect(paintedTexts(ruledNested(style, width, marginTop, cantSplit))).toEqual(['x', 'p']);
    });
  // The review case: a 2pt triple rule at the band end paints a rail one
  // pixel above its stored box at one device pixel per point.
  it('keeps the rail a snapped triple rule paints inside the band', () => {
    const rows = bluePixelRows(ruledNested('triple', 2, 3, true));
    expect(rows[0]).toEqual([[79], []]);
  });

  // Ink is what the painter draws, not the font box: glyphs whose ink is
  // small or far from the top of their box, measured and painted by a real
  // canvas with whatever face the host gives an unknown family. A glyph sits in a
  // nested 20pt exact row below a 4pt outer margin, pushed down by a space
  // before. Where the retry is taken (the nested table starts above the
  // margin it gave up), the production painter must draw text pixels in
  // the band at one and at two device pixels per point; where it is not,
  // the fragment is the one taken before the retry.
  // Glyphs with a gap inside their ink box (a colon, the dots of i and ¨)
  // are in the sweep because a clip may show only the gap: the retry
  // stands only on an ink box that lies whole inside the clips.
  const inkGlyphs = ['.', ',', "'", '_', '-', '˙', 'é', 'X', ':', ';', '!', '?', 'i', 'j', '¨', '='];
  const inkCases = inkGlyphs.flatMap((glyph) => [3, 6, 10, 14].flatMap((fontSize) => (
    [0, 1, 2].flatMap((spaceBefore) => [true, false].map((cantSplit) => [glyph, fontSize, spaceBefore, cantSplit] as const)))));
  const realInk = (glyph: string, fontSize: number, spaceBefore: number, cantSplit: boolean, over: object = {}, run: object = {}) => {
    const inked = { ...paragraph(''), spaceBefore, ...over, runs: [{ ...textRun(glyph, fontSize), fontFamily: 'RealInk', ...run }] };
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact', cells: [{
      ...cell(''), marginTop: 4, marginBottom: 4,
      content: [tableOf([exactRow([{ ...cell(''), content: [inked] }])]), paragraph('')],
    }] };
    // The stub metrics keep the stories and the band; only this run is
    // measured by the canvas that paints it.
    const stub = makeCtx();
    const real = new Canvas(10, 10).getContext('2d');
    const measure = new Proxy(stub, {
      get: (target, key) => (key !== 'measureText' ? Reflect.get(target, key) : (text: string) => {
        if (!target.font.includes('RealInk')) return target.measureText(text);
        real.font = target.font;
        return real.measureText(text);
      }),
      set: (target, key, value) => Reflect.set(target, key, value),
    });
    const pages = narrowPages({ body: [tableOf([outer]), paragraph('p')] }, { compatibilityMode: 15 }, measure);
    const table = bodyTables(pages)[0]![0]! as Extract<PaintNode, { kind: 'table' }>;
    const retaken = table.rows[0]!.cells[0]!.blocks[0]!.offsetPt < 4;
    const inkPixels = [1, 2].map((dpr) => {
      const canvas = new Canvas(200 * dpr, 140 * dpr);
      const ctx = canvas.getContext('2d');
      ctx.scale(dpr, dpr);
      paintTableLayout(table, { ctx: ctx as unknown as CanvasRenderingContext2D, scale: 1, dpr, resources: { paint() {} } } as never);
      const data = ctx.getImageData(0, 76 * dpr, 200 * dpr, 4 * dpr).data;
      let painted = 0;
      for (let index = 3; index < data.length; index += 4) if (data[index]! > 0) painted += 1;
      return painted;
    });
    return { retaken, inkPixels, pages: pages.length };
  };
  it.each(inkCases)('paints the ink it recovers, or leaves the fragment (%s at %spt, %spt before, cantSplit %s)',
    (glyph, fontSize, spaceBefore, cantSplit) => {
      const { retaken, inkPixels, pages } = realInk(glyph, fontSize, spaceBefore, cantSplit);
      if (retaken) {
        expect(inkPixels[0]).toBeGreaterThan(0);
        expect(inkPixels[1]).toBeGreaterThan(0);
        expect(pages).toBe(cantSplit ? 5 : 2);
      } else {
        // As before #2505: nothing of the cell in the band, and a cantSplit
        // row counted out over six pages.
        expect(inkPixels).toEqual([0, 0]);
        expect(pages).toBe(cantSplit ? 6 : 2);
      }
    });
  // The review cases and their control: the ink of a 10pt period lies at
  // the baseline, far below the band; a 16pt colon raised 4pt on a 10pt
  // exact line has its ink box across the band, which shows only the gap
  // between its dots; a 3pt capital lies whole inside the band.
  it('reads the ink of a glyph, not its font box, and only whole', () => {
    expect(realInk('.', 10, 0, true)).toEqual({ retaken: false, inkPixels: [0, 0], pages: 6 });
    const colon = realInk(':', 16, 0, true, { lineSpacing: { rule: 'exact', value: 10, explicit: true } }, { position: 4 });
    expect(colon).toEqual({ retaken: false, inkPixels: [0, 0], pages: 6 });
    const capital = realInk('X', 3, 0, true);
    expect(capital.retaken).toBe(true);
    expect(Math.min(...capital.inkPixels)).toBeGreaterThan(0);
    expect(capital.pages).toBe(5);
  });

  // Leading is not ink: a glyph on a line taller than its font box, in a
  // nested table below an outer margin that exhausts the band. Retaking
  // the fragment brings the line box into the clip; it stands only where
  // the font box of the glyph (0.8em above and 0.2em below the baseline)
  // reaches the clip too. Each case is pinned to the renderer before
  // #2505 where that renderer and this one agree, which the snapshot,
  // written on its sources, states.
  const ledPages = (lineSpacing: object | null, fontSize: number, bandMargin: number, cantSplit: boolean) => {
    const inked = { ...paragraph(''), lineSpacing, runs: [textRun('x', fontSize)] };
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact', cells: [{
      ...cell(''), marginTop: bandMargin, marginBottom: 4,
      content: [tableOf([exactRow([{ ...cell(''), content: [inked] }])]), paragraph('')],
    }] };
    return narrowPages({ body: [tableOf([outer]), paragraph('p')] }, { compatibilityMode: 15 });
  };
  const exact20 = { rule: 'exact', value: 20, explicit: true };
  const ledCases = [exact20, null].flatMap((lineSpacing) => [2, 10].flatMap((fontSize) => (
    [4, 6].flatMap((bandMargin) => [true, false].map((cantSplit) => (
      [lineSpacing ? 'exact 20pt' : 'auto', fontSize, bandMargin, cantSplit, lineSpacing] as const))))));
  // Shown by the retry: a 2pt glyph on an auto line, whose font box starts
  // at the line top. On the exact 20pt line the font box starts 18.4pt (2pt
  // glyph) or 8pt (10pt glyph) below it, past the 4pt band; and the band
  // would cut the 10pt glyph of an auto line.
  const ledShown = (name: string, fontSize: number) => name === 'auto' && fontSize === 2;
  it.each(ledCases.filter(([name, fontSize]) => !ledShown(name, fontSize)))(
    'leaves a glyph that only its leading would reach the clip (%s line, %spt glyph, %spt margin, cantSplit %s)',
    (_name, fontSize, bandMargin, cantSplit, lineSpacing) => {
      const pages = ledPages(lineSpacing, fontSize, bandMargin, cantSplit);
      expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
    });
  it.each(ledCases.filter(([name, fontSize]) => ledShown(name, fontSize)))(
    'recovers a glyph whose font box reaches the clip (%s line, %spt glyph, %spt margin, cantSplit %s)',
    (_name, fontSize, bandMargin, cantSplit, lineSpacing) => {
      expect(paintedTexts(ledPages(lineSpacing, fontSize, bandMargin, cantSplit))[0]).toBe('x');
    });

  // Rotated text (§17.4.72) is read where the cell transform paints it: a
  // glyph in a rotated cell of a nested 20pt exact row, below a 4pt outer
  // margin. The paragraph indent runs down the page in tbRl and tbRlV and
  // up it in btLr, so it decides whether the glyph lands in the 4pt band
  // once the nested table is retaken at the band start.
  const turnedPages = (textDirection: string, indentLeft: number, fontSize: number, cantSplit: boolean) => {
    const inked = { ...paragraph(''), indentLeft, runs: [textRun('x', fontSize)] };
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact', cells: [{
      ...cell(''), marginTop: 4, marginBottom: 4,
      content: [tableOf([exactRow([{ ...cell(''), textDirection, content: [inked] }])]), paragraph('')],
    }] };
    return narrowPages({ body: [tableOf([outer]), paragraph('p')] }, { compatibilityMode: 15 });
  };
  const turnedCases = ['tbRl', 'btLr', 'tbRlV'].flatMap((textDirection) => [0, 10, 17].flatMap((indentLeft) => (
    [2, 6].flatMap((fontSize) => [true, false].map((cantSplit) => [textDirection, indentLeft, fontSize, cantSplit] as const)))));
  // Shown by the retry: the glyph at the top of the 20pt cell, which is
  // the start of a tbRl or tbRlV line (no indent) and, in btLr, 17pt along
  // a line that starts at the cell bottom. Every other case keeps the
  // glyph 10pt or more below the band and is left as the renderer before
  // #2505 placed it (snapshots written on its sources).
  // The band would cut the 6pt glyph, and an upright tbRlV glyph retains
  // no ink along its line, so neither is read as shown.
  const turnedShown = (textDirection: string, indentLeft: number, fontSize: number) => (
    indentLeft === (textDirection === 'btLr' ? 17 : 0) && textDirection !== 'tbRlV' && fontSize === 2);
  it.each(turnedCases.filter(([textDirection, indentLeft, fontSize]) => !turnedShown(textDirection, indentLeft, fontSize)))(
    'leaves rotated text that stays outside the clip (%s, %spt indent, %spt glyph, cantSplit %s)',
    (textDirection, indentLeft, fontSize, cantSplit) => {
      const pages = turnedPages(textDirection, indentLeft, fontSize, cantSplit);
      expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
    });
  it.each(turnedCases.filter(([textDirection, indentLeft, fontSize]) => turnedShown(textDirection, indentLeft, fontSize)))(
    'recovers rotated text that lands in the clip (%s, %spt indent, %spt glyph, cantSplit %s)',
    (textDirection, indentLeft, fontSize, cantSplit) => {
      const pages = turnedPages(textDirection, indentLeft, fontSize, cantSplit);
      expect(paintedTexts(pages)[0]).toBe('x');
      expect(pages).toHaveLength(cantSplit ? 5 : 2);
    });

  // A one-row table of "x" inside `depth` splittable one-cell tables, each
  // of a 20pt exact row with a 4pt top margin. A table on a band without
  // height is not retaken, so the fragments taken grow with the depth and
  // at most with its square, not with a power of two: before #2505 the
  // count at depth 10 was `DEPTH_10_BEFORE` table layouts, and each level
  // now adds one retry, which takes the levels below it once more.
  const DEPTH_10_BEFORE = 56;
  const deepChain = (depth: number) => {
    let chain = tableOf([exactRow([tiny('x')])]);
    for (let level = 0; level < depth; level += 1) {
      chain = tableOf([exactRow([{ ...cell(''), marginTop: 4, content: [chain, paragraph('')] }])]);
    }
    tableWork.layouts = 0;
    const pages = narrowPages({ body: [chain, paragraph('p')] }, { compatibilityMode: 15 });
    return { texts: paintedTexts(pages), layouts: tableWork.layouts };
  };
  it.each([1, 2, 3, 5, 10])('recovers a table nested %s levels deep', (depth) => {
    expect(deepChain(depth).texts).toEqual(['x', 'p']);
  });
  it('bounds the fragments taken for ten nested levels', () => {
    const [five, ten] = [deepChain(5).layouts, deepChain(10).layouts];
    expect(ten).toBeLessThanOrEqual(DEPTH_10_BEFORE * 4);
    // Doubling the depth: at most the square, not the 32 times of 2^5.
    expect(ten).toBeLessThanOrEqual(five * 4);
  });

  // A paragraph below a 3pt space before, in a cell with a 2pt top and a
  // 4pt bottom margin. The cantSplit row is left as it was. The split row
  // never painted "x" on any page (every fragment held the paragraph
  // wholly past its clip): it is recovered in the fragment that holds it.
  const spacedPages = (cantSplit: boolean, spaceBefore = 3) => {
    const spaced = { ...paragraph(''), runs: [textRun('x', 2)], spaceBefore, background: 'FFFF00' };
    const outer = { ...row('', cantSplit), rowHeight: 20, rowHeightRule: 'exact',
      cells: [{ ...cell(''), marginTop: 2, marginBottom: 4, content: [paragraph(''), spaced] }] };
    return narrowPages({ body: [tableOf([outer]), paragraph('p')] }, { compatibilityMode: 15 });
  };
  it('leaves a cantSplit row whose paragraph lies below its spacing as it was', () => {
    const pages = spacedPages(true);
    expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
  });
  // Below the 3pt space the band would cut the glyph (y=79..81), so the
  // split row is left as it was too; below a 2pt space it holds it whole.
  it('leaves a split row whose paragraph the band would cut as it was', () => {
    const pages = spacedPages(false);
    expect([pages.map((page) => page.layers.body.map(deepGeometry)), paintedTexts(pages)]).toMatchSnapshot();
  });
  it('recovers a paragraph that no fragment of a split row showed', () => {
    expect(paintedTexts(spacedPages(false, 2)).filter((text) => text.length > 0)).toEqual(['x', 'p']);
  });

  // Where the renderer before #2505 already showed the content, the fix
  // changes nothing: repeated header rows, vAlign (§17.4.83), cell margins
  // and pagination are as they were. Each snapshot is that renderer's
  // output (merge base 327b7040b) for an input of the review of the fix.
  const geometry = (pages: ReturnType<typeof pagesOf>) => pages.map((page) => page.layers.body.map((node) => node.kind !== 'table'
    ? [node.kind, node.flowBounds.yPt]
    : [node.clipBounds?.heightPt ?? null, node.flowBounds.heightPt, ...node.rows.map((placed) => [
      (placed as { ownership?: string }).ownership, placed.flowBounds.yPt, placed.flowBounds.heightPt,
      ...placed.cells.map((placedCell) => placedCell.blocks.map((block) => placedCell.flowBounds.yPt + block.offsetPt)),
    ])]));
  const unchanged = {
    'a 76pt header above a line cut only in its spacing': [
      { ...row('hd', false, true), rowHeight: 76, rowHeightRule: 'exact' },
      { ...row('', true), cells: [{ ...cell(''), content: [{ ...paragraph('x'), lineSpacing: { value: 25, rule: 'exact', explicit: true } }] }] },
    ],
    'a centered line of a 105pt cantSplit row': [
      { ...row('', true), rowHeight: 105, rowHeightRule: 'exact', cells: [{ ...cell('x'), vAlign: 'center' }] },
    ],
    'a bottom-aligned line of a 105pt cantSplit row, cut by 5pt': [
      { ...row('', true), rowHeight: 105, rowHeightRule: 'exact', cells: [{ ...cell('x'), vAlign: 'bottom' }] },
    ],
    'an 80pt header above a 110pt run and a 10pt run on one line': [
      { ...row('hd', false, true), rowHeight: 80, rowHeightRule: 'exact' },
      { ...row('', true), cells: [{ ...cell(''), content: [{ ...paragraph(''), runs: [textRun('X', 110), textRun('y')] }] }] },
    ],
    'a 120pt cantSplit row with 10pt and 90pt cell margins': [
      { ...row('', true), rowHeight: 120, rowHeightRule: 'exact', cells: [{ ...cell('x'), marginTop: 10, marginBottom: 90 }] },
    ],
    'an 80pt header above four lines of a cantSplit row': [
      { ...row('hd', false, true), rowHeight: 80, rowHeightRule: 'exact' },
      { ...row('', true), cells: [{ ...cell(''), content: linesOf('b', 4) }] },
    ],
  } as const;
  it.each(Object.keys(unchanged) as (keyof typeof unchanged)[])('leaves %s as it was', (name) => {
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [tableOf(unchanged[name]), paragraph('p')] }, settings);
      expect([geometry(pages), paintedTexts(pages)]).toMatchSnapshot(`${name}, mode ${settings?.compatibilityMode ?? 'none'}`);
    }
  });

  // A blank cell beside visible content is no content that the header rows
  // crowd out: an 80pt header row of two labels repeats above a cantSplit
  // row holding "V" beside an empty rotated cell, or a cell of spaces, with
  // a 21pt top margin (its empty box would start past the band end).
  it.each([
    ['an empty rotated cell', { ...cell(''), marginTop: 21, textDirection: 'tbRl' }],
    ['a cell of spaces', { ...cell('   '), marginTop: 21 }],
  ] as const)('repeats the header row above a row with %s', (_name, blank) => {
    const header = {
      ...row('', false, true), rowHeight: 80, rowHeightRule: 'exact',
      cells: [{ ...cell('Code'), widthPt: 40 }, { ...cell('Qty'), widthPt: 40 }],
    };
    const data = { ...row('', true), cells: [{ ...cell('V'), widthPt: 40 }, { ...blank, widthPt: 40 }] };
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [tableOf([header, data]), paragraph('P')] }, settings);
      expect(paintedTexts(pages)).toEqual(['Code,Qty', 'Code,Qty,V', 'P']);
    }
  });

  // Header rows stay where leaving them out would not help: a floating
  // table admits a 105pt exact row intact below its 15pt header row, and a
  // 25pt exact cantSplit row clips its second cell's text (30pt top margin)
  // with or without the 80pt header row above it.
  it('repeats the header row of a floating table above an over-band exact row', () => {
    const header = { ...row('', false, true), cells: [{ ...cell('Label'), widthPt: 40 }, { ...cell('Value'), widthPt: 40 }] };
    const body = [header, ...sourceRows(8).map((source) => ({ ...source, cells: [{ ...source.cells[0]!, colSpan: 2 }] })),
      { ...row('', false), cells: [{ ...cell('tall'), colSpan: 2 }], rowHeight: 105, rowHeightRule: 'exact' }];
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [floating(body), paragraph('p')] }, settings);
      expect(paintedTexts(pages)[1]!.startsWith('Label,Value')).toBe(true);
    }
  });
  it('repeats the header row above an exact cell whose own clip hides its text either way', () => {
    const header = {
      ...row('', false, true), rowHeight: 80, rowHeightRule: 'exact',
      cells: [{ ...cell('Code'), widthPt: 40 }, { ...cell('Qty'), widthPt: 40 }],
    };
    const data = {
      ...row('', true), rowHeight: 25, rowHeightRule: 'exact',
      cells: [{ ...cell('V'), widthPt: 40 }, { ...cell('hidden'), marginTop: 30, widthPt: 40 }],
    };
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [tableOf([header, data]), paragraph('P')] }, settings);
      expect(paintedTexts(pages)[1]!.startsWith('Code,Qty,V')).toBe(true);
    }
  });

  // A nested table whose own 95pt header row and 6pt top margin leave the
  // nested band no room: its header row is left out the same way.
  it('leaves out the repeated header row of a nested table that crowds out its content', () => {
    const inner = { ...(tableOf([{ ...row('nh', false, true), rowHeight: 95, rowHeightRule: 'exact' }, ...sourceRows(12)]) as object), cellMarginTop: 6 };
    for (const settings of bothModes) {
      const outer = tableOf([{ ...row(''), cells: [{ ...cell(''), content: [inner, paragraph('')] }] }]);
      const pages = narrowPages({ ...noStories, section, body: [outer, paragraph('p')] }, settings);
      const texts = paintedTexts(pages);
      expect(texts).toEqual(pageTexts(pages));
      expect(texts.join(',')).toBe(`nh,${rowsFrom(0, 11)},p`);
    }
  });

  // A nested table continued below a 95pt header row and a 6pt top margin
  // would charge 101pt on the 100pt band, which admission can never place.
  it('leaves out a repeated header row above a nested continuation the band cannot hold with it', () => {
    const header = { ...row('hd', false, true), rowHeight: 95, rowHeightRule: 'exact' };
    const inner = tableOf([{ ...row('x'), rowHeight: 110, rowHeightRule: 'exact' }, row('y')]);
    const outer = { ...(tableOf([header, { ...row(''), cells: [{ ...cell(''), content: [inner, paragraph('')] }] }]) as object), cellMarginTop: 6 };
    for (const settings of bothModes) {
      const pages = narrowPages({ ...noStories, section, body: [outer, paragraph('p')] }, settings);
      expect(pageTexts(pages).join('|')).toMatch(/^hd\|x.*y.*p$/);
    }
  });

  // A three-line footnote referred to from a 110pt exact row nested in a
  // body row: the nested row is clipped at the band its note leaves, as a
  // body row is (#2495), and the note lies whole on the page.
  it('clips a footnoted nested exact row taller than the band above its note', () => {
    const noted = { ...row(''), cells: [footnoted()], rowHeight: 110, rowHeightRule: 'exact' };
    for (const settings of bothModes) {
      const pages = narrowPages({
        ...noStories, section, body: [nested([noted, row('r2')]), paragraph('p')],
        footnotes: [{ id: 'f1', content: [paragraph('n1'), paragraph('n2'), paragraph('n3')] }],
      }, settings);
      expect(pageTexts(pages)).toEqual(['r1', 'r2,p']);
      const notes = pages[0]!.layers.notes;
      expect(notes).toHaveLength(1);
      expect(notes[0]!.flowBounds.yPt + notes[0]!.flowBounds.heightPt).toBeLessThanOrEqual(120 + 1e-6);
      expect(pages[1]!.layers.notes).toHaveLength(0);
    }
  });

  // The header rows of a page are its own occurrence (a PAGE field,
  // §17.16.5.43, reacquired per page): seven lines and "AA I" (90pt) fit
  // the 100pt band, "AA II" wraps to 110pt. Page 2 leaves the header row out
  // rather than leave pages blank until a page number lays it out short
  // enough again (page 5, "AA V").
  it('leaves out a page-dependent header row the page does not hold instead of skipping pages', () => {
    const pageField = {
      type: 'field', fieldType: 'page', instruction: 'PAGE', fallbackText: '1', bold: false, italic: false,
      underline: false, strikethrough: false, fontSize: 20, color: null, fontFamily: 'NotInMetrics', background: null, vertAlign: null,
    };
    const header = {
      ...row('', false, true),
      cells: [{ ...cell(''), content: [...linesOf('h', 7), { ...paragraph(''), runs: [textRun('AA ', 20), pageField] }] }],
    };
    for (const settings of bothModes) {
      const pages = narrowPages({
        ...noStories, section: { ...section, pageNumType: { start: 1, fmt: 'upperRoman' } },
        body: [tableOf([header, row('r0'), row('r1')]), paragraph('p')],
      }, settings);
      expect(pageTexts(pages)).toEqual(['h1,h2,h3,h4,h5,h6,h7,AA I,r0', 'r1,p']);
    }
  });

  // An exact or atLeast row taller than the band, nested in a body row, is
  // clipped in its own fresh band as a body row is (#2495), on a page no
  // story narrows at its start; kept whole, the body row could not be
  // admitted on any page. At a story-narrowed page start before mode 15 the
  // whole-row rule places the body row whole, as before.
  it.each([
    ['a nested exact row taller than every band', () => ({
      body: [nested([row('a'), { ...row('x'), rowHeight: 110, rowHeightRule: 'exact' }, ...sourceRows(5)]), paragraph('p')],
    }), ['a', 'x', `${rowsFrom(0, 4)},p`], ['a', 'x', `${rowsFrom(0, 4)},p`]],
    ['a nested exact header row between the two bands', () => ({
      ...threeLineHeader, body: [nested([exactHeader(), ...sourceRows(15)]), paragraph('p')],
    }), headerThenRows, [`hd,${rowsFrom(0, 14)}`, 'p']],
    ['a nested exact row between the two bands', () => ({
      ...threeLineHeader, body: [nested([{ ...row('x'), rowHeight: 95, rowHeightRule: 'exact' }, ...sourceRows(5)]), paragraph('p')],
    }), ['x', `${rowsFrom(0, 4)},p`], [`x,${rowsFrom(0, 4)}`, 'p']],
  ] as const)('clips %s in its own band', (_name, over, mode15, before15) => {
    expect(pageTexts(narrowPages({ ...noStories, section, ...over() }, { compatibilityMode: 15 }))).toEqual(mode15);
    expect(pageTexts(narrowPages({ ...noStories, section, ...over() }))).toEqual(before15);
  });

  // The header row a fresh page can hold is still repeated there: in a
  // continuous section on a taller page (300pt, a 260pt band) the 200pt
  // exact header row heads each page; a section of 140pt pages that
  // follows such a page leaves it out, as no page of it holds the row.
  it.each([
    ['repeats a header row on the taller pages of its section', { ...section, pageHeight: 300 }, section,
      ['x', `hd,${rowsFrom(0, 5)}`, `hd,${rowsFrom(6, 11)}`, `hd,${rowsFrom(12, 17)}`, `hd,${rowsFrom(18, 23)}`, `hd,${rowsFrom(24, 29)}`, 'p']],
    ['leaves out a header row no page of its section holds', section, { ...section, pageHeight: 300 },
      ['x', 'hd', rowsFrom(0, 9), rowsFrom(10, 19), rowsFrom(20, 29), 'p']],
  ] as const)('%s after a continuous section break', (_name, tableSection, earlierSection, expected) => {
    const header = { ...row('hd', false, true), rowHeight: 200, rowHeightRule: 'exact' };
    for (const settings of bothModes) {
      const pages = narrowPages({
        ...noStories, section: tableSection,
        body: [paragraph('x'), { type: 'sectionBreak', kind: 'continuous', geom: earlierSection, titlePage: false },
          tableOf([header, ...sourceRows(30)]), paragraph('p')],
      }, settings);
      expect(pageTexts(pages)).toEqual(expected);
    }
  });
});
