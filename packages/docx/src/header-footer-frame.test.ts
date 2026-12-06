import { describe, expect, it } from 'vitest';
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
  const narrowPages = (over: object, settings?: DocxDocumentModel['settings']) => {
    const model = {
      section: { ...section, headerDistance: 26 }, ...narrowStories(),
      footnotes: [], endnotes: [], fontFamilyClasses: {}, ...(settings ? { settings } : {}), ...over,
    } as unknown as DocxDocumentModel;
    return layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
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

  // A repeated header row taller than the band no page can repeat: it is
  // placed once as the first row (clipped at the band end), and the rows
  // after it are paginated without it. Before #2495 every page asked for a
  // fresh one.
  it.each([
    ['exact', { ...row('hd', false, true), rowHeight: 110, rowHeightRule: 'exact' }],
    ['auto', { ...row('', false, true), cells: [{ ...cell(''), content: [{ ...paragraph(''), runs: [textRun('h', 110)] }] }] }],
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
});
