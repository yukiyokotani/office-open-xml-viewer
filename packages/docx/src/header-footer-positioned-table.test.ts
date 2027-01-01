import { describe, expect, it } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { PaintNode } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, DocxTextRun, SectionProps, TblpPr } from './types';

// WORD_HEADER_FOOTER_POSITIONED_TABLE: a table with an effective w:tblpPr
// (ECMA-376 §17.4.57) directly in a header or footer.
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

// Page 400×300, margins 40 ⇒ text band x 40..360, body y 40..260. The header
// starts at y 10 and the footer ends at y 290. Lines are 10pt.
const section: SectionProps = {
  pageWidth: 400, pageHeight: 300,
  marginTop: 40, marginRight: 40, marginBottom: 40, marginLeft: 40,
  headerDistance: 10, footerDistance: 10, titlePage: false, evenAndOddHeaders: false,
};

const twoColumns: SectionProps = {
  ...section, columns: { count: 2, spacePt: 20, equalWidth: true, cols: [], sep: false },
};

function textRun(text: string, fontSize = 10): BodyElement extends never ? never : DocParagraph['runs'][number] {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  return { type: 'text', ...run } as DocParagraph['runs'][number];
}

function paragraph(text: string): BodyElement {
  const value: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: text ? [textRun(text)] : [],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
  };
  return { type: 'paragraph', ...value } as BodyElement;
}

/** A table of 10pt rows, 100pt wide unless `colWidths` says otherwise. */
function table(rows: number, position: Partial<TblpPr> | null, properties: object = {}): BodyElement {
  const [widthPt] = (properties as { colWidths?: number[] }).colWidths ?? [100];
  const none = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
  return {
    type: 'table', colWidths: [100],
    rows: Array.from({ length: rows }, () => ({
      cells: [{
        content: [paragraph('t')], colSpan: 1, vMerge: null, borders: none,
        background: null, vAlign: 'top', widthPt,
      }],
      rowHeight: null, rowHeightRule: 'auto', isHeader: false,
    })),
    borders: none, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
    tblpPr: position && {
      leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0,
      horzAnchor: 'page', horzSpecified: true, vertAnchor: 'page', tblpX: 40, tblpY: 0, ...position,
    },
    ...properties,
  } as unknown as BodyElement;
}

function pages(
  stories: Readonly<{ header?: BodyElement[]; footer?: BodyElement[]; evenFooter?: BodyElement[]; body?: BodyElement[] }>,
  compatibilityMode: number,
  footnotes: DocxDocumentModel['footnotes'] = [],
  pageSection = section,
) {
  const story = (body?: BodyElement[]) => body ? { body } : null;
  const model: DocxDocumentModel = {
    body: stories.body ?? [paragraph('body')],
    section: pageSection,
    settings: { compatibilityMode },
    headers: { default: story(stories.header), first: null, even: null },
    footers: { default: story(stories.footer), first: null, even: story(stories.evenFooter) },
    footnotes, endnotes: [], fontFamilyClasses: {},
  };
  const services = createLayoutServices(model, { measureContext: makeCtx(), allowFootnoteContinuation: true });
  return layoutDocument(model, services, { currentDateMs: 0 }).pages.map((page) => page.layers);
}

/** [text, x, y] of every line. */
const lines = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => node.kind !== 'paragraph' ? []
  : node.lines.flatMap((line) => {
      const text = line.placements.filter((placement) => placement.kind === 'text');
      return text.length === 0 ? [] : [[
        text.map((placement) => placement.text).join('').trim(),
        Math.round(text[0]!.bounds.xPt), Math.round(line.bounds.yPt),
      ] as const];
    }));
const boxes = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => node.kind === 'table'
  ? [[Math.round(node.flowBounds.xPt), Math.round(node.flowBounds.yPt)]] : []);

describe('positioned tables directly in a header or footer (§17.4.57)', () => {
  it.each([15, 14])('stand on the page and add nothing to the story in mode %d', (mode) => {
    const [page] = pages({
      header: [paragraph('h1'), table(3, { tblpX: 200, tblpY: 120 }), paragraph('h2')],
      footer: [paragraph('f1'), table(3, { vertAnchor: 'margin', tblpX: 200, tblpY: 10 }), paragraph('f2')],
    }, mode);
    expect(boxes(page!.header)).toEqual([[200, 120]]);
    expect(lines(page!.header)).toEqual([['h1', 40, 10], ['h2', 40, 20]]);
    expect(boxes(page!.footer)).toEqual([[200, 50]]);
    expect(lines(page!.footer)).toEqual([['f1', 40, 270], ['f2', 40, 280]]);
    expect(lines(page!.body)).toEqual([['body', 40, 40]]);
  });

  it('keep the story text clear, the text before them included, only from mode 15 on', () => {
    const header = () => [paragraph('h1'), table(3, { tblpY: 10 }), paragraph('h2')];
    expect(lines(pages({ header: header() }, 15)[0]!.header)).toEqual([['h1', 140, 10], ['h2', 140, 20]]);
    expect(lines(pages({ header: header() }, 14)[0]!.header)).toEqual([['h1', 40, 10], ['h2', 40, 20]]);
  });

  it('count from the end of the content before them for vertAnchor="text"', () => {
    const [page] = pages({
      header: [paragraph('h1'), table(1, { vertAnchor: 'text', tblpX: 200, tblpY: 5 }), paragraph('h2')],
    }, 15);
    expect(boxes(page!.header)).toEqual([[200, 25]]);
    expect(lines(page!.header)).toEqual([['h1', 40, 10], ['h2', 40, 20]]);
  });

  it('move up to the bottom edge of the page, and earlier text goes beside them in mode 15', () => {
    // f1 at 270 and the empty line at 280: ten rows from 281 would end at 381.
    const footer = () => [paragraph('f1'), table(10, { vertAnchor: 'text', tblpY: 1 }), paragraph('')];
    const [wrapped] = pages({ footer: footer() }, 15);
    expect(boxes(wrapped!.footer)).toEqual([[40, 200]]);
    expect(lines(wrapped!.footer)).toEqual([['f1', 140, 270]]);
    const [covered] = pages({ footer: footer() }, 14);
    expect(boxes(covered!.footer)).toEqual([[40, 200]]);
    expect(lines(covered!.footer)).toEqual([['f1', 40, 270]]);
  });

  it.each([15, 14])('keep the body text of every page clear in mode %d', (mode) => {
    const body = Array.from({ length: 24 }, (_, index) => paragraph(`b${index}`));
    const result = pages({ header: [table(4, { tblpY: 20, bottomFromText: 5 }), paragraph('')], body }, mode);
    expect(result).toHaveLength(2);
    // The table ends at 60 and its distance at 65: the lines at 40, 50 and 60.
    expect(lines(result[0]!.body).slice(0, 4).map(([, x]) => x)).toEqual([140, 140, 140, 40]);
    expect(lines(result[1]!.body).map(([, x]) => x)).toEqual([140, 140]);
  });

  it('align in their anchor frame by jc, and add tblInd only before mode 15', () => {
    const at = (properties: object, mode: number) => boxes(pages({
      header: [table(4, { tblpX: 200, tblpY: 40 }, properties), paragraph('')],
    }, mode)[0]!.header);
    for (const mode of [15, 14]) {
      expect(at({ jc: 'center' }, mode)).toEqual([[(section.pageWidth - 100) / 2, 40]]);
      expect(at({ jc: 'right', tblInd: 20 }, mode)).toEqual([[section.pageWidth - 100, 40]]);
    }
    expect(at({ tblInd: 20 }, 15)).toEqual([[200, 40]]);
    expect(at({ tblInd: 20 }, 14)).toEqual([[220, 40]]);
  });

  /** Per page, the [x, y, rows] of each table fragment of the body. */
  const fragments = (result: ReturnType<typeof pages>) => result.map((page) => page.body.flatMap((node) =>
    node.kind === 'table' ? [[...boxes([node])[0]!, node.rows.length]] : []));
  /** A table 300pt wide: in the body it has no room beside a story table. */
  const wide = (rows: number, height?: number, position: Partial<TblpPr> | null = null) => {
    const value = table(rows, position, { colWidths: [300] });
    if (height) {
      for (const row of (value as unknown as { rows: object[] }).rows) {
        Object.assign(row, { rowHeight: height, rowHeightRule: 'exact' });
      }
    }
    return value;
  };

  it.each([15, 14])('let a body table stand beside them, else below them (mode %d)', (mode) => {
    const header = () => [table(8, { tblpY: 20 }), paragraph('')];
    expect(fragments(pages({ header: header(), body: [paragraph('b'), table(3, null)] }, mode)))
      .toEqual([[[140, 50, 3]]]);
    expect(fragments(pages({ header: header(), body: [paragraph('b'), wide(3)] }, mode)))
      .toEqual([[[40, 100, 3]]]);
  });

  it('keep the rows that end above a table reaching past the body', () => {
    const footer = [table(9, { tblpY: 200 }), paragraph('')];
    expect(fragments(pages({ footer, body: [paragraph('b'), wide(30)] }, 15)))
      .toEqual([[[40, 50, 15]], [[40, 40, 15]]]);
  });

  it('go on below a table inside the body after the rows above it only before mode 15', () => {
    const stories = () => ({ header: [table(5, { tblpY: 100 }), paragraph('')], body: [paragraph('b'), wide(16)] });
    expect(fragments(pages(stories(), 15))).toEqual([[[40, 150, 11]], [[40, 40, 5]]]);
    expect(fragments(pages(stories(), 14))).toEqual([[[40, 50, 5], [40, 150, 11]]]);
  });

  it.each([14, 15])('fill the room between a header and a footer table in mode %i', (mode) => {
    // 40pt of header table, 120pt of room, 60pt of footer table.
    const stories = {
      header: [wide(4, 10, { tblpY: 40 }), paragraph('')], footer: [wide(6, 10, { tblpY: 200 }), paragraph('')],
    };
    expect(fragments(pages({ ...stories, body: [wide(30)] }, mode)))
      .toEqual([[[40, 80, 12]], [[40, 80, 12]], [[40, 80, 6]]]);
    // A row of 20 lines is divided in the same room.
    const long = wide(1);
    (long as unknown as { rows: { cells: { content: BodyElement[] }[] }[] }).rows[0]!.cells[0]!.content =
      Array.from({ length: 20 }, () => paragraph('t'));
    expect(fragments(pages({ ...stories, body: [paragraph('b'), long] }, mode)))
      .toEqual([[[40, 80, 1]], [[40, 80, 1]]]);
  });

  it('use the rooms above and below a footer table that ends inside the body before mode 15', () => {
    const stories = {
      header: [wide(6, 10, { tblpY: 40 }), paragraph('')], footer: [wide(7, 10, { tblpY: 170 }), paragraph('')],
    };
    expect(fragments(pages({ ...stories, body: [wide(24)] }, 14)))
      .toEqual([[[40, 100, 7], [40, 240, 2]], [[40, 100, 7], [40, 240, 2]], [[40, 100, 6]]]);
  });

  it.each([14, 15])('lay an undivided row over them that no room holds in mode %i', (mode) => {
    const stories = {
      header: [wide(5, 10, { tblpY: 40, rightFromText: 30 }), paragraph('')],
      footer: [wide(9, 10, { tblpY: 205, rightFromText: 30 }), paragraph('')],
    };
    expect(fragments(pages({ ...stories, body: [wide(1, 200)] }, mode)).flat()).toEqual([[40, 40, 1]]);
  });

  it('take the last room of the page in mode 15', () => {
    const stories = {
      header: [wide(3, 10, { tblpY: 70 }), paragraph('')], footer: [wide(10, 10, { tblpY: 160 }), paragraph('')],
    };
    expect(fragments(pages({ ...stories, body: [wide(12)] }, 15))).toEqual([[[40, 100, 6]], [[40, 100, 6]]]);
    // 5pt below the footer table hold no row.
    const inside = {
      header: [wide(6, 10, { tblpY: 40 }), paragraph('')], footer: [wide(1, 85, { tblpY: 170 }), paragraph('')],
    };
    expect(fragments(pages({ ...inside, body: [wide(12)] }, 15))).toEqual([[[40, 100, 7]], [[40, 100, 5]]]);
  });

  it('take one body row a page where no page has room', () => {
    const header = [wide(28, 10, { tblpY: 10, rightFromText: 30 }), paragraph('')];
    expect(fragments(pages({ header, body: [paragraph('b'), wide(2)] }, 14)))
      .toEqual([[], [[40, 40, 1]], [[40, 40, 1]]]);
    // 60pt stay free below the table: too little for a row of exactly 80pt.
    const inside = [wide(15, 10, { tblpY: 50, rightFromText: 30 }), paragraph('')];
    expect(fragments(pages({ footer: inside, body: [paragraph('b'), wide(2, 80)] }, 15)))
      .toEqual([[], [[40, 200, 1]], [[40, 200, 1]]]);
    const past = [wide(22, 10, { tblpY: 50, rightFromText: 30 }), paragraph('')];
    expect(fragments(pages({ footer: past, body: [paragraph('b'), wide(2, 80)] }, 15)))
      .toEqual([[], [[40, 40, 1]], [[40, 40, 1]]]);
    // A row taller than the page would lose its text below the table.
    const short = [wide(2, 10, { tblpY: 200, rightFromText: 30 }), paragraph('')];
    expect(fragments(pages({ footer: short, body: [wide(2, 250)] }, 14))[0]).toEqual([[40, 40, 1]]);
    // Its overflow has opened the next page already: no second one is added.
    const tall = pages({ footer: short, body: [wide(1, 250), paragraph('z')] }, 15);
    expect(tall.map((page) => [fragments([page])[0]!.length, lines(page.body).length])).toEqual([[1, 0], [0, 1]]);
  });

  const noted = (text: string) => {
    const value = paragraph(text) as unknown as DocParagraph;
    const reference = { ...textRun('1'), noteRef: { kind: 'footnote', id: '1' } } as DocParagraph['runs'][number];
    return { type: 'paragraph', ...value, runs: [...value.runs, reference] } as BodyElement;
  };

  it('keep footnotes beside them only from mode 15 on', () => {
    const at = (mode: number) => pages({ footer: [table(9, { tblpY: 200 }), paragraph('')], body: [noted('b')] }, mode, [
      { id: '1', content: [paragraph('note')] },
    ])[0]!.notes.flatMap((note) => note.kind === 'note' ? lines(note.story.blocks).map(([, x]) => x) : []);
    expect(at(15)).toEqual([140]);
    expect(at(14)).toEqual([40]);
  });

  it('keep footnotes over a table that leaves them no room', () => {
    const footer = [wide(3, 10, { tblpY: 245, rightFromText: 10 }), paragraph('')];
    const [page] = pages({ footer, body: [noted('b')] }, 15, [{ id: '1', content: [paragraph('note note')] }]);
    expect(page!.notes.flatMap((note) => note.kind === 'note' ? lines(note.story.blocks) : [])).toHaveLength(1);
  });

  it('keep footnotes over a table where the page cannot hold them beside it', () => {
    const footer = () => [table(1, { tblpY: 250 }), paragraph('')];
    const last = (words: number) => pages({ footer: footer(), body: [noted('b')] }, 15,
      [{ id: '1', content: [paragraph('note '.repeat(words).trim())] }])
      .flatMap((page) => page.notes.flatMap((note) => note.kind === 'note' ? lines(note.story.blocks) : []));
    expect(new Set(last(20).map(([, x]) => x))).toEqual(new Set([140]));
    // 84 words take 21 lines beside the table, which with the referring line
    // and the separator do not fit the page, and 14 over it.
    expect(new Set(last(84).map(([, x]) => x))).toEqual(new Set([40]));
  });

  it('take a tall row with a footnote that finds no room below them', () => {
    const tall = table(1, null, { colWidths: [140] });
    const [row] = (tall as unknown as { rows: { cells: { content: BodyElement[] }[] }[] }).rows;
    Object.assign(row!, { rowHeight: 250, rowHeightRule: 'atLeast', cantSplit: true });
    row!.cells[0]!.content = [noted('b')];
    const footer = [table(15, { tblpX: 125, tblpY: 255 }, { colWidths: [150] }), paragraph('')];
    const result = pages({ footer, body: [tall] }, 15, [{ id: '1', content: [paragraph('note')] }], twoColumns);
    expect(result.flatMap((page) => page.notes.filter((note) => note.kind === 'note'))).toHaveLength(1);
  });

  it('lift footnotes above a footer table as wide as the text only in mode 15', () => {
    const last = (mode: number) => pages({ footer: [wide(8, 10, { tblpY: 220, rightFromText: 30 }), paragraph('')], body: [noted('b')] },
      mode, [{ id: '1', content: [paragraph('note')] }])
      .flatMap((page) => page.notes.flatMap((note) => note.kind === 'note' ? lines(note.story.blocks) : []));
    expect(last(15).map(([, , y]) => y)).toEqual([210]);
    expect(last(14).map(([, , y]) => y)).toEqual([250]);
  });

  const oneNote = [{ id: '1', content: [paragraph('note')] }];

  it('leave the footnote over a footer table with too little room above it', () => {
    // 15pt of body above the table hold the text or the note, not both.
    const footer = [wide(24, 10, { tblpY: 55, rightFromText: 30 }), paragraph('')];
    const result = pages({ footer, body: [noted('b')] }, 15, oneNote);
    expect(result.map((page) => page.notes.length)).toEqual([1]);
  });

  it('continue a long footnote above the footer table on the next page', () => {
    const footer = [wide(15, 10, { tblpY: 150, rightFromText: 30 }), paragraph('')];
    const result = pages({ footer, body: [noted('b'), paragraph('z')] }, 15,
      [{ id: '1', content: Array.from({ length: 12 }, () => paragraph('note')) }]);
    const ys = result.map((page) => page.notes.flatMap((note) => note.kind === 'note' ? lines(note.story.blocks) : []).map(([, , y]) => y));
    expect(ys.flat()).toHaveLength(12);
    expect(Math.max(...ys.flat())).toBe(140);
    expect(ys).toHaveLength(2);
  });

  it('keep a body table off the rest of a long footnote on the next page', () => {
    // The note continues over the room below the footer table.
    const footer = [wide(15, 10, { tblpY: 55, rightFromText: 30 }), paragraph('')];
    const result = pages({ footer, body: [noted('b'), wide(2, 25), paragraph('z')] }, 15,
      [{ id: '1', content: Array.from({ length: 30 }, () => paragraph('note')) }]);
    expect(fragments(result).flat().reduce((sum, [, , rows]) => sum + rows!, 0)).toBe(2);
  });

  it.each([14, 15])('do not stop a row whose footnote fills the page in mode %i', (mode) => {
    // Beside the page's 220pt: a line, a row of 25pt and a note of 186pt.
    const row = table(1, null, { colWidths: [60] });
    Object.assign((row as unknown as { rows: { cells: { content: BodyElement[] }[] }[] }).rows[0]!,
      { rowHeight: 25, rowHeightRule: 'exact', cantSplit: true });
    (row as unknown as { rows: { cells: { content: BodyElement[] }[] }[] }).rows[0]!.cells[0]!.content = [noted('b')];
    const header = [table(5, { tblpY: 10 }, { colWidths: [60] }), paragraph('')];
    const result = pages({ header, body: [paragraph('p'), row] }, mode,
      [{ id: '1', content: Array.from({ length: 18 }, () => paragraph('note')) }]);
    expect(fragments(result).flat()).toHaveLength(1);
  });

  it('do not shorten a page without footnotes', () => {
    // A row of 130pt has no room above the table of an odd page.
    const result = pages({
      footer: [wide(14, 10, { tblpY: 164, rightFromText: 30 }), paragraph('')], evenFooter: [paragraph('')],
      body: [wide(4, 130), noted('b')],
    }, 15, oneNote, { ...section, evenAndOddHeaders: true });
    expect(fragments(result).slice(0, 4).map((page) => page.length)).toEqual([1, 1, 1, 1]);
  });

  it('lift footnotes only where the footer tables together leave no room', () => {
    const top = (...footer: BodyElement[]) => pages({ footer: [...footer, paragraph('')], body: [noted('b')] }, 15, oneNote)
      .flatMap((page) => page.notes.flatMap((note) => note.kind === 'note' ? lines(note.story.blocks) : []))[0]!.slice(1);
    expect(top(table(8, { tblpX: 50, tblpY: 200 }, { colWidths: [30] }))).toEqual([80, 250]);
    const half = (tblpX: number) => table(8, { tblpX, tblpY: 200 }, { colWidths: [150] });
    expect(top(half(45), half(205))).toEqual([40, 190]);
  });

  it('do not stop a body that has a layout without them', () => {
    // Beside the header table the flow table meets the positioned table, and
    // the page anchors of the two columns have no fixed point there.
    const header = [table(12, { tblpY: 40 }, { colWidths: [30] }), paragraph('')];
    const positioned = table(3, { tblpX: 160, tblpY: 120 });
    const result = pages({ header, body: [table(14, null), positioned, paragraph('b')] }, 15, [], twoColumns);
    expect(result.flatMap((page) => lines(page.body)).map(([text]) => text)).toEqual(['b']);
  });

  it('keep the text of a page clear that is laid out again for its notes', () => {
    // Mode 15 lays out a page of several columns again with the notes it found.
    const [page] = pages({ header: [table(4, { tblpY: 20 }), paragraph('')], body: [noted('b')] }, 15,
      [{ id: '1', content: [paragraph('note')] }], twoColumns);
    expect(lines(page!.body)[0]!.slice(1)).toEqual([140, 40]);
  });

  it('let the rows above a table stay and the rest move beside it before mode 15', () => {
    const stories = () => ({ footer: [table(20, { tblpY: 70 }), paragraph('')], body: [paragraph('b'), table(5, null)] });
    expect(fragments(pages(stories(), 14))).toEqual([[[40, 50, 2], [140, 70, 3]]]);
    expect(fragments(pages(stories(), 15))).toEqual([[[140, 50, 5]]]);
  });

  it('do not lay a flow table over a positioned table of the body', () => {
    const footer = [wide(9, 10, { tblpY: 200 }), paragraph('')];
    const body = [wide(3, 10, { tblpY: 60 }), paragraph('b'), wide(30)];
    for (const mode of [15, 14]) {
      expect(fragments(pages({ footer, body }, mode))[0]).toEqual([[40, 60, 3], [40, 90, 11]]);
    }
  });

  it('settle a flow table beside them above a positioned table that follows it', () => {
    const header = [table(19, { tblpY: 40, rightFromText: 10 }, { colWidths: [30] }), paragraph('')];
    const body = [table(10, null), wide(3, 10, { tblpX: 60, tblpY: 45 }), paragraph('b')];
    for (const mode of [15, 14]) {
      expect(() => pages({ header, body }, mode, [], twoColumns)).not.toThrow();
    }
  });

  it('keep a body table that must not overlap off them', () => {
    const own = table(2, { tblpX: 60, tblpY: 60 }, { overlap: 'never' });
    const [page] = pages({ header: [table(4, { tblpY: 50 }), paragraph('')], body: [own, paragraph('b')] }, 15);
    expect(boxes(page!.body)).toEqual([[140, 60]]);
    // On the header table alone it counts from mode 15 on.
    const stories = () => ({
      header: [table(4, { tblpY: 50 }, { overlap: 'never' }), paragraph('')],
      body: [table(2, { tblpX: 60, tblpY: 60 }), paragraph('b')],
    });
    expect(boxes(pages(stories(), 15)[0]!.body)).toEqual([[140, 60]]);
    expect(boxes(pages(stories(), 14)[0]!.body)).toEqual([[60, 60]]);
  });

  it('leave the band of a footer to its text, laid out without them', () => {
    // At the top of the page: no line of the footer meets it.
    const footer = [table(3, { tblpY: 0, leftFromText: 40 }, { colWidths: [300] }), paragraph('foot')];
    expect(lines(pages({ footer }, 15)[0]!.footer)).toEqual([['foot', 40, 280]]);
  });

  it('keep the text of a cell clear of a page-positioned table in it', () => {
    const outer = table(1, { tblpX: 200, tblpY: 60 });
    const inner = table(1, { tblpX: 200, tblpY: 60 });
    (outer as unknown as { rows: { cells: { content: BodyElement[] }[] }[] }).rows[0]!.cells[0]!.content = [inner, paragraph('z')];
    const [node] = pages({ header: [outer, paragraph('')] }, 15)[0]!.header;
    const row = (node as unknown as { rows: { flowBounds: { heightPt: number } }[] }).rows[0]!;
    expect(row.flowBounds.heightPt).toBe(20);
  });

  it('keep off each other in one header where one must not overlap', () => {
    const header = [table(2, { tblpY: 40 }), table(2, { tblpX: 60, tblpY: 40 }, { overlap: 'never' }), paragraph('')];
    expect(boxes(pages({ header }, 15)[0]!.header)).toEqual([[40, 40], [140, 40]]);
  });
});
