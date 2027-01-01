import { describe, expect, it } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { textRunGeometryForPage } from './layout/text-index.js';
import type { DocumentLayout, LayoutRect, TableLayout } from './layout/types.js';
import type {
  BodyElement,
  BorderSpec,
  CellElement,
  DocNote,
  DocParagraph,
  DocTable,
  DocTableCell,
  DocTableRow,
  DocxDocumentModel,
  FramePr,
  SectionProps,
  TableBorders,
} from './types.js';

// Block tables of a one-column tbRl section are placed upright (§17.6.20)
// and add no block advance (`word-vertical-section-upright-block-table`);
// their rows run down the physical band from the column top.
// WORD_VERTICAL_UPRIGHT_TABLE_ROW_FIT paginates those rows. A row whose first
// cell starts with a framePr paragraph stays in its table
// (`word-vertical-section-cell-frame-stays-in-cell`). Synthetic linear
// metrics (one 10pt glyph advance per character, 10pt lines) are a test
// measurement service only.

function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText: (text: string) => ({
      width: [...text].length * px(),
      actualBoundingBoxAscent: px() * 0.8,
      actualBoundingBoxDescent: px() * 0.2,
      fontBoundingBoxAscent: px() * 0.8,
      fontBoundingBoxDescent: px() * 0.2,
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

// Page 400×400pt with 40pt margins: body band x∈[40,360], y∈[40,360].
const MARGIN = 40;
const PAGE = 400;

function section(overrides: Partial<SectionProps> = {}): SectionProps {
  return {
    pageWidth: PAGE, pageHeight: PAGE,
    marginTop: MARGIN, marginRight: MARGIN, marginBottom: MARGIN, marginLeft: MARGIN,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    ...overrides,
  } as SectionProps;
}

function paragraph(text: string, extra: Partial<DocParagraph> = {}): DocParagraph & { type: 'paragraph' } {
  return {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: text ? [{
      type: 'text', text, bold: false, italic: false, underline: false,
      strikethrough: false, fontSize: 10, color: null, fontFamily: 'NotInMetrics',
      isLink: false, background: null, vertAlign: null, hyperlink: null,
    }] : [],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics', widowControl: false,
    ...extra,
  } as unknown as DocParagraph & { type: 'paragraph' };
}

function frame(overrides: Partial<FramePr> = {}): FramePr {
  return {
    dropCap: 'none', lines: 1, wrap: 'notBeside', hAnchor: 'page', vAnchor: 'page',
    hRule: 'auto', hSpace: 0, vSpace: 0,
    ...overrides,
  };
}

function framed(text: string, framePr: FramePr): CellElement {
  return paragraph(text, { framePr }) as CellElement;
}

const single = (width = 1): BorderSpec => ({ style: 'single', width, color: '000000' });
const noBorders: TableBorders = {
  top: null, bottom: null, left: null, right: null, insideH: null, insideV: null,
};
// A cell's text sits below its row's top rule (WORD_COLLAPSED_BORDER_ROW_TRACK_FOOTPRINT).
const TOP_RULE_INSET = 1;
const boxBorders: TableBorders = {
  top: single(), bottom: single(), left: single(), right: single(),
  insideH: single(), insideV: single(),
};

function cell(content: CellElement[], extra: Partial<DocTableCell> = {}): DocTableCell {
  return {
    content, colSpan: 1, vMerge: null, borders: { ...noBorders },
    background: null, vAlign: 'top', widthPt: null,
    ...extra,
  };
}

function row(cells: DocTableCell[], extra: Partial<DocTableRow> = {}): DocTableRow {
  return { cells, rowHeight: null, rowHeightRule: 'auto', isHeader: false, ...extra };
}

/** One authored row: cell A holds three paragraphs (block 0 optionally the
 * carrier), cell B one ordinary marker. Labels are unique per row. */
function markerRow(
  label: string,
  carrier: Readonly<{ block: 0 | 1; framePr: FramePr }> | null,
  extra: Partial<DocTableRow> = {},
): DocTableRow {
  const a = [`${label}a1`, `${label}a2`, `${label}a3`].map((text, index) =>
    carrier?.block === index ? framed(text, carrier.framePr) : paragraph(text) as CellElement);
  return row([cell(a), cell([paragraph(`${label}b`) as CellElement])], extra);
}

function table(rows: DocTableRow[], extra: Partial<DocTable> = {}): BodyElement {
  return {
    type: 'table', colWidths: [100, 100], rows, borders: boxBorders,
    cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 5, cellMarginRight: 5,
    jc: 'left', layout: 'fixed',
    ...extra,
  } as unknown as BodyElement;
}

function layout(
  body: BodyElement[],
  options: Readonly<{
    section?: SectionProps; footnotes?: DocNote[]; endnotes?: DocNote[];
    header?: BodyElement[]; footer?: BodyElement[];
    allowFootnoteContinuation?: boolean;
  }> = {},
): DocumentLayout {
  const model = {
    section: options.section ?? section(),
    body,
    headers: {
      default: options.header ? { body: options.header } : null,
      first: null,
      even: null,
    },
    footers: {
      default: options.footer ? { body: options.footer } : null,
      first: null,
      even: null,
    },
    footnotes: options.footnotes ?? [], endnotes: options.endnotes ?? [], fontFamilyClasses: {},
  } as unknown as DocxDocumentModel;
  const before = JSON.stringify(model);
  const result = layoutDocument(
    model,
    createLayoutServices(model, {
      measureContext: measureContext(),
      ...(options.allowFootnoteContinuation ? { allowFootnoteContinuation: true } : {}),
    }),
    { currentDateMs: 0 },
  );
  // Source conservation: layout never rewrites the immutable source model,
  // so every framePr declaration remains retained.
  expect(JSON.stringify(model)).toBe(before);
  return result;
}

type Box = Readonly<{ text: string; x: number; y: number; path: readonly number[] }>;

function runs(result: DocumentLayout, pageIndex = 0): readonly Box[] {
  return textRunGeometryForPage(result, pageIndex).map((run) => ({
    text: run.placement.text,
    x: run.placement.bounds.xPt + run.pointToPage.e,
    y: run.placement.bounds.yPt + run.pointToPage.f,
    path: run.source!.path,
  }));
}

function at(boxes: readonly Box[], text: string): Box {
  const matches = boxes.filter((box) => box.text === text);
  expect(matches, text).toHaveLength(1);
  return matches[0]!;
}

const BAND_BOTTOM = PAGE - MARGIN;
const ROW = 30;

function labelRow(label: string, framePr?: FramePr, heightPt = ROW): DocTableRow {
  return row([cell([framePr ? framed(label, framePr) : paragraph(label) as CellElement])], {
    rowHeight: heightPt, rowHeightRule: 'atLeast',
  });
}

function labelRows(from: number, to: number): DocTableRow[] {
  const rows: DocTableRow[] = [];
  for (let index = from; index < to; index += 1) rows.push(labelRow(`r${index}`));
  return rows;
}

const vertical = (extra: Partial<SectionProps> = {}) =>
  section({ textDirection: 'tbRl', ...extra } as Partial<SectionProps>);

/** Painted origins of every run, in physical page points. */
function painted(result: DocumentLayout, pageIndex: number) {
  return textRunGeometryForPage(result, pageIndex).map((run) => {
    const { a, b, c, d, e, f } = run.pointToPage;
    const { xPt, yPt } = run.placement.bounds;
    return { text: run.placement.text, x: a * xPt + c * yPt + e, y: b * xPt + d * yPt + f };
  });
}

function pageOf(result: DocumentLayout, text: string): number {
  const pages = result.pages.map((_, index) => index)
    .filter((index) => painted(result, index).some((run) => run.text === text));
  expect(pages, text).toHaveLength(1);
  return pages[0]!;
}

function pagesOf(result: DocumentLayout, labels: readonly string[]): number[] {
  return labels.map((label) => pageOf(result, label));
}

/** Every row's text origin lies inside the physical body band, so with
 * 30pt rows (31pt with their top rule) no row ends past its bottom. */
function expectRowsInsideBand(result: DocumentLayout, labels: readonly string[]) {
  for (const label of labels) {
    const run = painted(result, pageOf(result, label)).find((entry) => entry.text === label)!;
    expect(run.y, label).toBeGreaterThanOrEqual(MARGIN);
    expect(run.y + ROW, label).toBeLessThanOrEqual(BAND_BOTTOM);
  }
}

const labels = (from: number, to: number) =>
  Array.from({ length: to - from }, (_, index) => `r${from + index}`);

describe('upright table rows in a one-column vertical section', () => {
  // The 320pt band holds ten 31pt rows.
  it('splits a table first on its page at row boundaries', () => {
    const result = layout([table(labelRows(0, 14), { colWidths: [100] })], { section: vertical() });
    expect(pagesOf(result, labels(0, 14))).toEqual([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1]);
    expectRowsInsideBand(result, labels(0, 14));
    // The continuation starts at the column top of the next page, at the
    // first block position.
    const first = painted(result, 0).find((run) => run.text === 'r0')!;
    expect(painted(result, 1).find((run) => run.text === 'r10')).toEqual({ ...first, text: 'r10' });
  });

  it('starts the next page with a table that does not fit the band after content', () => {
    const result = layout([
      paragraph('before') as BodyElement,
      table(labelRows(0, 14), { colWidths: [100] }),
    ], { section: vertical() });
    expect(pageOf(result, 'before')).toBe(0);
    expect(pagesOf(result, labels(0, 14))).toEqual([1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 2, 2, 2, 2]);
    expectRowsInsideBand(result, labels(0, 14));
  });

  it('keeps a table that fits the band beside the content before it', () => {
    const result = layout([
      paragraph('before') as BodyElement,
      table(labelRows(0, 10), { colWidths: [100] }),
    ], { section: vertical() });
    expect(pagesOf(result, ['before', ...labels(0, 10)])).toEqual(Array(11).fill(0));
  });

  it('gives a row taller than the band a page of its own', () => {
    const result = layout([
      table([labelRow('r0'), labelRow('tall', undefined, 400), labelRow('r2')], { colWidths: [100] }),
    ], { section: vertical() });
    expect(pagesOf(result, ['r0', 'tall', 'r2'])).toEqual([0, 1, 2]);
  });

  it('paginates a table with a framed row between rows (#2394)', () => {
    const result = layout([
      table([labelRow('r0'), labelRow('host', frame({ x: 100, y: 100 })), ...labelRows(2, 16)], {
        colWidths: [100],
      }),
    ], { section: vertical() });
    // `word-vertical-section-cell-frame-stays-in-cell`: the framed row
    // stays in its table, which is first on its page and so splits in place
    // between rows; every row lies inside the band.
    const all = ['r0', 'host', ...labels(2, 16)];
    expect(pagesOf(result, all)).toEqual([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 1, 1]);
    expectRowsInsideBand(result, all);
  });

  it('takes a repeated header taller than the band whole instead of failing', () => {
    const result = layout([
      table([labelRow('hdr', undefined, 400), labelRow('r1'), labelRow('r2')].map((entry, index) => (
        index === 0 ? { ...entry, isHeader: true } : entry
      )), { colWidths: [100] }),
    ], { section: vertical() });
    expect(pagesOf(result, ['hdr', 'r1', 'r2'])).toEqual([0, 0, 0]);
  });

  it('takes the rows whole when a repeated header and the next row overflow the band', () => {
    // Fitting rows would take the header alone and repeat it without
    // progress; the rows are taken whole instead, as before rows were fitted.
    const rows = [
      { ...labelRow('hdr', undefined, 200), isHeader: true },
      ...[1, 2, 3].map((index) => labelRow(`r${index}`, undefined, 150)),
    ];
    const result = layout([table(rows, { colWidths: [100] })], { section: vertical() });
    expect(pagesOf(result, ['hdr', 'r1', 'r2', 'r3'])).toEqual([0, 0, 0, 0]);
  });

  it('starts the next page with a table too tall for the band after a keepNext paragraph', () => {
    const body = (keepNext: boolean): BodyElement[] => [
      paragraph('first') as BodyElement,
      paragraph('keep', { keepNext }) as BodyElement,
      table(labelRows(0, 14), { colWidths: [100] }),
    ];
    // Without the keep the table starts the next page. With it, the measured
    // Word result (`word-vertical-section-upright-block-table`): the keepNext
    // paragraph moves to the next page, and the table, too tall for the band
    // below content, starts the page after that and splits there.
    expect(pagesOf(layout(body(false), { section: vertical() }), ['keep', 'r0'])).toEqual([0, 1]);
    const kept = layout(body(true), { section: vertical() });
    expect(pagesOf(kept, ['first', 'keep', ...labels(0, 14)]))
      .toEqual([0, 1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 3, 3, 3, 3]);
    expectRowsInsideBand(kept, labels(0, 14));
  });

  it('keeps a table with a framed row and repeated headers whole in a two-column section', () => {
    const rows = [
      { ...labelRow('hdr'), isHeader: true },
      labelRow('r1'),
      labelRow('host', frame({ x: 100, y: 100 })),
      labelRow('r3'),
      labelRow('r4'),
    ];
    const result = layout([table(rows, { colWidths: [250] })], {
      section: vertical({ columns: { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] } }),
    });
    expect(pageOf(result, 'r3')).toBe(pageOf(result, 'r4'));
  });

  it('keeps every row of a two-column section table in one fragment', () => {
    const result = layout([table(labelRows(0, 14), { colWidths: [100] })], {
      section: vertical({ columns: { count: 2, spacePt: 20, equalWidth: true, sep: false, cols: [] } }),
    });
    expect(pagesOf(result, labels(0, 14))).toEqual(Array(14).fill(0));
  });
});

describe('keep-with-next before an upright table in a vertical section (#2395)', () => {
  // Fourteen one-line paragraphs leave less than the 200pt table width of the
  // 320pt block extent, while the rows' 90pt height would fit it.
  const body = (keepNext: boolean, framedRow: boolean): BodyElement[] => [
    ...Array.from({ length: 13 }, (_, index) => paragraph(`p${index}`) as BodyElement),
    paragraph('keep', { keepNext }) as BodyElement,
    table([
      labelRow('r0'),
      framedRow ? labelRow('host', frame({ x: 40, y: 200 })) : labelRow('r1'),
      labelRow('r2'),
    ], { colWidths: [200] }),
  ];

  for (const framedRow of [true, false]) {
    const name = framedRow ? 'with a framed row' : 'without a framed row';
    it(`moves a keepNext paragraph to the page of the table ${name}`, () => {
      const control = layout(body(false, framedRow), { section: vertical() });
      expect(pageOf(control, 'keep')).toBe(0);
      expect(pageOf(control, 'r0')).toBe(1);
      const kept = layout(body(true, framedRow), { section: vertical() });
      expect(pageOf(kept, 'p12')).toBe(0);
      expect(pageOf(kept, 'keep')).toBe(1);
      expect(pageOf(kept, 'r0')).toBe(1);
    });
  }
});
