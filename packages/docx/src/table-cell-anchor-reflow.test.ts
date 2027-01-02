import { describe, expect, it, vi } from 'vitest';
import * as paragraphMeasurement from './paragraph-measure.js';
import type { AnchorAcquisitionInput, AnchorEdgesInput } from './layout/anchor-input.js';
import * as tableAcquisition from './layout/table-acquisition.js';
import type { ParagraphLayout } from './layout/types.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type {
  BodyElement,
  DocParagraph,
  DocTable,
  DocTableCell,
  DocTableRow,
  DocxDocumentModel,
  DocxTextRun,
  FieldRun,
  SectionProps,
} from './types.js';

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText(text: string) {
      const size = px();
      return {
        width: [...text].length * size,
        fontBoundingBoxAscent: size * 0.8,
        fontBoundingBoxDescent: size * 0.2,
        actualBoundingBoxAscent: size * 0.8,
        actualBoundingBoxDescent: size * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign,
    direction: 'ltr' as CanvasDirection,
  } as unknown as CanvasRenderingContext2D;
}

function textRun(text: string): DocParagraph['runs'][number] {
  const run: DocxTextRun = {
    text,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontSize: 20,
    color: null,
    fontFamily: 'NotInMetrics',
    isLink: false,
    background: null,
    vertAlign: null,
    hyperlink: null,
  };
  return { type: 'text', ...run } as DocParagraph['runs'][number];
}

function pageFieldRun(): DocParagraph['runs'][number] {
  const run: FieldRun = {
    fieldType: 'page',
    instruction: 'PAGE',
    fallbackText: '?',
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontSize: 20,
    color: null,
    fontFamily: 'NotInMetrics',
    background: null,
    vertAlign: null,
  };
  return { type: 'field', ...run } as DocParagraph['runs'][number];
}

function vmlRectRun(horizontalOffsetPt: number): DocParagraph['runs'][number] {
  return {
    type: 'shape', inline: false,
    widthPt: 45, heightPt: 14,
    anchorXPt: horizontalOffsetPt, anchorYPt: 0,
    anchorXFromMargin: true, anchorYFromPara: true,
    anchorXRelativeFrom: 'column', anchorYRelativeFrom: 'paragraph',
    presetGeometry: 'rect', adjValues: [], subpaths: [],
    fill: null, stroke: '000000', strokeWidth: 0.75,
    rotation: 0, flipH: false, flipV: false,
    textBlocks: [], textBoxContent: [],
  } as unknown as DocParagraph['runs'][number];
}

const missingEdges = (): AnchorEdgesInput => ({
  topPt: null, topStatus: 'missing',
  rightPt: null, rightStatus: 'missing',
  bottomPt: null, bottomStatus: 'missing',
  leftPt: null, leftStatus: 'missing',
});

function anchoredImageRuns(options: Readonly<{
  occurrenceId?: string;
  verticalRelativeFrom?: 'line' | 'paragraph' | 'page' | 'margin';
  horizontalRelativeFrom?: 'column' | 'margin';
  horizontalOffsetPt?: number;
  verticalOffsetPt?: number;
  simplePosition?: Readonly<{ xPt: number; yPt: number }>;
  widthPt?: number;
  heightPt?: number;
  allowOverlap?: boolean;
  layoutInCell?: boolean;
  wrapKind?: 'none' | 'square' | 'tight' | 'through' | 'topAndBottom';
  wrapTopPt?: number;
}> = {}): DocParagraph['runs'] {
  const occurrenceId = options.occurrenceId ?? 'cell-later';
  const verticalRelativeFrom = options.verticalRelativeFrom ?? 'line';
  const horizontalRelativeFrom = options.horizontalRelativeFrom ?? 'column';
  const horizontalOffsetPt = options.horizontalOffsetPt ?? 80;
  const verticalOffsetPt = options.verticalOffsetPt ?? 0;
  const widthPt = options.widthPt ?? 80;
  const heightPt = options.heightPt ?? 40;
  const allowOverlap = options.allowOverlap ?? true;
  const layoutInCell = options.layoutInCell ?? true;
  const wrapKind = options.wrapKind ?? 'square';
  const acquisition: AnchorAcquisitionInput = {
    occurrenceId,
    simplePosition: {
      enabled: options.simplePosition !== undefined, status: 'valid',
      xPt: options.simplePosition?.xPt ?? 0, xStatus: 'valid',
      yPt: options.simplePosition?.yPt ?? 0, yStatus: 'valid',
    },
    horizontal: {
      relativeFrom: horizontalRelativeFrom, relativeFromStatus: 'valid',
      choice: { kind: 'offset', valuePt: horizontalOffsetPt },
    },
    vertical: {
      relativeFrom: verticalRelativeFrom, relativeFromStatus: 'valid',
      choice: { kind: 'offset', valuePt: verticalOffsetPt },
    },
    extent: {
      widthPt, heightPt,
      widthStatus: 'valid', heightStatus: 'valid',
    },
    parentEffectExtent: missingEdges(),
    anchorDistances: options.wrapTopPt === undefined ? missingEdges() : {
      ...missingEdges(), topPt: options.wrapTopPt, topStatus: 'valid',
    },
    relativeSize: { horizontal: null, vertical: null },
    wrap: {
      kind: wrapKind,
      authoredKinds: [{
        none: 'wrapNone', square: 'wrapSquare', tight: 'wrapTight',
        through: 'wrapThrough', topAndBottom: 'wrapTopAndBottom',
      }[wrapKind]],
      side: wrapKind === 'topAndBottom' ? null : 'bothSides',
      distances: missingEdges(),
      effectExtent: null,
      polygon: wrapKind === 'tight' || wrapKind === 'through' ? {
        edited: false, coordinateSpace: { width: 21600, height: 21600 },
        points: ([[0, 0], [21600, 0], [21600, 21600], [0, 21600], [0, 0]] as const).map(([x, y]) => ({
          x, y, rawX: String(x), rawY: String(y),
        })),
        invalidPointCount: 0,
      } : null,
    },
    behavior: {
      behindDoc: false, behindDocStatus: 'valid',
      relativeHeight: 1, relativeHeightStatus: 'valid',
      locked: false, lockedStatus: 'valid',
      allowOverlap, allowOverlapStatus: 'valid',
      layoutInCell, layoutInCellStatus: 'valid',
    },
    group: null,
  };
  return [
    {
      type: 'anchorHost',
      fontSize: 20,
      __anchorOccurrenceId: occurrenceId,
    } as unknown as DocParagraph['runs'][number],
    {
      type: 'image',
      imagePath: 'word/media/cell-anchor.png',
      mimeType: 'image/png',
      widthPt,
      heightPt,
      anchor: true,
      anchorXPt: horizontalOffsetPt,
      anchorXRelativeFrom: horizontalRelativeFrom,
      anchorYPt: verticalOffsetPt,
      anchorYRelativeFrom: verticalRelativeFrom,
      anchorYFromPara: true,
      wrapMode: wrapKind,
      wrapSide: 'bothSides',
      layoutInCell,
      __anchorAcquisition: acquisition,
    } as unknown as DocParagraph['runs'][number],
  ];
}

function noBorders() {
  return {
    top: null, right: null, bottom: null, left: null,
    insideH: null, insideV: null,
  };
}

function paragraph(runs: DocParagraph['runs']): DocParagraph & { type: 'paragraph' } {
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
    numbering: null, tabStops: [], runs,
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
  } as unknown as DocParagraph & { type: 'paragraph' };
}

function model(paragraphs: DocParagraph[] = [
  paragraph([
    textRun('A'.repeat(9)),
    ...anchoredImageRuns(),
    textRun('B'.repeat(8)),
  ]),
], cellWidthPt = 160, rowHeightPt?: number, rowHeightRule: 'exact' | 'atLeast' = 'exact'): DocxDocumentModel {
  const cell = {
    content: paragraphs,
    colSpan: 1,
    vMerge: null,
    borders: noBorders(),
    background: null,
    vAlign: 'top',
    widthPt: cellWidthPt,
  } as unknown as DocTableCell;
  const row = {
    cells: [cell],
    rowHeight: rowHeightPt ?? null,
    rowHeightRule: rowHeightPt === undefined ? 'auto' : rowHeightRule,
    isHeader: false,
  } as unknown as DocTableRow;
  const table = {
    type: 'table',
    colWidths: [cellWidthPt],
    rows: [row],
    borders: noBorders(),
    cellMarginTop: 0,
    cellMarginRight: 0,
    cellMarginBottom: 0,
    cellMarginLeft: 0,
    jc: 'left',
    layout: 'fixed',
  } as unknown as DocTable;
  const section: SectionProps = {
    pageWidth: 200, pageHeight: 200,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 0, footerDistance: 0,
    titlePage: false, evenAndOddHeaders: false,
    sectionStart: 'nextPage', columns: null,
  };
  return {
    section,
    body: [table as unknown as BodyElement],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    footnotes: [],
    endnotes: [],
    fontFamilyClasses: {},
    settings: { compatibilityMode: 15 },
  } as unknown as DocxDocumentModel;
}

function cellParagraphs(document = model()): ParagraphLayout[] {
  const layout = layoutDocument(
    document,
    createLayoutServices(document, { measureContext: makeCtx() }),
    { currentDateMs: 0 },
  );
  const table = layout.pages[0]!.layers.body.find((node) => node.kind === 'table');
  if (!table || table.kind !== 'table') throw new Error('Expected retained table');
  return table.rows[0]?.cells[0]?.blocks.flatMap((block) =>
    block.layout.kind === 'paragraph' ? [block.layout] : []) ?? [];
}

function bodyParagraphs(paragraphs: DocParagraph[], compatibilityMode?: number): ParagraphLayout[] {
  const document = model();
  if (compatibilityMode !== undefined) document.settings = { compatibilityMode };
  document.body = paragraphs as unknown as BodyElement[];
  const layout = layoutDocument(
    document,
    createLayoutServices(document, { measureContext: makeCtx() }),
    { currentDateMs: 0 },
  );
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) =>
    node.kind === 'paragraph' ? [node] : []));
}

describe('retained table acquisition with cell anchors', () => {
  function layoutAnchoredRows(layoutInCell: boolean, parityAligned = false) {
    const document = model();
    const table = document.body[0] as BodyElement & DocTable;
    const [row] = table.rows;
    const [cell] = row!.cells;
    table.rows = Array.from({ length: 8 }, (_, index) => {
      const cellTopOverlay = layoutInCell && (index === 0 || index === 2);
      const [host, image] = anchoredImageRuns({
        occurrenceId: `row-anchor-${index}`,
        horizontalRelativeFrom: layoutInCell ? 'column' : 'margin',
        verticalRelativeFrom: cellTopOverlay ? 'margin' : layoutInCell ? 'paragraph' : 'page',
        layoutInCell, wrapKind: layoutInCell && index === 6 ? 'square' : 'none',
        horizontalOffsetPt: 0, widthPt: 40, heightPt: 25,
      });
      const { __anchorAcquisition: anchor } = image as unknown as { __anchorAcquisition: AnchorAcquisitionInput };
      const textbox = index === 3;
      const shape = {
        ...image,
        __anchorAcquisition: {
          ...anchor,
          ...(parityAligned ? {
            horizontal: { ...anchor.horizontal, choice: { kind: 'align', value: 'inside' } },
          } : {}),
          ...(cellTopOverlay ? {
            vertical: { ...anchor.vertical, choice: { kind: 'align', value: 'center' } },
          } : {}),
        },
        type: 'shape', inline: false, presetGeometry: textbox ? 'rect' : 'straightConnector1',
        adjValues: [], subpaths: [], fill: null, stroke: '000000', strokeWidth: 0.75,
        tailEnd: textbox ? null : { type: 'triangle', w: 'med', len: 'med' },
        rotation: 0, flipH: false, flipV: false, textBlocks: [],
        textBoxContent: textbox ? [paragraph([textRun('Box')])] : [],
      } as unknown as DocParagraph['runs'][number];
      return {
        ...row!,
        cells: [{
          ...cell!,
          // The row's lines straddle a page boundary in the fixture.
          content: [paragraph([host!, shape, textRun('A'.repeat(16 * 3))])],
        }],
      };
    });
    // In mode 15 the attribute is not read (word-mode15-layout-in-cell-always).
    if (!layoutInCell) document.settings = { ...document.settings, compatibilityMode: 14 };
    return layoutDocument(
      document, createLayoutServices(document, { measureContext: makeCtx() }), { currentDateMs: 0 },
    ).pages;
  }

  it.each([true, false])('reuses the table only with two host-owned axes (layoutInCell=%s)', (layoutInCell) => {
    const acquire = vi.spyOn(tableAcquisition, 'acquireRetainedTable');
    try {
      const pages = layoutAnchoredRows(layoutInCell);
      expect(pages.length).toBeGreaterThan(2);
      const anchors = pages.flatMap((page) => page.layers.paintOrder.filter((entry) => entry.kind === 'drawing'));
      expect(anchors).toHaveLength(8);
      for (const { node: drawing } of anchors) {
        const ownership = layoutInCell ? 'host' : 'page';
        expect(drawing.anchorLayer).toMatchObject({
          horizontalOwnership: ownership, verticalOwnership: ownership,
        });
      }
      if (layoutInCell) expect(acquire).toHaveBeenCalledTimes(1);
      else expect(acquire.mock.calls.length).toBeGreaterThan(1);
    } finally {
      acquire.mockRestore();
    }
  });

  it('re-acquires host-owned drawings whose alignment reads page parity', () => {
    const acquire = vi.spyOn(tableAcquisition, 'acquireRetainedTable');
    try {
      const pages = layoutAnchoredRows(true, true);
      expect(pages.length).toBeGreaterThan(2);
      expect(acquire.mock.calls.length).toBeGreaterThan(1);
    } finally {
      acquire.mockRestore();
    }
  });

  it('preserves all page layers with host-owned arrows and an anchored text box', () => {
    const reused = layoutAnchoredRows(true);
    const acquire = vi.spyOn(tableAcquisition, 'acquireRetainedTable');
    const reusable = vi.spyOn(tableAcquisition, 'retainedTableAcquisitionIsReusableAcrossPages')
      .mockReturnValue(false);
    try {
      const reacquired = layoutAnchoredRows(true);
      expect(acquire.mock.calls.length).toBeGreaterThan(1);
      const drawings = reused.flatMap((page) => page.layers.paintOrder.filter((entry) => entry.kind === 'drawing'));
      expect(drawings.some((entry) => entry.textBoxes.length === 1)).toBe(true);
      const overlay = (rowIndex: number) => drawings.find((entry) => entry.node.source.path[1] === rowIndex);
      expect(overlay(0)?.node.anchorLayer?.cellTopVertical).toBe(true);
      expect(overlay(2)?.node.anchorLayer).toBeDefined();
      expect(overlay(2)?.node.anchorLayer?.cellTopVertical).toBeUndefined();
      expect(reused.map((page) => page.layers)).toEqual(reacquired.map((page) => page.layers));
    } finally {
      reusable.mockRestore();
      acquire.mockRestore();
    }
  });
});

describe('table-cell parser-owned anchor reflow', () => {
  it('translates a public VML text-relative rectangle with its owning cell', () => {
    const retainedParagraph = cellParagraphs(model([
      paragraph([textRun('Postcode'), vmlRectRun(10)]),
    ]))[0]!;
    const drawing = retainedParagraph.drawings.find((candidate) =>
      candidate.anchorLayer?.acquisitionOccurrenceId?.startsWith('public-shape:'));

    expect(drawing).toBeDefined();
    expect(drawing!.flowBounds.xPt).toBe(10);
    // A VML `mso-position-horizontal-relative:text` rectangle maps to the
    // containing column. Inside a table that column is the cell-local text
    // frame, so the final page projection must translate it with the host.
    expect(drawing!.anchorLayer?.horizontalOwnership).toBe('host');
  });

  it('keeps a layoutInCell column anchor in the owning cell coordinate space', () => {
    const retainedParagraph = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-column-owned',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: -3,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
        }),
      ]),
    ]))[0]!;
    const drawing = retainedParagraph.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-column-owned'));

    expect(drawing).toBeDefined();
    // ECMA-376 Part 1 §20.4.2.3: with layoutInCell=true, positioning is
    // relative to the existing cell. The page paint plan must therefore retain
    // the cell placement instead of undoing it as a page-owned coordinate.
    expect(drawing!.flowBounds.xPt).toBe(-3);
    expect(drawing!.anchorLayer?.horizontalOwnership).toBe('host');
  });

  it('resolves a layoutInCell margin anchor from the owning cell', () => {
    const retainedParagraph = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-margin-owned',
          horizontalRelativeFrom: 'margin',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 2,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
        }),
      ]),
    ]))[0]!;
    const drawing = retainedParagraph.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-margin-owned'));

    expect(drawing).toBeDefined();
    expect(drawing!.flowBounds.xPt).toBe(2);
    expect(drawing!.anchorLayer?.horizontalOwnership).toBe('host');
  });

  it.each(['page', 'margin'] as const)(
    'resolves a layoutInCell %s vertical offset from the owning cell',
    (verticalRelativeFrom) => {
      const retainedParagraph = cellParagraphs(model([
        paragraph([
          ...anchoredImageRuns({
            occurrenceId: `cell-${verticalRelativeFrom}-vertical-owned`,
            verticalRelativeFrom,
            horizontalOffsetPt: 0,
            verticalOffsetPt: 6,
            widthPt: 80,
            heightPt: 40,
            wrapKind: 'none',
          }),
        ]),
      ]))[0]!;
      const drawing = retainedParagraph.drawings.find((candidate) =>
        candidate.anchorLayer?.occurrenceId.endsWith(
          `cell-${verticalRelativeFrom}-vertical-owned`,
        ));

      expect(drawing).toBeDefined();
      expect(drawing!.flowBounds.yPt).toBe(6);
      expect(drawing!.anchorLayer?.verticalOwnership).toBe('host');
    },
  );

  it('resolves layoutInCell simplePos coordinates from the owning cell', () => {
    const retainedParagraph = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-simple-position-owned',
          simplePosition: { xPt: 3, yPt: 7 },
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
        }),
      ]),
    ]))[0]!;
    const drawing = retainedParagraph.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-simple-position-owned'));

    expect(drawing).toBeDefined();
    expect(drawing!.flowBounds).toMatchObject({ xPt: 3, yPt: 7 });
    expect(drawing!.anchorLayer).toMatchObject({
      horizontalOwnership: 'host',
      verticalOwnership: 'host',
    });
  });

  it('retains both cell-owned axes through the final page paint translation', () => {
    const document = model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-final-paint-owned',
          verticalRelativeFrom: 'page',
          horizontalOffsetPt: 2,
          verticalOffsetPt: 5,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
        }),
      ]),
    ]);
    const result = layoutDocument(
      document,
      createLayoutServices(document, { measureContext: makeCtx() }),
      { currentDateMs: 0 },
    );
    const table = result.pages[0]!.layers.body.find((node) => node.kind === 'table');
    if (!table || table.kind !== 'table') throw new Error('Expected retained table');
    const cell = table.rows[0]!.cells[0]!;
    const block = cell.blocks[0]!;
    const drawingEntry = result.pages[0]!.layers.paintOrder.find((entry) =>
      entry.kind === 'drawing'
      && entry.node.anchorLayer?.occurrenceId.includes('cell-final-paint-owned'));

    expect(drawingEntry?.kind).toBe('drawing');
    if (!drawingEntry || drawingEntry.kind !== 'drawing') {
      throw new Error('Expected retained page drawing entry');
    }
    expect(drawingEntry.node.anchorLayer).toMatchObject({
      horizontalOwnership: 'host',
      verticalOwnership: 'host',
    });
    expect(drawingEntry.layoutTranslationPt).toEqual({
      xPt: cell.contentBounds.xPt,
      yPt: cell.flowBounds.yPt + block.offsetPt,
    });
    expect({
      xPt: drawingEntry.node.flowBounds.xPt + drawingEntry.layoutTranslationPt.xPt,
      yPt: drawingEntry.node.flowBounds.yPt + drawingEntry.layoutTranslationPt.yPt,
    }).toEqual({
      xPt: cell.contentBounds.xPt + 2,
      yPt: cell.flowBounds.yPt + block.offsetPt + 5,
    });
  });

  it('measures and retains the same occurrence-keyed exclusion fixed point', () => {
    const paragraph = cellParagraphs()[0]!;
    const lineTexts = paragraph.lines.map((line) => line.placements
      .filter((placement) => placement.kind === 'text')
      .map((placement) => placement.text)
      .join(''));
    const exclusion = paragraph.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-later'));

    expect(lineTexts).toEqual(['AAAAAAAA', 'A', 'BBBBBBBB']);
    expect(exclusion).toBeDefined();
    expect(exclusion!.bounds).toMatchObject({
      xPt: 80,
      yPt: paragraph.flowBounds.yPt + 20,
      widthPt: 80,
      heightPt: 40,
    });
  });

  it('carries a retained host exclusion into the following cell paragraph', () => {
    const [anchored, following] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-following',
          verticalRelativeFrom: 'paragraph',
          heightPt: 60,
        }),
        textRun('A'),
      ]),
      paragraph([textRun('B'.repeat(8))]),
    ]));
    const followingLines = following!.lines.map((line) => line.placements
      .filter((placement) => placement.kind === 'text')
      .map((placement) => placement.text)
      .join(''));

    expect(anchored!.exclusions).toHaveLength(1);
    expect(following!.flowBounds.yPt).toBe(20);
    expect(followingLines).toEqual(['BBBBBBBB']);
    expect(following!.exclusions.map((candidate) =>
      candidate.anchorOccurrenceId)).toEqual([
      anchored!.exclusions[0]!.anchorOccurrenceId,
    ]);
  });

  it('preserves inherited anchor authority during page-dependent cell reacquisition', () => {
    const [anchored, following] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-page-dependent-prior',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 60,
          wrapKind: 'none',
        }),
        textRun('A'),
      ]),
      paragraph([
        pageFieldRun(),
        ...anchoredImageRuns({
          occurrenceId: 'cell-page-dependent-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
          allowOverlap: false,
        }),
        textRun('B'.repeat(8)),
      ]),
    ]));
    const blocker = anchored!.drawings.find((drawing) =>
      drawing.anchorLayer?.occurrenceId.endsWith('cell-page-dependent-prior'));
    const moving = following!.drawings.find((drawing) =>
      drawing.anchorLayer?.occurrenceId.endsWith('cell-page-dependent-moving'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.flowBounds.xPt).toBe(
      blocker!.flowBounds.xPt + blocker!.flowBounds.widthPt,
    );
    expect(following!.anchorCollisions?.map((entry) => entry.occurrenceId))
      .toEqual(expect.arrayContaining([
        anchored!.anchorCollisions![0]!.occurrenceId,
        expect.stringContaining('cell-page-dependent-moving'),
      ]));
  });

  it('repositions a later parser-owned anchor when allowOverlap is false', () => {
    const [first, second] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 60,
        }),
        textRun('A'),
      ]),
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: false,
        }),
        textRun('B'),
      ]),
    ]));
    const firstExclusion = first!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-blocker'));
    const secondExclusion = second!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-moving'));

    expect(firstExclusion).toBeDefined();
    expect(secondExclusion).toBeDefined();
    expect(secondExclusion!.bounds.xPt).toBe(
      firstExclusion!.bounds.xPt + firstExclusion!.bounds.widthPt,
    );
    expect(secondExclusion!.bounds.yPt).toBe(second!.flowBounds.yPt);
  });

  it('keeps an allowOverlap picture at its resolved position over a prior-paragraph picture (issue #1623)', () => {
    const [first, second] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-observed-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 60,
        }),
        textRun('A'),
      ]),
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-observed-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: true,
        }),
        textRun('B'),
      ]),
    ]));
    const firstExclusion = first!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-observed-blocker'));
    const secondExclusion = second!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-observed-moving'));

    expect(firstExclusion).toBeDefined();
    expect(secondExclusion).toBeDefined();
    // ECMA-376 §20.4.2.3 allowOverlap=true: no displacement; Word keeps such
    // pictures from different paragraphs at their resolved positions.
    expect(secondExclusion!.bounds.xPt).toBe(firstExclusion!.bounds.xPt);
  });

  it('applies allowOverlap=false between anchors hosted by the same paragraph', () => {
    const [layout] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-same-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
        }),
        ...anchoredImageRuns({
          occurrenceId: 'cell-same-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: false,
        }),
        textRun('A'),
      ]),
    ]));
    const blocker = layout!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-same-blocker'));
    const moving = layout!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-same-moving'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.bounds.xPt).toBe(blocker!.bounds.xPt + blocker!.bounds.widthPt);
  });

  it('allows anchors hosted by the same paragraph to overlap when permitted', () => {
    const [layout] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-same-permitted-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
        }),
        ...anchoredImageRuns({
          occurrenceId: 'cell-same-permitted-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: true,
        }),
        textRun('A'),
      ]),
    ]));
    const blocker = layout!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-same-permitted-blocker'));
    const moving = layout!.exclusions.find((candidate) =>
      candidate.anchorOccurrenceId?.endsWith('cell-same-permitted-moving'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.bounds).toEqual(blocker!.bounds);
  });

  it('uses a wrapNone DrawingML object as an allowOverlap=false blocker', () => {
    const [layout] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-wrap-none-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
        }),
        ...anchoredImageRuns({
          occurrenceId: 'cell-wrapped-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: false,
        }),
        textRun('A'),
      ]),
    ]));
    const blocker = layout!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-wrap-none-blocker'));
    const moving = layout!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-wrapped-moving'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.flowBounds.xPt).toBe(
      blocker!.flowBounds.xPt + blocker!.flowBounds.widthPt,
    );
  });

  it('repositions a wrapNone allowOverlap=false object around a wrapped blocker', () => {
    const [layout] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-wrapped-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
        }),
        ...anchoredImageRuns({
          occurrenceId: 'cell-wrap-none-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
          allowOverlap: false,
        }),
        textRun('A'),
      ]),
    ]));
    const blocker = layout!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-wrapped-blocker'));
    const moving = layout!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-wrap-none-moving'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.flowBounds.xPt).toBe(
      blocker!.flowBounds.xPt + blocker!.flowBounds.widthPt,
    );
  });

  it('carries a wrapNone collision blocker into the following cell paragraph', () => {
    const [first, second] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-prior-wrap-none',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 60,
          wrapKind: 'none',
        }),
        textRun('A'),
      ]),
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-later-wrapped',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: false,
        }),
        textRun('B'),
      ]),
    ]));
    const blocker = first!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-prior-wrap-none'));
    const moving = second!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-later-wrapped'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.flowBounds.xPt).toBe(
      blocker!.flowBounds.xPt + blocker!.flowBounds.widthPt,
    );
  });

  it('keeps layoutInCell collision displacement inside the owning cell', () => {
    const [layout] = cellParagraphs(model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-narrow-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
        }),
        ...anchoredImageRuns({
          occurrenceId: 'cell-narrow-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: false,
        }),
        textRun('A'),
      ]),
    ], 100));
    const blocker = layout!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-narrow-blocker'));
    const moving = layout!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-narrow-moving'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.flowBounds.xPt).toBe(0);
    expect(moving!.flowBounds.yPt).toBe(
      blocker!.flowBounds.yPt + blocker!.flowBounds.heightPt,
    );
    expect(moving!.flowBounds.xPt + moving!.flowBounds.widthPt).toBeLessThanOrEqual(100);
  });

  it('grows an automatic row to contain a displaced layoutInCell wrapNone object', () => {
    const document = model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-containment-blocker',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          wrapKind: 'none',
        }),
        ...anchoredImageRuns({
          occurrenceId: 'cell-containment-moving',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: false,
          wrapKind: 'none',
        }),
        textRun('A'),
      ]),
    ], 100);
    const result = layoutDocument(
      document,
      createLayoutServices(document, { measureContext: makeCtx() }),
      { currentDateMs: 0 },
    );
    const table = result.pages[0]!.layers.body.find((node) => node.kind === 'table');
    if (!table || table.kind !== 'table') throw new Error('Expected retained table');
    const row = table.rows[0]!;
    const cell = row.cells[0]!;
    const paragraphBlock = cell.blocks[0]!;
    if (paragraphBlock.layout.kind !== 'paragraph') {
      throw new Error('Expected retained cell paragraph');
    }
    const paragraphLayout = paragraphBlock.layout;
    const moving = paragraphLayout.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('cell-containment-moving'));
    expect(moving).toBeDefined();
    const placedMovingBottomPt = cell.flowBounds.yPt
      + paragraphBlock.offsetPt
      + moving!.flowBounds.yPt
      - paragraphLayout.flowBounds.yPt
      + moving!.flowBounds.heightPt;

    expect(cell.flowBounds.yPt + cell.flowBounds.heightPt).toBeGreaterThanOrEqual(
      placedMovingBottomPt,
    );
    expect(row.flowBounds.yPt + row.flowBounds.heightPt).toBeGreaterThanOrEqual(
      placedMovingBottomPt,
    );
  });

  it('does not grow an automatic row for an overlapping layoutInCell wrapNone object', () => {
    const baseline = model([
      paragraph([textRun('A')]),
    ], 100);
    const withOverlay = model([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'cell-overlay',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          verticalOffsetPt: 10,
          widthPt: 80,
          heightPt: 80,
          allowOverlap: true,
          wrapKind: 'none',
        }),
        textRun('A'),
      ]),
    ], 100);
    const rowHeight = (document: DocxDocumentModel): number => {
      const result = layoutDocument(
        document,
        createLayoutServices(document, { measureContext: makeCtx() }),
        { currentDateMs: 0 },
      );
      const table = result.pages[0]!.layers.body.find((node) => node.kind === 'table');
      if (!table || table.kind !== 'table') throw new Error('Expected retained table');
      return table.rows[0]!.heightPt;
    };

    expect(rowHeight(withOverlay)).toBe(rowHeight(baseline));
  });

  it('cuts a row by its text where the picture of its cell leaves the remaining page band', () => {
    const document = model([
      paragraph(anchoredImageRuns({
        occurrenceId: 'page-edge-cell-image',
        verticalRelativeFrom: 'paragraph',
        verticalOffsetPt: 10,
        widthPt: 20,
        heightPt: 70,
        allowOverlap: true,
        wrapKind: 'none',
      })),
      paragraph([]), paragraph([]), paragraph([]), paragraph([]),
    ]);
    const table = document.body[0] as DocTable;
    table.rows[0]!.rowHeight = 49;
    table.rows[0]!.rowHeightRule = 'atLeast';
    const leading = paragraph([textRun('leading')]);
    leading.spaceAfter = 80;
    document.body = [leading, table] as unknown as BodyElement[];

    const result = layoutDocument(
      document,
      createLayoutServices(document, { measureContext: makeCtx() }),
      { currentDateMs: 0 },
    );
    const tables = result.pages.map((page) => page.layers.body.find((node) => node.kind === 'table'));
    expect(tables).toMatchObject([{ rows: [{ fragmentIndex: 0 }] }, { rows: [{ fragmentIndex: 1 }] }]);
  });
});

describe('body parser-owned anchor collision carry', () => {
  it('retains wrapNone collision authority without creating a text exclusion', () => {
    const baseline = bodyParagraphs([
      paragraph([textRun('following text')]),
    ])[0]!;
    const [, following] = bodyParagraphs([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'body-wrap-none-text-neutral',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 60,
          wrapKind: 'none',
        }),
        textRun('A'),
      ]),
      paragraph([textRun('following text')]),
    ]);
    const relativeLines = (layout: ParagraphLayout) => layout.lines.map((line) => ({
      xPt: line.bounds.xPt,
      yPt: line.bounds.yPt - layout.flowBounds.yPt,
      widthPt: line.bounds.widthPt,
      advancePt: line.advancePt,
      text: line.placements.flatMap((placement) =>
        placement.kind === 'text' ? [placement.text] : []).join(''),
    }));

    expect(following?.anchorCollisions).toEqual([
      expect.objectContaining({
        occurrenceId: expect.stringContaining('body-wrap-none-text-neutral'),
      }),
    ]);
    expect(following?.exclusions).toEqual([]);
    expect(relativeLines(following!)).toEqual(relativeLines(baseline));
  });

  it('carries a wrapNone blocker into the following body paragraph', () => {
    const [first, second] = bodyParagraphs([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'body-prior-wrap-none',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 60,
          wrapKind: 'none',
        }),
        textRun('A'),
      ]),
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'body-later-wrapped',
          verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0,
          widthPt: 80,
          heightPt: 40,
          allowOverlap: false,
        }),
        textRun('B'),
      ]),
    ]);
    const blocker = first!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('body-prior-wrap-none'));
    const moving = second!.drawings.find((candidate) =>
      candidate.anchorLayer?.occurrenceId.endsWith('body-later-wrapped'));

    expect(blocker).toBeDefined();
    expect(moving).toBeDefined();
    expect(moving!.flowBounds.xPt).toBe(
      blocker!.flowBounds.xPt + blocker!.flowBounds.widthPt,
    );
  });
});

// Issue #1805 / WORD_LINE_ANCHOR_HOST_LINE_WRAPS: retain the pre-wrap reference
// while applying the object's exclusion to its host, including padding-only
// overlap. Office evidence and its scope live in layout/anchor-compatibility.ts.
describe('line-relative anchor reference acquisition', () => {
  it.each([
    { name: 'unpadded overlap', verticalOffsetPt: 5, wrapTopPt: 0 },
    { name: 'padding-only overlap', verticalOffsetPt: 25, wrapTopPt: 12 },
  ])('converges with $name', ({ verticalOffsetPt, wrapTopPt }) => {
    const runs = (paddingPt: number) => [
      textRun('AAA'),
      ...anchoredImageRuns({
        occurrenceId: 'body-line-tab', verticalRelativeFrom: 'line',
        horizontalOffsetPt: 0, verticalOffsetPt, widthPt: 160, heightPt: 40,
        wrapKind: 'topAndBottom', wrapTopPt: paddingPt,
      }),
      textRun('BBB'),
    ];
    if (wrapTopPt > 0) {
      const baseline = bodyParagraphs([paragraph(runs(0))], 15)[0] as ParagraphLayout;
      const line = baseline.lines[0] as ParagraphLayout['lines'][number];
      const drawing = baseline.drawings[0] as ParagraphLayout['drawings'][number];
      expect(drawing.flowBounds.yPt).toBeGreaterThan(line.bounds.yPt + line.bounds.heightPt);
      expect(drawing.flowBounds.yPt - wrapTopPt).toBeLessThan(line.bounds.yPt + line.bounds.heightPt);
    }
    const result = bodyParagraphs([paragraph(runs(wrapTopPt))], 15)[0]!;
    const reference = bodyParagraphs([paragraph([textRun('AAABBB')])], 15)[0]!.lines[0]!;
    const drawing = result.drawings[0]!;
    expect(drawing.flowBounds.yPt).toBe(reference.bounds.yPt + verticalOffsetPt);
    expect(result.lines[0]!.bounds.yPt).toBeGreaterThanOrEqual(
      drawing.flowBounds.yPt + drawing.flowBounds.heightPt,
    );
    expect(result.lines[0]!.placements).toEqual(expect.arrayContaining([
      expect.objectContaining({ kind: 'drawing', drawingId: drawing.id }),
      expect.objectContaining({ kind: 'anchor-host' }),
    ]));
  });
});

describe('line-relative wrap frames across containers and objects', () => {
  it.each(['square', 'tight', 'through'] as const)('retains the reference for full-width %s wrap', (wrapKind) => {
    const result = bodyParagraphs([paragraph([
      textRun('AAA'),
      ...anchoredImageRuns({
        occurrenceId: 'full-width-line', horizontalOffsetPt: 0,
        verticalOffsetPt: 5, widthPt: 160, wrapKind,
      }),
      textRun('BBB'),
    ])], 15)[0]!;
    expect(result.drawings[0]!.flowBounds.yPt).toBe(25);
    expect(result.lines[0]!.bounds.yPt).toBeGreaterThanOrEqual(65);
  });

  it('keeps an external paragraph exclusion in the reference measurement', () => {
    const result = bodyParagraphs([
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'external', verticalRelativeFrom: 'paragraph',
          horizontalOffsetPt: 0, verticalOffsetPt: 30, widthPt: 160,
          heightPt: 40, wrapKind: 'topAndBottom',
        }), textRun('A'),
      ]),
      paragraph([
        ...anchoredImageRuns({
          occurrenceId: 'line-with-external', horizontalOffsetPt: 0,
          verticalOffsetPt: 5, widthPt: 160, wrapKind: 'topAndBottom',
        }), textRun('B'),
      ]),
    ], 15)[1]!;
    // The previous paragraph's object occupies 50..90. The second paragraph
    // starts at 40, so its counterfactual line must first move to 90.
    expect(result.drawings[0]!.flowBounds.yPt).toBe(95);
    expect(result.lines[0]!.bounds.yPt).toBeGreaterThanOrEqual(135);
  });

  it.each([12, 14, 15])('sets a paragraph of an anchor alone, indented past the only gap, as Word does in mode %s', (mode) => {
    const host = paragraph(anchoredImageRuns({
      occurrenceId: 'past-gap', verticalRelativeFrom: 'paragraph', horizontalOffsetPt: 30, widthPt: 500,
    }));
    (host as { indentLeft: number }).indentLeft = 40;
    const [line] = bodyParagraphs([host], mode)[0]!.lines;
    // The picture is 40pt high: beside it before mode 15, else below it.
    expect(line!.bounds.yPt < 40).toBe(mode !== 15);
  });

  // WORD_SQUARE_WRAP_GAP (3) is a rule of the other stories.
  it('does not break a word in the only gap beside a square drawing of a mode 14 header', () => {
    const document = model();
    document.settings = { compatibilityMode: 14 };
    const runs = () => [...anchoredImageRuns({
      occurrenceId: 'sole-gap', verticalRelativeFrom: 'paragraph', horizontalOffsetPt: 30, widthPt: 500,
    }), textRun('ABCDEFGH')];
    document.body = [paragraph(runs())];
    document.headers.default = { body: [paragraph(runs())] };
    const { header, body } = layoutDocument(document,
      createLayoutServices(document, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages[0]!.layers;
    const lineCount = (nodes: typeof body) => nodes.flatMap((node) => node.kind === 'paragraph' ? node.lines : []).length;
    expect(lineCount(body)).toBeGreaterThan(1);
    expect(lineCount(header)).toBe(1);
  });

  it('uses the same retained line frame in a header story', () => {
    const document = model();
    document.settings = { compatibilityMode: 15 };
    document.body = [paragraph([textRun('Body')])];
    document.headers.default = { body: [paragraph([
      textRun('AAA'),
      ...anchoredImageRuns({
        occurrenceId: 'header-line', horizontalOffsetPt: 0,
        verticalOffsetPt: 5, widthPt: 160, wrapKind: 'topAndBottom',
      }), textRun('BBB'),
    ])] };
    const layout = layoutDocument(document,
      createLayoutServices(document, { measureContext: makeCtx() }), { currentDateMs: 0 });
    const result = layout.pages[0]!.layers.header.find((node) => node.kind === 'paragraph')!;
    expect(result.kind).toBe('paragraph');
    if (result.kind !== 'paragraph') throw new Error('Expected header paragraph');
    expect(result.drawings[0]!.flowBounds.yPt).toBe(5);
    expect(result.lines[0]!.bounds.yPt).toBeGreaterThanOrEqual(45);
  });

  it('retains a later host reference in a table cell', () => {
    const document = model([paragraph([
      textRun('A'.repeat(9)),
      ...anchoredImageRuns({
        occurrenceId: 'later-cell-line', horizontalOffsetPt: 0,
        verticalOffsetPt: 5, widthPt: 160, wrapKind: 'topAndBottom',
      }),
      textRun('BBB'),
    ])]);
    document.settings = { compatibilityMode: 15 };
    const baseline = cellParagraphs(model([paragraph([textRun('A'.repeat(9) + 'BBB')])]))[0]!;
    const result = cellParagraphs(document)[0]!;
    const drawing = result.drawings[0]!;
    expect(drawing.flowBounds.yPt).toBe(baseline.lines[1]!.bounds.yPt + 5);
    const host = result.lines.find((line) => line.placements.some((placement) => placement.kind === 'anchor-host'))!;
    expect(host.bounds.yPt).toBeGreaterThanOrEqual(drawing.flowBounds.yPt + 40);
  });

  it('shares reference work for many exclusions below every queried line band', () => {
    const measure = vi.spyOn(paragraphMeasurement, 'measureParagraph');
    try {
      const result = bodyParagraphs([paragraph([
        textRun('A'),
        ...Array.from({ length: 500 }, (_, index) => anchoredImageRuns({
          occurrenceId: `noninterfering-${index}`, horizontalOffsetPt: 80,
          verticalOffsetPt: 60, widthPt: 1, heightPt: 1, wrapKind: 'square',
        })).flat(),
      ])], 15)[0]!;
      expect(result.drawings).toHaveLength(500);
      expect(result.lines).toHaveLength(1);
      expect(result.lines[0]!.bounds.yPt).toBe(20);
      expect(result.drawings.every((drawing) => drawing.flowBounds.yPt === 80)).toBe(true);
      // A resource contract: unrelated objects must not multiply whole-paragraph
      // measurement by occurrence count. The spy still executes production code.
      expect(measure.mock.calls.length).toBeLessThanOrEqual(3);
    } finally {
      measure.mockRestore();
    }
  });

  it('includes later-line probes when deciding which references can be shared', () => {
    const result = bodyParagraphs([paragraph([
      textRun('A'.repeat(9)),
      ...anchoredImageRuns({
        occurrenceId: 'later-interfering', horizontalOffsetPt: 0,
        verticalOffsetPt: 5, widthPt: 160, heightPt: 20, wrapKind: 'topAndBottom',
      }),
      ...anchoredImageRuns({
        occurrenceId: 'later-noninterfering', horizontalOffsetPt: 80,
        verticalOffsetPt: 60, widthPt: 1, heightPt: 1, wrapKind: 'square',
      }),
    ])], 15)[0]!;
    const first = result.drawings.find((drawing) => drawing.anchorLayer?.occurrenceId.endsWith('later-interfering'))!;
    const second = result.drawings.find((drawing) => drawing.anchorLayer?.occurrenceId.endsWith('later-noninterfering'))!;
    // The first exclusion is below the initial line but intersects the second.
    // Its own counterfactual host is at 40; the other object's host includes
    // that exclusion and moves to 65. Its counterfactual must retain that shift.
    expect(first.flowBounds.yPt).toBe(45);
    expect(second.flowBounds.yPt).toBe(125);
    expect(result.lines[1]!.bounds.yPt).toBe(65);
  });

  it('fails closed before counterfactual work exceeds the structural work budget', () => {
    const measure = vi.spyOn(paragraphMeasurement, 'measureParagraph');
    try {
      expect(() => bodyParagraphs([paragraph([
        textRun('A'),
        ...Array.from({ length: 200 }, (_, index) => anchoredImageRuns({
          occurrenceId: `interfering-${index}`, horizontalOffsetPt: index / 200,
          verticalOffsetPt: 5, widthPt: 160, heightPt: 20, wrapKind: 'topAndBottom',
        })).flat(),
      ])], 15)).toThrow('Paragraph anchor reference work budget exceeded');
      expect(measure.mock.calls.length).toBeLessThan(64);
    } finally {
      measure.mockRestore();
    }
  });

  it('acquires each reference with the other line-relative object present', () => {
    const result = bodyParagraphs([paragraph([
      textRun('AAA'),
      ...anchoredImageRuns({
        occurrenceId: 'line-first', horizontalOffsetPt: 0, verticalOffsetPt: 5,
        widthPt: 160, heightPt: 20, wrapKind: 'topAndBottom',
      }),
      ...anchoredImageRuns({
        occurrenceId: 'line-second', horizontalOffsetPt: 0, verticalOffsetPt: 10,
        widthPt: 160, heightPt: 20, wrapKind: 'topAndBottom',
      }),
      textRun('BBB'),
    ])], 15)[0]!;
    const first = result.drawings.find((drawing) => drawing.anchorLayer?.occurrenceId.endsWith('line-first'))!;
    const second = result.drawings.find((drawing) => drawing.anchorLayer?.occurrenceId.endsWith('line-second'))!;
    // Initial frames are 25..45 and 30..50; removing just the first
    // exclusion gives reference Y=50, removing just the second gives Y=45.
    expect(first.flowBounds.yPt).toBe(55);
    expect(second.flowBounds.yPt).toBe(55);
    // The retained objects now clear the original host line, so B leaves it above them.
    expect(result.lines[0]!.bounds.yPt).toBe(20);
  });
});

describe('layoutInCell vertical alignment against the page or margin', () => {
  for (const relativeFrom of ['margin', 'page'] as const) {
    for (const align of ['bottom', 'center', 'top'] as const) {
      it(`places a ${relativeFrom} ${align}-aligned square object at the cell top`, () => {
        const runs = anchoredImageRuns({
          occurrenceId: `cell-${relativeFrom}-${align}`,
          verticalRelativeFrom: relativeFrom,
          widthPt: 40,
          heightPt: 48,
          wrapKind: 'square',
        });
        const image = runs[1] as unknown as { __anchorAcquisition: AnchorAcquisitionInput };
        image.__anchorAcquisition = {
          ...image.__anchorAcquisition,
          vertical: {
            ...image.__anchorAcquisition.vertical,
            choice: { kind: 'align', value: align },
          },
        };
        const paragraphs = cellParagraphs(model([
          paragraph([textRun('A'.repeat(4))]),
          paragraph([...runs, textRun('B'.repeat(4))]),
        ]));
        const drawing = paragraphs.flatMap((p) => p.drawings).find((candidate) =>
          candidate.anchorLayer?.occurrenceId.endsWith(`cell-${relativeFrom}-${align}`));
        expect(drawing).toBeDefined();
        // `word-layout-in-cell-reference-box`: in an automatic row the cell
        // box is as tall as the object, so every alignment lands on its top.
        // Drawing frames are in the owning cell's coordinate space.
        const top = drawing!.flowBounds.yPt;
        expect(top).toBeCloseTo(0, 3);
      });
    }
  }
});

describe('layoutInCell alignment in an at-least row', () => {
  const cases = [['bottom', 124], ['center', 62], ['top', 0]] as const;
  for (const relativeFrom of ['margin', 'page'] as const) {
    for (const [align, expectedTopPt] of cases) {
      it(`aligns a 20pt ${relativeFrom} ${align} object in a 144pt cell at ${expectedTopPt}pt`, () => {
        const occurrenceId = `exact-${relativeFrom}-${align}`;
        const runs = anchoredImageRuns({
          occurrenceId, verticalRelativeFrom: relativeFrom, widthPt: 20, heightPt: 20, wrapKind: 'none',
        });
        const image = runs[1] as unknown as { __anchorAcquisition: AnchorAcquisitionInput };
        image.__anchorAcquisition = {
          ...image.__anchorAcquisition,
          vertical: { ...image.__anchorAcquisition.vertical, choice: { kind: 'align', value: align } },
        };
        const paragraphs = cellParagraphs(model([paragraph([...runs, textRun('B')])], 160, 144, 'atLeast'));
        const drawing = paragraphs.flatMap((p) => p.drawings).find((candidate) =>
          candidate.anchorLayer?.occurrenceId.endsWith(occurrenceId));
        // §20.4.2.3 + §20.4.3.2: the authored alignment against the cell box.
        expect(drawing!.flowBounds.yPt).toBeCloseTo(expectedTopPt, 3);
      });
    }
  }
});

function alignedRuns(occurrenceId: string, align: string, options: Parameters<typeof anchoredImageRuns>[0] = {}) {
  const runs = anchoredImageRuns({
    occurrenceId, verticalRelativeFrom: 'margin', widthPt: 20, heightPt: 20, wrapKind: 'none', ...options,
  });
  const image = runs[1] as unknown as { __anchorAcquisition: AnchorAcquisitionInput };
  image.__anchorAcquisition = {
    ...image.__anchorAcquisition,
    vertical: { ...image.__anchorAcquisition.vertical, choice: { kind: 'align', value: align } },
  };
  return { runs, image };
}

function allCellParagraphs(document: DocxDocumentModel) {
  const layout = layoutDocument(
    document,
    createLayoutServices(document, { measureContext: makeCtx() }),
    { currentDateMs: 0 },
  );
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) => node.kind === 'table'
    ? node.rows.flatMap((row) => row.cells.flatMap((cell) => cell.blocks.flatMap((block) =>
      block.layout.kind === 'paragraph' ? [block.layout] : [])))
    : []));
}

function allCellDrawings(document: DocxDocumentModel) {
  return allCellParagraphs(document).flatMap((paragraph) => paragraph.drawings.filter((d) => d.anchorLayer));
}

describe('word-layout-in-cell-reference-box carried through layout', () => {
  it('keeps the cell box when a PAGE field reacquires the paragraph', () => {
    const { runs } = alignedRuns('field-bottom', 'bottom');
    const drawings = allCellDrawings(model([paragraph([pageFieldRun(), ...runs])], 160, 144, 'atLeast'));
    expect(drawings).toHaveLength(1);
    expect(drawings[0]!.flowBounds.yPt).toBeCloseTo(124, 3);
  });

  it('does not reuse a cached placement across cells of different heights', () => {
    const first = model([paragraph([...alignedRuns('cache-bottom', 'bottom').runs, textRun('B')])], 160, 144, 'atLeast');
    const second = model([paragraph([...alignedRuns('cache-bottom', 'bottom').runs, textRun('B')])], 160, 60, 'atLeast');
    first.body = [...first.body, ...second.body];
    const drawings = allCellDrawings(first);
    expect(drawings.map((drawing) => Math.round(drawing.flowBounds.yPt))).toEqual([124, 40]);
  });

  it('resolves a page-relative percentage height once', () => {
    const sized = (layoutInCellAlign: string) => {
      const { runs, image } = alignedRuns(`pct-${layoutInCellAlign}`, layoutInCellAlign);
      image.__anchorAcquisition = {
        ...image.__anchorAcquisition,
        relativeSize: {
          horizontal: null,
          vertical: {
            relativeFrom: 'page', relativeFromStatus: 'valid', fraction: 0.5, fractionStatus: 'valid',
          },
        },
      };
      return allCellParagraphs(model([paragraph([...runs, textRun('B')])]))[0]!;
    };
    const host = sized('top');
    // Half of the 200pt page, not half of a box that 100pt height grew.
    expect(host.drawings.find((drawing) => drawing.anchorLayer)!.flowBounds.heightPt).toBeCloseTo(100, 3);
    // The size keeps its provenance in the placement diagnostics.
    const [frame] = host.anchorFrames ?? [];
    expect(frame?.status === 'resolved' ? frame.geometry.size.vertical : null).toEqual({
      source: 'relative', valuePt: 100, relativeFrom: 'page', referenceFrame: 'page', fraction: 0.5,
    });
  });

});

describe('word-layout-in-cell-reference-box against the retained cell geometry', () => {
  /** The 20pt bottom-aligned overlay of a one-cell 100pt row: its painted
   * top below the cell top, and its anchor layer. */
  const overlay = (rule: 'exact' | 'atLeast', mutate: (table: DocTable) => void = () => {}) => {
    const { runs } = alignedRuns('geometry-bottom', 'bottom');
    const document = model([paragraph([...runs, textRun('B')])], 160, 100, rule);
    mutate(document.body[0] as unknown as DocTable);
    const layout = layoutDocument(document, createLayoutServices(document, { measureContext: makeCtx() }), { currentDateMs: 0 });
    const page = layout.pages[0]!;
    const table = page.layers.body.find((node) => node.kind === 'table');
    const entry = page.layers.paintOrder.find((candidate) => candidate.kind === 'drawing');
    if (table?.kind !== 'table' || entry?.kind !== 'drawing') throw new Error('expected a table and its overlay');
    const translationPt = entry.frames.reduce((sum, frame) => frame.kind === 'transform' ? sum + frame.transform.f : sum, 0);
    const cell = table.rows[0]!.cells[0]!;
    return {
      topPt: translationPt + entry.node.flowBounds.yPt - cell.flowBounds.yPt,
      contentHeightPt: cell.contentBounds.heightPt,
      layer: entry.node.anchorLayer!,
    };
  };
  const set = (key: string, value: unknown) => (table: DocTable) => {
    (table.rows[0]!.cells[0] as unknown as Record<string, unknown>)[key] = value;
  };

  it('aligns in the at-least row at 80pt', () => {
    expect(overlay('atLeast').topPt).toBeCloseTo(80, 3);
  });

  it('aligns in the whole at-least height, which the cell margins add to', () => {
    const { topPt, contentHeightPt } = overlay('atLeast', (table) => {
      set('marginTop', 10)(table);
      set('marginBottom', 10)(table);
    });
    expect(contentHeightPt).toBeCloseTo(100, 3);
    expect(topPt).toBeCloseTo(90, 3);
  });

  it('places the overlay from the cell content top whatever the cell vAlign', () => {
    for (const vAlign of ['center', 'bottom']) expect(overlay('atLeast', set('vAlign', vAlign)).topPt).toBeCloseTo(80, 3);
  });

  it('aligns against the content height an at-least row keeps below a 6pt top rule', () => {
    const rule = { style: 'single', width: 6, color: '000000' };
    const ruled = overlay('atLeast', (table) => {
      (table as unknown as { borders: Record<string, unknown> }).borders = { ...noBorders(), top: rule, bottom: rule };
    });
    expect(ruled.contentHeightPt).toBeCloseTo(100, 3);
    expect(ruled.topPt).toBeCloseTo(6 + 80, 3);
  });

  it('places the overlay from the cell content top whatever its paragraph spacing or place in the cell', () => {
    // §20.4.2.3: the object is positioned in the cell, not below the
    // paragraph spacing (§17.3.1.33) or the paragraphs before its anchor.
    const spaced = overlay('atLeast', (table) => {
      (table.rows[0]!.cells[0]!.content[0] as DocParagraph).spaceBefore = 12;
    });
    expect(spaced.layer.cellTopVertical).toBe(true);
    expect(spaced.topPt).toBeCloseTo(80, 3);
    const later = overlay('atLeast', (table) => {
      const cell = table.rows[0]!.cells[0]!;
      const lead = paragraph([textRun('A')]);
      lead.spaceAfter = 6;
      (cell.content[0] as DocParagraph).spaceBefore = 12;
      (cell as { content: unknown[] }).content = [lead, ...cell.content];
    });
    expect(later.topPt).toBeCloseTo(80, 3);
    for (const vAlign of ['center', 'bottom']) {
      expect(overlay('atLeast', (table) => {
        (table.rows[0]!.cells[0]!.content[0] as DocParagraph).spaceBefore = 12;
        set('vAlign', vAlign)(table);
      }).topPt).toBeCloseTo(80, 3);
    }
  });

  it('gives no cell box to a cell of a table with cell spacing', () => {
    // The content height of a spaced cell leaves out the spacing insets row
    // layout resolves per laid-out fragment, so it is not known here.
    const spacing = (value: string | null) => (table: DocTable) => {
      (table as unknown as Record<string, unknown>).__tableLayout = {
        effectiveStyleId: null, ordinaryFlow: true,
        grid: { authored: false, columns: [], requiredColumnCount: 0 },
        preferredWidth: null, layout: { kind: 'fixed' },
        cellSpacing: value === null ? null : { kind: 'dxa', value },
      };
    };
    // Precondition: the same table without spacing has the cell box.
    expect(overlay('atLeast', spacing(null)).layer.cellTopVertical).toBe(true);
    const spaced = overlay('atLeast', spacing('200'));
    // 10pt spacing leaves less than the authored 100pt to the content.
    expect(spaced.contentHeightPt).toBeLessThan(100);
    expect(spaced.layer.cellTopVertical).toBeUndefined();
    // The frame is the cell with the page band height, as before the rule.
    expect(spaced.topPt).toBeCloseTo(overlay('exact', spacing('200')).topPt, 3);
  });

  it('gives no cell box to a VML anchor', () => {
    // allowincell (VML) is not the measured DrawingML layoutInCell.
    const vml = (rule: 'exact' | 'atLeast') => overlay(rule, (table) => {
      const image = (table.rows[0]!.cells[0]!.content[0] as DocParagraph).runs[1] as unknown as {
        __anchorAcquisition: AnchorAcquisitionInput;
      };
      image.__anchorAcquisition = { ...image.__anchorAcquisition, vml: true };
    });
    expect(vml('atLeast').layer.cellTopVertical).toBeUndefined();
    expect(vml('atLeast').topPt).toBeCloseTo(180, 3);
  });

  it('gives no cell box to an exact row, a vertically merged cell or a rotated cell', () => {
    const merge = (table: DocTable) => {
      const row = table.rows[0]!;
      (row.cells[0] as { vMerge: boolean | null }).vMerge = true;
      table.rows.push({ ...row, cells: [{ ...row.cells[0]!, content: [], vMerge: false }] } as never);
    };
    const rotate = set('textDirection', 'tbRl');
    const cases = [
      overlay('exact'),
      overlay('atLeast', merge),
      overlay('atLeast', (table) => { rotate(table); set('vAlign', 'bottom')(table); }),
      overlay('atLeast', (table) => { rotate(table); merge(table); }),
    ];
    // No overlay is placed from a cell box, so none takes a vAlign shift back.
    for (const { layer } of cases) expect(layer.cellTopVertical).toBeUndefined();
    // The frames are the cell with the page band height, as before the rule.
    expect(cases[0]!.topPt).toBeCloseTo(180, 3);
    expect(cases[1]!.topPt).toBeCloseTo(180, 3);
  });
});

describe('word-layout-in-cell-reference-box across pages', () => {
  /** Every anchored overlay the paint plan holds: its page and painted top. */
  const painted = (document: DocxDocumentModel) => {
    const layout = layoutDocument(document, createLayoutServices(document, { measureContext: makeCtx() }), { currentDateMs: 0 });
    return layout.pages.flatMap((page, pageIndex) => page.layers.paintOrder.flatMap((entry) => {
      if (entry.kind !== 'drawing') return [];
      const dyPt = entry.frames.reduce((sum, frame) => frame.kind === 'transform' ? sum + frame.transform.f : sum, 0);
      return [{
        pageIndex,
        topPt: Math.round((dyPt + entry.node.flowBounds.yPt) * 1000) / 1000,
        cellBox: entry.node.anchorLayer?.cellTopVertical === true,
      }];
    }));
  };
  /** The same anchor as a VML shape, which keeps the frames it had before
   * the rule (the cell with the page band height). */
  const asVml = (runs: DocParagraph['runs']) => runs.map((run) => {
    const acquisition = (run as unknown as { __anchorAcquisition?: AnchorAcquisitionInput }).__anchorAcquisition;
    return acquisition ? { ...run, __anchorAcquisition: { ...acquisition, vml: true } } as unknown as typeof run : run;
  });
  const lead = (lines: number) => Array.from({ length: lines }, () => paragraph([textRun('L')]));

  it('admits a row by where its overlay is painted, whatever the cell vAlign', () => {
    // Body 20-180pt. Two 20pt lines put the 100pt row at 60-160pt; its 20pt
    // bottom-aligned overlay is painted at 140-160pt for every vAlign.
    const document = (vAlign: string) => {
      const result = model([paragraph([...alignedRuns('admit', 'bottom').runs, textRun('B')])], 160, 100, 'atLeast');
      ((result.body[0] as unknown as DocTable).rows[0]!.cells[0] as unknown as { vAlign: string }).vAlign = vAlign;
      result.body = [...lead(2) as unknown as BodyElement[], ...result.body];
      return result;
    };
    for (const vAlign of ['top', 'center', 'bottom']) {
      expect(painted(document(vAlign)), vAlign).toEqual([{ pageIndex: 0, topPt: 140, cellBox: true }]);
    }
  });

  it('keeps the frames of a split row for an overlay in the continued part of a paragraph', () => {
    // Five 20pt lines leave 60pt of page 1 to the automatic row, whose
    // paragraph of seven 16-character lines continues on page 2 with its
    // anchor.
    const document = (vml: boolean) => {
      const { runs } = alignedRuns('continued', 'center');
      const result = model([paragraph([
        textRun('A'.repeat(16 * 4)), ...(vml ? asVml(runs) : runs), textRun('B'.repeat(16 * 3)),
      ])]);
      result.body = [...lead(5) as unknown as BodyElement[], ...result.body];
      return result;
    };
    const control = painted(document(true));
    // Precondition: the anchor is on page 2, inside the page.
    expect(control).toHaveLength(1);
    expect(control[0]!.pageIndex).toBe(1);
    expect(control[0]!.topPt).toBeGreaterThan(20);
    expect(painted(document(false))).toEqual(control);
  });

  it('keeps the frames of a split row for an overlay in the final fragment of an at-least row', () => {
    // A row of at least 70pt with a 5pt top margin after four lines: page 1
    // holds three of its five lines, and the last anchors a bottom-aligned
    // overlay in the fragment on page 2.
    const document = (vml: boolean) => {
      const { runs } = alignedRuns('final-fragment', 'bottom');
      const result = model([
        ...Array.from({ length: 4 }, () => paragraph([textRun('A')])),
        paragraph([...(vml ? asVml(runs) : runs), textRun('B')]),
      ], 160, 70, 'atLeast');
      (result.body[0] as unknown as { cellMarginTop: number }).cellMarginTop = 5;
      result.body = [...lead(4) as unknown as BodyElement[], ...result.body];
      return result;
    };
    const control = painted(document(true));
    expect(control).toHaveLength(1);
    expect(control[0]!.pageIndex).toBe(1);
    expect(control[0]!.cellBox).toBe(false);
    expect(painted(document(false))).toEqual(control);
  });
});

describe('word-rotated-cell-floating-picture', () => {
  /** The 40 by 30pt picture of a 100 by 150pt cell as painted, relative to the cell. */
  const painted = (
    textDirection: string, mode: number, wrapKind: 'none' | 'square' | 'tight' | 'topAndBottom',
    dx: number, dy: number, axes: { horizontal?: object; vertical?: object } = {}, exactRowPt = 0,
  ) => {
    const runs = anchoredImageRuns({
      verticalRelativeFrom: 'paragraph', horizontalOffsetPt: dx, verticalOffsetPt: dy, widthPt: 40, heightPt: 30, wrapKind,
    }).map((run) => {
      const anchor = (run as unknown as { __anchorAcquisition?: AnchorAcquisitionInput }).__anchorAcquisition;
      return anchor ? { ...run, __anchorAcquisition: {
        ...anchor, horizontal: { ...anchor.horizontal, ...axes.horizontal }, vertical: { ...anchor.vertical, ...axes.vertical },
      } } as unknown as typeof run : run;
    });
    const document = model([paragraph([...runs, textRun('A B')])], 100, exactRowPt || 150);
    document.settings = { compatibilityMode: mode };
    const row = (document.body[0] as unknown as DocTable).rows[0]! as unknown as { rowHeightRule: string; cells: { textDirection: string }[] };
    row.cells[0]!.textDirection = textDirection;
    row.rowHeightRule = exactRowPt ? 'exact' : 'atLeast';
    const layout = layoutDocument(document, createLayoutServices(document, { measureContext: makeCtx() }), { currentDateMs: 0 });
    const entry = layout.pages[0]!.layers.paintOrder.find((candidate) => candidate.kind === 'drawing');
    if (entry?.kind !== 'drawing') throw new Error('Expected the picture');
    const command = entry.node.commands[0]!;
    if (command.kind !== 'resource') throw new Error('Expected a picture command');
    let matrix = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
    const transforms = [...entry.frames.flatMap((frame) => frame.kind === 'transform' ? [frame.transform] : []), entry.node.transform!];
    for (const next of transforms) {
      matrix = {
        a: matrix.a * next.a + matrix.c * next.b, b: matrix.b * next.a + matrix.d * next.b,
        c: matrix.a * next.c + matrix.c * next.d, d: matrix.b * next.c + matrix.d * next.d,
        e: matrix.a * next.e + matrix.c * next.f + matrix.e, f: matrix.b * next.e + matrix.d * next.f + matrix.f,
      };
    }
    // Upright: the picture's own axes are the page's.
    expect([matrix.a, matrix.b, matrix.c, matrix.d].map((value) => value + 0)).toEqual([1, 0, 0, 1]);
    expect([command.rect.widthPt, command.rect.heightPt]).toEqual([40, 30]);
    return {
      at: [matrix.e + command.rect.xPt - 20, matrix.f + command.rect.yPt - 20].map((value) => Math.round(value * 1000) / 1000 + 0),
      cut: entry.frames.some((frame) => frame.kind === 'clip' && frame.clip.widthPt === 100),
    };
  };

  it.each([
    // btLr: from the bottom left corner of the cell.
    ['btLr', 'none', 0, 0, [0, 150], [0, 150]],
    ['btLr', 'none', -60, -60, [-60, 90], [-60, 90]],
    ['btLr', 'square', 0, 0, [0, 120], [0, 150]],
    ['btLr', 'square', 30, -60, [30, 90], [30, 90]],
    ['btLr', 'tight', -60, 40, [0, 120], [0, 190]],
    ['btLr', 'topAndBottom', 10, -10, [10, 120], [10, 140]],
    // tbRl: from the top right corner of the cell.
    ['tbRl', 'none', 0, 0, [100, 0], [100, 0]],
    ['tbRl', 'none', -60, -60, [40, -60], [40, -60]],
    ['tbRl', 'square', 0, 10, [60, 10], [60, 10]],
    ['tbRl', 'square', 0, 200, [60, 120], [60, 200]],
    ['tbRl', 'tight', -60, 40, [40, 40], [40, 40]],
    ['tbRl', 'topAndBottom', 30, -60, [60, 0], [60, 0]],
  ] as const)('places a picture in a %s cell with %s wrapping at %i, %i as Word does', (direction, wrap, dx, dy, mode15, mode14) => {
    expect(painted(direction, 15, wrap, dx, dy)).toEqual({ at: mode15, cut: wrap !== 'none' });
    expect(painted(direction, 14, wrap, dx, dy)).toEqual({ at: mode14, cut: false });
  });

  it.each(['btLr', 'tbRl'])('keeps a wrapping picture of a %s cell in a row of exact height in every mode', (direction) => {
    const x = direction === 'btLr' ? 0 : 60;
    for (const mode of [12, 14, 15]) {
      // A row of 50pt holds the picture of 30pt; from the bottom of a btLr cell, the top of a tbRl cell.
      for (const [dy, top] of [[100, 20], [-100, 0], [direction === 'btLr' ? -40 : 10, 10]] as const) {
        expect(painted(direction, mode, 'square', 0, dy, {}, 50)).toEqual({ at: [x, top], cut: mode === 15 });
      }
      // One of 20pt shows its upper part, in mode 15 a btLr cell its lower part.
      for (const dy of [-40, 0, 100]) {
        expect(painted(direction, mode, 'square', 0, dy, {}, 20))
          .toEqual({ at: [x, direction === 'btLr' && mode === 15 ? -10 : 0], cut: true });
      }
      expect(painted(direction, mode, 'none', 0, 100, {}, 50)).toEqual({ at: [x === 0 ? 0 : 100, direction === 'btLr' ? 150 : 100], cut: false });
    }
  });

  it('aligns to the corner where the text starts and to the top of the cell', () => {
    const horizontal = (value: string) => ({ horizontal: { choice: { kind: 'align', value } } });
    const vertical = (relativeFrom: string, choice: object) => ({ vertical: { relativeFrom, choice } });
    for (const mode of [14, 15]) {
      expect(['left', 'center', 'right'].map((value) => painted('btLr', mode, 'none', 0, 0, horizontal(value)).at[0])).toEqual([0, -20, -40]);
      expect(['left', 'center', 'right'].map((value) => painted('tbRl', mode, 'none', 0, 0, horizontal(value)).at[0])).toEqual([100, 80, 60]);
      for (const direction of ['btLr', 'tbRl']) {
        expect(painted(direction, mode, 'none', 0, 0, vertical('margin', { kind: 'offset', valuePt: 20 })).at[1]).toBe(20);
        expect(painted(direction, mode, 'none', 0, 0, vertical('page', { kind: 'offset', valuePt: 120 })).at[1]).toBe(120);
        for (const value of ['top', 'center', 'bottom']) {
          expect(painted(direction, mode, 'none', 0, 0, vertical('margin', { kind: 'align', value })).at[1]).toBe(0);
        }
      }
      expect(painted('btLr', mode, 'none', 0, 0, vertical('line', { kind: 'offset', valuePt: 20 })).at[1]).toBe(140);
      expect(painted('tbRl', mode, 'none', 0, 0, vertical('line', { kind: 'offset', valuePt: 20 })).at[1]).toBe(20);
    }
  });
});
