import { describe, expect, it } from 'vitest';
import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { syntheticDocxModel } from '../testing/synthetic-document.js';
import type { DocParagraph, DocRun, DocTable, DocxDocumentModel } from '../types.js';
import type { BodyAcquisitionState } from './acquisition-context.js';
import {
  retainTableInPassMemo,
  retainedTableFromPassMemo,
  retainedTablePassKey,
} from './retained-table-pass-cache.js';
import {
  createFieldAcquisitionServicesView,
  createLayoutServicesRuntimeView,
  createParagraphAcquisitionCacheServicesView,
} from './runtime-state.js';
import type { RetainedTableAcquisition } from './table-acquisition.js';
import type { TableLayoutSource } from './table-source-acquisition.js';
import type { LayoutPage, PaintNode } from './types.js';

function model(): DocxDocumentModel {
  return {
    section: {
      pageWidth: 612, pageHeight: 792,
      marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72,
      headerDistance: 36, footerDistance: 36,
      titlePage: false, evenAndOddHeaders: false,
    },
    body: [],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as DocxDocumentModel;
}

function measureContext(): CanvasRenderingContext2D {
  return {
    font: '',
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText: (text: string) => ({ width: text.length * 5 }) as TextMetrics,
  } as unknown as CanvasRenderingContext2D;
}

function state(overrides: Partial<BodyAcquisitionState> = {}): BodyAcquisitionState {
  const services = createParagraphAcquisitionCacheServicesView(
    createLayoutServices(model(), { measureContext: measureContext() }),
  );
  const sectionLayout = {
    geometry: { pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72 },
    columns: [{ xPt: 72, wPt: 468 }],
    columnSeparator: false,
    grid: { kind: 'none', linePitchPt: null, charSpacePt: null },
    textDirection: 'lrTb',
    sectionBidi: false,
    verticalAlignment: 'top',
  };
  return {
    ctx: {},
    verticalGlyphMeasurement: {},
    acquisitionInputs: {},
    contentX: 72,
    contentW: 468,
    y: 100,
    pageH: 792,
    pageIndex: 0,
    totalPages: 1,
    marginLeft: 72,
    marginRight: 72,
    marginTop: 72,
    marginBottom: 72,
    pageWidth: 612,
    layoutSettings: {},
    sectionLayout,
    storyContext: { story: 'body', containers: [], lineNumberingEligible: true },
    docEastAsian: false,
    fontFamilyClasses: {},
    resolvedLocalFonts: {},
    layoutServices: services,
    retainedTableAcquisition: {},
    retainedTablesBySourceIndex: new Map(),
    kinsoku: {},
    defaultTabPt: 36,
    floats: [],
    floatParaSeq: 0,
    ...overrides,
  } as unknown as BodyAcquisitionState;
}

function textRun(text: string, extra: Record<string, unknown> = {}): DocRun {
  return {
    type: 'text',
    text,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontSize: 10,
    color: null,
    fontFamily: 'Times New Roman',
    isLink: false,
    background: null,
    vertAlign: null,
    hyperlink: null,
    ...extra,
  } as DocRun;
}

function fieldRun(fieldType: 'page' | 'numPages', fallbackText: string): DocRun {
  return {
    type: 'field',
    fieldType,
    instruction: fieldType === 'page' ? 'PAGE' : 'NUMPAGES',
    fallbackText,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontSize: 10,
    color: null,
    fontFamily: 'Times New Roman',
    background: null,
    vertAlign: null,
  } as DocRun;
}

function plainParagraph(runs: DocRun[], extra: Partial<DocParagraph> = {}): DocParagraph {
  return {
    alignment: 'left',
    indentLeft: 0,
    indentRight: 0,
    indentFirst: 0,
    spaceBefore: 0,
    spaceAfter: 0,
    lineSpacing: null,
    numbering: null,
    tabStops: [],
    runs,
    ...extra,
  };
}

function simpleTable(
  runs: DocRun[],
  opts: {
    table?: Partial<DocTable>;
    cell?: Partial<DocTable['rows'][number]['cells'][number]>;
    paragraph?: Partial<DocParagraph>;
  } = {},
): TableLayoutSource {
  return {
    colWidths: [234, 234],
    borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
    cellMarginTop: 0,
    cellMarginBottom: 0,
    cellMarginLeft: 4,
    cellMarginRight: 4,
    jc: 'left',
    rows: [{
      rowHeight: null,
      rowHeightRule: 'auto',
      isHeader: false,
      cells: [{
        colSpan: 1,
        vMerge: null,
        borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
        background: null,
        vAlign: 'top',
        widthPt: 234,
        content: [{ type: 'paragraph', ...plainParagraph(runs, opts.paragraph) }],
        ...opts.cell,
      }],
    }],
    ...opts.table,
  } as TableLayoutSource;
}

describe('retained table pass memo key', () => {
  const dependentTable = simpleTable([
    fieldRun('numPages', '1'),
    textRun('1', { noteRef: { kind: 'footnote', id: '1' } }),
  ]);

  it('is equal for states that differ only in fields table acquisition replaces or rebuilds', () => {
    const base = state();
    const key = retainedTablePassKey(base, 3, 468, [dependentTable]);
    expect(key).toBeDefined();
    // Cell states replace the cursor, exclusions and prescan set; sessions
    // rebuild their closures and per-session table records identically.
    const other: BodyAcquisitionState = {
      ...base,
      y: 400,
      floats: [{ x: 0, y: 0, w: 10, h: 10 } as unknown as BodyAcquisitionState['floats'][number]],
      floatParaSeq: 7,
      pageAnchorPrescanned: new Set(),
      frozenAnchorFrames: new Map([['a', { xPt: 0, yPt: 0, widthPt: 1, heightPt: 1 }]]),
      retainedTablesBySourceIndex: new Map(),
      retainedTableAcquisition: {} as BodyAcquisitionState['retainedTableAcquisition'],
      // A section context rebuilt for another page with the same content.
      sectionLayout: structuredClone(base.sectionLayout),
    };
    expect(retainedTablePassKey(other, 3, 468, [dependentTable])).toBe(key);
  });

  it('reuses anchor-free acquisitions across enclosing story columns', () => {
    const base = state({ storyColumnFrame: { xPt: 72, widthPt: 225 } });
    const key = retainedTablePassKey(base, 3, 100, [dependentTable]);
    expect(key).toBeDefined();
    expect(retainedTablePassKey({
      ...base,
      storyColumnFrame: { xPt: 315, widthPt: 225 },
    }, 3, 100, [dependentTable])).toBe(key);
  });

  it('differs for any location, page, field or document-object difference', () => {
    const base = state();
    const key = retainedTablePassKey(base, 3, 468, [dependentTable]);
    expect(retainedTablePassKey(base, 4, 468, [dependentTable])).not.toBe(key);
    expect(retainedTablePassKey(base, 3, 400, [dependentTable])).not.toBe(key);
    const variants: Partial<BodyAcquisitionState>[] = [
      { contentX: 300 },
      { pageIndex: 1 },
      { totalPages: 2 },
      { displayPageNumber: 5 },
      { pageH: 700 },
      { marginTop: 50 },
      { containerShading: 'FF0000' },
      { uprightPhysicalTable: true },
      { noteReferenceNumber: 2 },
      { currentDateMs: 1 },
      { sectionLayout: { ...base.sectionLayout, textDirection: 'tbRl' } },
      { layoutSettings: {} as BodyAcquisitionState['layoutSettings'] },
      { fontFamilyClasses: {} },
    ];
    for (const variant of variants) {
      expect(retainedTablePassKey({ ...base, ...variant }, 3, 468, [dependentTable])).not.toBe(key);
    }
  });

  it('declines states it cannot key exactly', () => {
    expect(retainedTablePassKey(state({ revisionAuthorColor: () => '#000000' }), 3, 468, [dependentTable]))
      .toBeUndefined();
    const unscoped = state({
      layoutServices: createLayoutServices(model(), { measureContext: measureContext() }),
    });
    expect(retainedTablePassKey(unscoped, 3, 468, [dependentTable])).toBeUndefined();
  });

  it('reuses keys and memo entries for plain tables (including plain nested tables) across field-convergence views', () => {
    const plain = simpleTable([
      textRun('Alpha'),
      { type: 'break', breakType: 'line' },
      { type: 'ptab', alignment: 'right', relativeTo: 'margin', leader: 'none' } as DocRun,
    ]);
    const plainNested = {
      ...simpleTable([]),
      rows: [{
        ...simpleTable([]).rows[0]!,
        cells: [{
          ...simpleTable([]).rows[0]!.cells[0]!,
          content: [{ type: 'table', ...(plain as DocTable) }],
        }],
      }],
    } as TableLayoutSource;

    const base = state();
    const fieldView = createFieldAcquisitionServicesView(base.layoutServices!, { totalPages: 12 });
    const pass2State: BodyAcquisitionState = {
      ...base,
      layoutServices: fieldView,
      pageIndex: 4,
      totalPages: 12,
      displayPageNumber: 5,
      pageNumberFormat: 'upperRoman',
      currentDateMs: 1_700_000_000_000,
      noteNumbers: new Map([['footnote:1', 3]]),
      noteNumbering: {
        footnote: { format: 'decimal', start: 1 },
        endnote: { format: 'lowerRoman', start: 1 },
        formats: new Map([['footnote:1', 'decimal']]),
      },
      noteReferenceNumber: 3,
    };

    for (const table of [plain, plainNested]) {
      const pass1Key = retainedTablePassKey(base, 3, 468, [table]);
      expect(pass1Key).toEqual(expect.any(String));
      expect(retainedTablePassKey(pass2State, 3, 468, [table])).toBe(pass1Key);
    }

    const pass1Key = retainedTablePassKey(base, 3, 468, [plain])!;
    const sentinel = { kind: 'sentinel' } as unknown as RetainedTableAcquisition;
    retainTableInPassMemo(base.layoutServices!, plain, pass1Key, sentinel);
    expect(retainedTableFromPassMemo(fieldView, plain, pass1Key)).toBe(sentinel);

    // Changing an underlying service identity still produces a distinct defined key.
    const replacedText = createLayoutServicesRuntimeView(base.layoutServices!, {
      text: { ...base.layoutServices!.text },
    });
    const replacedKey = retainedTablePassKey({ ...base, layoutServices: replacedText }, 3, 468, [plain]);
    expect(replacedKey).toEqual(expect.any(String));
    expect(replacedKey).not.toBe(pass1Key);

    // A separate pagination execution gets a fresh runtime cache and misses the memo.
    const nextExecution = createParagraphAcquisitionCacheServicesView(
      createLayoutServices(model(), { measureContext: measureContext() }),
    );
    expect(retainedTableFromPassMemo(nextExecution, plain, pass1Key)).toBeUndefined();
  });

  it('keys field-only and note-only tables selectively while retaining service-view identity', () => {
    const base = state();
    const fieldView = createFieldAcquisitionServicesView(base.layoutServices!, { totalPages: 9 });

    const fieldTable = simpleTable([fieldRun('numPages', '1')]);
    const fieldKey = retainedTablePassKey(base, 3, 468, [fieldTable]);
    expect(retainedTablePassKey({ ...base, totalPages: 9 }, 3, 468, [fieldTable])).not.toBe(fieldKey);
    expect(retainedTablePassKey({ ...base, pageIndex: 2 }, 3, 468, [fieldTable])).not.toBe(fieldKey);
    expect(retainedTablePassKey({ ...base, currentDateMs: 99 }, 3, 468, [fieldTable])).not.toBe(fieldKey);
    expect(retainedTablePassKey({ ...base, layoutServices: fieldView }, 3, 468, [fieldTable])).not.toBe(fieldKey);
    expect(retainedTablePassKey({ ...base, noteReferenceNumber: 4 }, 3, 468, [fieldTable])).toBe(fieldKey);

    const noteTable = simpleTable([
      textRun('1', { noteRef: { kind: 'footnote', id: '1' } }),
    ]);
    const noteKey = retainedTablePassKey(base, 3, 468, [noteTable]);
    expect(retainedTablePassKey({ ...base, noteNumbers: new Map([['footnote:1', 2]]) }, 3, 468, [noteTable]))
      .not.toBe(noteKey);
    expect(retainedTablePassKey({
      ...base,
      noteNumbering: {
        footnote: { format: 'decimal', start: 1 },
        endnote: { format: 'lowerRoman', start: 1 },
        formats: new Map([['footnote:1', 'lowerRoman']]),
      },
    }, 3, 468, [noteTable])).not.toBe(noteKey);
    expect(retainedTablePassKey({ ...base, noteReferenceNumber: 2 }, 3, 468, [noteTable])).not.toBe(noteKey);
    expect(retainedTablePassKey({ ...base, layoutServices: fieldView }, 3, 468, [noteTable])).not.toBe(noteKey);
    expect(retainedTablePassKey({ ...base, pageIndex: 2, totalPages: 9 }, 3, 468, [noteTable])).toBe(noteKey);
  });

  it('keeps conservative keying for positioned, framed, rotated, non-text-run, nested-field and adjacent-group tables', () => {
    const base = state();
    const fieldView = createFieldAcquisitionServicesView(base.layoutServices!, { totalPages: 9 });
    const fieldTable = simpleTable([fieldRun('numPages', '1')]);
    const framePr = {
      dropCap: 'none',
      lines: 1,
      wrap: 'around',
      hAnchor: 'page',
      vAnchor: 'page',
      hRule: 'auto',
      hSpace: 0,
      vSpace: 0,
    };

    const conservativeTables: TableLayoutSource[] = [
      simpleTable([], {
        table: {
          tblpPr: { horzAnchor: 'margin', vertAnchor: 'text', tblpX: 0, tblpY: 0 } as DocTable['tblpPr'],
        },
      }),
      simpleTable([], { cell: { textDirection: 'tbRl' } }),
      simpleTable([], { paragraph: { framePr } }),
      simpleTable([{ type: 'image', widthPt: 10, heightPt: 10, relId: 'rId1', floating: false } as unknown as DocRun]),
      {
        ...simpleTable([]),
        rows: [{
          ...simpleTable([]).rows[0]!,
          cells: [{
            ...simpleTable([]).rows[0]!.cells[0]!,
            content: [{ type: 'table', ...(fieldTable as DocTable) }],
          }],
        }],
      } as TableLayoutSource,
    ];
    for (const table of conservativeTables) {
      const k = retainedTablePassKey(base, 3, 468, [table]);
      expect(retainedTablePassKey({ ...base, totalPages: 9 }, 3, 468, [table])).not.toBe(k);
      expect(retainedTablePassKey({ ...base, layoutServices: fieldView }, 3, 468, [table])).not.toBe(k);
    }

    // Adjacent table group inherits the union of member dependencies.
    const plain = simpleTable([textRun('Plain')]);
    const groupKey = retainedTablePassKey(base, -1, 468, [plain, fieldTable]);
    expect(retainedTablePassKey({ ...base, totalPages: 9 }, -1, 468, [plain, fieldTable]))
      .not.toBe(groupKey);
  });

  it('reuses plain tables across reserve/field convergence while re-resolving NUMPAGES in table cells', () => {
    function collectText(nodes: readonly PaintNode[]): string[] {
      const out: string[] = [];
      for (const node of nodes) {
        if (node.kind === 'paragraph') {
          for (const line of node.lines) {
            for (const p of line.placements) {
              if (p.kind === 'text') out.push(p.text);
            }
          }
        } else if (node.kind === 'table') {
          for (const row of node.rows) {
            for (const cell of row.cells) {
              out.push(...collectText(cell.blocks.map((b) => b.layout)));
            }
          }
        }
      }
      return out;
    }

    const marker = 'PLAIN_MEMO_TOKEN';
    function run(multiPass: boolean) {
      const doc = syntheticDocxModel('tables', { paragraphs: 12 });
      const plainMarkerTable = simpleTable([textRun(marker)]) as DocTable;
      doc.body.push({ type: 'table', ...plainMarkerTable });
      if (multiPass) {
        const fieldTable = simpleTable([
          textRun('Pages='),
          fieldRun('numPages', '1'),
        ]) as DocTable;
        doc.body.push({ type: 'table', ...fieldTable });
        const headerLines = Array.from({ length: 14 }, (_, index) => ({
          type: 'paragraph' as const,
          ...plainParagraph([textRun(`Tall header line ${index + 1}`, { fontSize: 12 })]),
        }));
        doc.headers = { default: { body: headerLines }, first: null, even: null };
      }

      let markerShapes = 0;
      const baseServices = createLayoutServices(doc, { measureContext: measureContext() });
      const services = createLayoutServicesRuntimeView(baseServices, {
        text: {
          ...baseServices.text,
          shape: (request) => {
            if (request.text.includes(marker)) markerShapes += 1;
            return baseServices.text.shape(request);
          },
        },
      });
      const layout = layoutDocument(doc, services);
      return { layout, markerShapes };
    }

    const singlePass = run(false);
    const multiPass = run(true);

    // Tall header expands body top reserve and increases page count, triggering
    // reserve- and field-convergence passes.
    expect(multiPass.layout.pages.length).toBeGreaterThan(singlePass.layout.pages.length);
    // Plain table is shaped the exact same number of times as in a single-pass
    // layout: convergence passes reuse its retained acquisition from the memo.
    expect(multiPass.markerShapes).toBeGreaterThan(0);
    expect(multiPass.markerShapes).toBe(singlePass.markerShapes);
    // Meanwhile the table containing NUMPAGES still re-acquires and converges
    // to the authoritative final page count.
    const allText = multiPass.layout.pages
      .flatMap((page: LayoutPage) => collectText(page.layers.body))
      .join('');
    expect(allText).toContain(`Pages=${multiPass.layout.pages.length}`);
  });
});
