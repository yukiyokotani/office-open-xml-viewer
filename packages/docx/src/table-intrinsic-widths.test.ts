import { compatProfile } from './test-support/compat-environment.test-support.js';
import { beforeAll, describe, expect, it } from 'vitest';
import { Canvas } from 'skia-canvas';
import { DEFAULT_KINSOKU_RULES } from '@silurus/ooxml-core';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { resolveColumnWidths } from './test-support/renderer-internals.test-support.js';
import {
  measureParagraphIntrinsicWidths,
  measureTableCellIntrinsicWidths,
} from './layout/intrinsic-width.js';
import { bodyAcquisitionInputProjections } from './parser-model.js';
import {
  resolveDocumentLayoutSettings,
  resolveSectionLayoutContext,
  type ParagraphLayoutContext,
} from './layout-context.js';
import { createTextLayoutService, type TextLayoutService } from './layout/text.js';
import { createFontResolver } from './layout/font-service.js';
import type {
  BodyElement,
  CellElement,
  DocParagraph,
  DocTable,
  DocTableCell,
  DocTableRow,
  DocxDocumentModel,
  SectionProps,
} from './types.js';

type ColumnState = Parameters<typeof resolveColumnWidths>[2];

function measuringContext(
  widthOf: (text: string) => number = (text) => [...text].length * 5,
): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText(text: string) {
      const width = widthOf(text);
      return {
        width,
        actualBoundingBoxLeft: 0,
        actualBoundingBoxRight: /^[、。]$/u.test(text) ? width / 2 : width,
        fontBoundingBoxAscent: 8,
        fontBoundingBoxDescent: 2,
        actualBoundingBoxAscent: 8,
        actualBoundingBoxDescent: 2,
      } as TextMetrics;
    },
    save() {}, restore() {}, beginPath() {}, closePath() {}, moveTo() {}, lineTo() {},
    stroke() {}, fill() {}, fillRect() {}, strokeRect() {}, clip() {}, rect() {},
    scale() {}, translate() {}, rotate() {}, setLineDash() {}, clearRect() {}, arc() {},
    quadraticCurveTo() {}, bezierCurveTo() {}, drawImage() {}, fillText() {}, strokeText() {},
    createLinearGradient() { return { addColorStop() {} }; },
    fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1,
    textAlign: 'left', direction: 'ltr',
  } as unknown as CanvasRenderingContext2D;
}

beforeAll(() => {
  (globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class {
    private readonly context = measuringContext();
    getContext() { return this.context; }
  };
});

const borders = {
  top: null, right: null, bottom: null, left: null, insideH: null, insideV: null,
};

function textRun(text: string): DocParagraph['runs'][number] {
  return {
    type: 'text', text, fontSize: 10, fontFamily: 'serif',
    bold: false, italic: false, underline: false, strikethrough: false,
    color: null, isLink: false, background: null, vertAlign: null, hyperlink: null,
  } as DocParagraph['runs'][number];
}

function paragraph(
  runs: DocParagraph['runs'],
  overrides: Partial<DocParagraph> = {},
): DocParagraph {
  return {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    widowControl: false, runs, defaultFontSize: 10, defaultFontFamily: 'serif',
    ...overrides,
  } as unknown as DocParagraph;
}

function cell(content: CellElement[]): DocTableCell {
  return {
    content, colSpan: 1, vMerge: null, borders, background: null, vAlign: 'top',
    widthPt: null, widthPct: null,
    marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
  } as unknown as DocTableCell;
}

function row(cells: DocTableCell[]): DocTableRow {
  return { cells, rowHeight: null, rowHeightRule: 'auto', isHeader: false } as DocTableRow;
}

function table(
  rows: DocTableRow[],
  colWidths: number[],
  layout?: 'fixed' | 'autofit',
): DocTable {
  return {
    type: 'table', rows, colWidths, borders,
    cellMarginTop: 0, cellMarginRight: 0, cellMarginBottom: 0, cellMarginLeft: 0,
    jc: 'left', ...(layout ? { layout } : {}),
  } as unknown as DocTable;
}

function model(body: BodyElement[]): DocxDocumentModel {
  const section = {
    pageWidth: 220, pageHeight: 300,
    marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
    headerDistance: 4, footerDistance: 4, titlePage: false, evenAndOddHeaders: false,
    sectionStart: 'nextPage', columns: null,
  } as SectionProps;
  return {
    section, body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: {}, footnotes: [],
  } as unknown as DocxDocumentModel;
}

function columnState(
  ctx: CanvasRenderingContext2D,
  services = createLayoutServices(model([]), { measureContext: ctx }),
): ColumnState {
  const document = model([]);
  const layoutSettings = resolveDocumentLayoutSettings(document);
  return {
    ctx, fontFamilyClasses: {}, layoutServices: services,
    pageWidth: 200, pageH: 300, pageIndex: 0, totalPages: 1,
    defaultTabPt: 36,
    acquisitionInputs: bodyAcquisitionInputProjections,
    layoutSettings,
    sectionLayout: resolveSectionLayoutContext(layoutSettings, document.section),
  } as unknown as ColumnState;
}

describe('table intrinsic content widths', () => {
  const intrinsicContext = (overrides: Partial<ParagraphLayoutContext> = {}): ParagraphLayoutContext => ({
    lineGrid: { active: false, pitchPt: null },
    characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
    rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
    physicalIndentLeftPt: 0,
    physicalIndentRightPt: 0,
    firstIndentPt: 0,
    lineSpacing: null,
    spaceBeforePt: 0,
    spaceAfterPt: 0,
    baseRtl: false,
    isJustified: false,
    stretchLastLine: false,
    tabStops: [],
    hasRuby: false,
    hasEastAsianText: true,
    kinsoku: DEFAULT_KINSOKU_RULES,
    defaultTabPt: 36,
    ...overrides,
  });

  it('ignores paragraph intrinsic width for an empty unnumbered cell paragraph', () => {
    const source = paragraph([]);
    const measured: DocParagraph[] = [];
    expect(measureTableCellIntrinsicWidths(
      cell([source as CellElement]),
      { left: 5.4, right: 5.4 },
      {
        paragraph: (value) => {
          measured.push(value as DocParagraph);
          return { minWidthPt: 10.8, maxWidthPt: 10.8 };
        },
        nestedTable: () => ({ minWidthPt: 0, maxWidthPt: 0 }),
      },
    )).toEqual({ minWidthPt: 10.8, maxWidthPt: 10.8, horizontalInsetPt: 10.8 });
    expect(measured).toEqual([]);
  });

  it('retains paragraph intrinsic width when the cell has a visible run', () => {
    const source = paragraph([textRun('X')]);
    expect(measureTableCellIntrinsicWidths(
      cell([source as CellElement]),
      { left: 5.4, right: 5.4 },
      {
        paragraph: () => ({ minWidthPt: 15.8, maxWidthPt: 15.8 }),
        nestedTable: () => ({ minWidthPt: 0, maxWidthPt: 0 }),
      },
    )).toEqual({ minWidthPt: 26.6, maxWidthPt: 26.6, horizontalInsetPt: 10.8 });
  });

  it('uses full unbroken content as the AutoFit minimum for auto-width noWrap cells', () => {
    const source = paragraph([textRun('words with spaces')]);
    const content = { ...cell([source as CellElement]), noWrap: true, widthPt: null };
    const dependencies = {
      paragraph: () => ({ minWidthPt: 20, maxWidthPt: 100, noWrapWidthPt: 80 }),
      nestedTable: () => ({ minWidthPt: 0, maxWidthPt: 0 }),
    };
    expect(measureTableCellIntrinsicWidths(
      content,
      { left: 5, right: 5 },
      dependencies,
      'autofit',
    )).toEqual({ minWidthPt: 90, maxWidthPt: 110, horizontalInsetPt: 10 });
    expect(measureTableCellIntrinsicWidths(
      content,
      { left: 5, right: 5 },
      dependencies,
      'fixed',
    )).toEqual({ minWidthPt: 30, maxWidthPt: 110, horizontalInsetPt: 10 });
  });

  it('measures an omitted-tcW noWrap minimum beyond the available band', () => {
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu';
    const makeTable = (noWrap: boolean) => table([row([
      { ...cell([paragraph([textRun(words)]) as CellElement]), noWrap },
      cell([paragraph([textRun('x')]) as CellElement]),
    ])], [100, 100]);
    const ctx = measuringContext();
    const on = resolveColumnWidths(makeTable(true), 200, columnState(ctx));
    const off = resolveColumnWidths(makeTable(false), 200, columnState(ctx));

    // The deterministic canvas measures 330pt. A 200pt-clamped paragraph
    // width would allocate about 195pt here, so this checks the production
    // paragraph probe rather than injecting a precomputed intrinsic width.
    expect(on[0]).toBeCloseTo(200 * 330 / 335, 6);
    expect(on[0]).toBeGreaterThan(off[0]!);
    expect(on[1]).toBeLessThan(off[1]!);
  });

  it('uses actual canvas glyph advances for the omitted-tcW noWrap minimum', () => {
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu';
    const makeTable = (noWrap: boolean) => table([row([
      { ...cell([paragraph([textRun(words)]) as CellElement]), noWrap },
      cell([paragraph([textRun('x')]) as CellElement]),
    ])], [100, 100]);
    const ctx = new Canvas(1, 1).getContext('2d') as unknown as CanvasRenderingContext2D;
    const state = columnState(ctx);
    const on = resolveColumnWidths(makeTable(true), 200, state);
    const off = resolveColumnWidths(makeTable(false), 200, state);

    // The full phrase is wider than the available band in a real font. If
    // paragraph maxWidthPt is clamped first, this relative result fails.
    ctx.font = '10pt serif';
    expect(ctx.measureText(words).width).toBeGreaterThan(200);
    expect(on[0]).toBeGreaterThan(off[0]! + 5);
    expect(on[0]).toBeGreaterThan(195);
    expect(on[1]).toBeLessThan(off[1]!);
  });

  it('passes dxa noWrap through acquisition to the competing AutoFit columns', () => {
    const makeTable = (noWrap: boolean) => table([row([
      { ...cell([paragraph([textRun('first')]) as CellElement]), widthPt: 100, noWrap },
      { ...cell([paragraph([textRun('other')]) as CellElement]), widthPt: 100 },
    ])], [100, 100]);
    const ctx = measuringContext();
    expect(resolveColumnWidths(makeTable(true), 150, columnState(ctx))).toEqual([100, 50]);
    expect(resolveColumnWidths(makeTable(false), 150, columnState(ctx))).toEqual([75, 75]);
  });

  it('honors outer-margin overhang already present in a saved AutoFit grid', () => {
    const makeTable = (marginPt: number, grid = [240, 238.8]) => table([row([
      { ...cell([paragraph([textRun('first')]) as CellElement]), marginLeft: marginPt, marginRight: marginPt },
      { ...cell([paragraph([textRun('other')]) as CellElement]), marginLeft: marginPt, marginRight: marginPt },
    ])], grid);
    const state = columnState(measuringContext());

    // Word's saved grid is 478.8pt for a 468pt text band and 5.4pt outer
    // cell margins. With zero cell margins, the same grid fits to 468pt.
    expect(resolveColumnWidths(makeTable(5.4), 468, state)
      .reduce((sum, width) => sum + width, 0)).toBeCloseTo(478.8, 6);
    expect(resolveColumnWidths(makeTable(0), 468, state)
      .reduce((sum, width) => sum + width, 0)).toBeCloseTo(468, 6);
    // A Word-saved 468pt grid stays at the text band even when its cells
    // inherit the same 5.4pt margins.
    expect(resolveColumnWidths(makeTable(5.4, [236.5, 231.5]), 468, state)
      .reduce((sum, width) => sum + width, 0)).toBeCloseTo(468, 6);
    const nestedState = {
      ...state,
      storyContext: {
        story: 'body',
        containers: [{ kind: 'tableCell' }],
        lineNumberingEligible: false,
      },
    } as ColumnState;
    expect(resolveColumnWidths(makeTable(5.4), 468, nestedState)
      .reduce((sum, width) => sum + width, 0)).toBeCloseTo(468, 6);
  });

  it('keeps forced noWrap content and outer cell margins in separate AutoFit bands', () => {
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu';
    const long = { ...cell([paragraph([textRun(words)]) as CellElement]),
      noWrap: true, marginLeft: 5.4, marginRight: 5.4 };
    const ordinary = { ...cell([paragraph([textRun('other')]) as CellElement]),
      marginLeft: 5.4, marginRight: 5.4 };
    const state = columnState(measuringContext());
    const widths = resolveColumnWidths(table([row([long, ordinary])], [105.4, 105.4]), 200, state);
    const reversed = resolveColumnWidths(table([row([ordinary, long])], [105.4, 105.4]), 200, state);

    // The real paragraph probe measures 330pt and 25pt of text. The Word
    // two-cell forced-fit control scales them inside 200pt, then distributes
    // the 10.8pt outer margin allowance according to the opposing text width.
    const expectedNoWrap = (200 * 330 + 10.8 * 25) / 355;
    expect(widths[0]).toBeCloseTo(expectedNoWrap, 6);
    expect(widths[1]).toBeCloseTo(210.8 - expectedNoWrap, 6);
    expect(reversed[0]).toBeCloseTo(widths[1]!, 6);
    expect(reversed[1]).toBeCloseTo(widths[0]!, 6);
  });

  it('shares the outer margins in a mode-15 forced fit without widening the ceiling', () => {
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu';
    const long = { ...cell([paragraph([textRun(words)]) as CellElement]),
      noWrap: true, marginLeft: 5.4, marginRight: 5.4 };
    const ordinary = { ...cell([paragraph([textRun('other')]) as CellElement]),
      marginLeft: 5.4, marginRight: 5.4 };
    const base = columnState(measuringContext());
    const pageStory = (compatibilityMode: number) => ({
      ...base,
      layoutSettings: {
        ...base.layoutSettings,
        compat: compatProfile({ compatibilityMode }),
      },
      storyContext: { story: 'body', containers: [], lineNumberingEligible: false },
    } as ColumnState);
    const widths = (mode: number) =>
      resolveColumnWidths(table([row([long, ordinary])], [105.4, 105.4]), 200, pageStory(mode));

    // WORD_AUTOFIT_LEADING_INDENT_BAND: mode 14 hangs the 10.8pt outer margins
    // outside the 200pt band; mode 15 keeps the table at 200pt but still
    // distributes those margins by the opposing content width (330pt, 25pt).
    const m14 = widths(14);
    const m15 = widths(15);
    expect(m14[0]).toBeCloseTo((200 * 330 + 10.8 * 25) / 355, 6);
    expect(m14[0]! + m14[1]!).toBeCloseTo(210.8, 6);
    expect(m15[0]).toBeCloseTo((189.2 * 330 + 10.8 * 25) / 355, 6);
    expect(m15[0]! + m15[1]!).toBeCloseTo(200, 6);
  });

  it('excludes first-line indent from the noWrap width request', () => {
    const first = (text: string, indentFirst: number): DocTableCell => ({
      ...cell([paragraph([textRun(text)], { indentFirst }) as CellElement]),
      noWrap: true,
      widthPct: 1750,
    });
    const makeTable = (text: string, indentFirst: number) => ({
      ...table([row([first(text, indentFirst), cell([paragraph([textRun('Other')]) as CellElement])])], [70, 130]),
      widthPct: 5000,
    });
    const state = columnState(measuringContext());
    expect(resolveColumnWidths(makeTable('City or Town', 20), 200, state)).toEqual([70, 130]);
    expect(resolveColumnWidths(makeTable('City or Town Name', 20), 200, state)[0]).toBeGreaterThan(70);
  });

  it('retains numbering-marker intrinsic width on an otherwise empty cell paragraph', () => {
    const source = paragraph([], {
      numbering: { numId: 1, level: 0 } as DocParagraph['numbering'],
    });
    const measured: DocParagraph[] = [];
    expect(measureTableCellIntrinsicWidths(
      cell([source as CellElement]),
      { left: 5.4, right: 5.4 },
      {
        paragraph: (value) => {
          measured.push(value as DocParagraph);
          return { minWidthPt: 15.8, maxWidthPt: 15.8 };
        },
        nestedTable: () => ({ minWidthPt: 0, maxWidthPt: 0 }),
      },
    )).toEqual({ minWidthPt: 26.6, maxWidthPt: 26.6, horizontalInsetPt: 10.8 });
    expect(measured).toEqual([source]);
  });

  it('keeps empty paragraph indents out of the AutoFit column solver', () => {
    const withMargins = (source: DocParagraph): DocTableCell => ({
      ...cell([source as CellElement]),
      marginLeft: 5.4,
      marginRight: 5.4,
    });
    const source = table([row([
      withMargins(paragraph([], { indentRight: 10.8 })),
      withMargins(paragraph([], { indentLeft: 10.8 })),
      withMargins(paragraph([], { indentFirst: 10.8 })),
      withMargins(paragraph([], { indentFirst: -10.8, bidi: true })),
      withMargins(paragraph([textRun('X')], { indentRight: 10.8 })),
    ])], [12.8, 12.8, 12.8, 12.8, 12.8]);

    expect(resolveColumnWidths(source, 200, columnState(measuringContext())))
      .toEqual([10.8, 10.8, 10.8, 10.8, 26.6]);
  });

  it('uses visible sibling paragraphs without charging an empty paragraph indent', () => {
    const source = table([row([{
      ...cell([
        paragraph([], { indentLeft: 36, indentRight: 36 }) as CellElement,
        paragraph([textRun('XX')]) as CellElement,
      ]),
      marginLeft: 5.4,
      marginRight: 5.4,
    }])], [12.8]);

    expect(resolveColumnWidths(source, 200, columnState(measuringContext())))
      .toEqual([20.8]);
  });

  it('retains whitespace and non-breaking-space controls in AutoFit width', () => {
    const withMargins = (text: string): DocTableCell => ({
      ...cell([paragraph([textRun(text)]) as CellElement]),
      marginLeft: 5.4,
      marginRight: 5.4,
    });
    const source = table([row([
      withMargins(' '),
      withMargins('\u00a0'),
    ])], [0, 0]);

    expect(resolveColumnWidths(source, 200, columnState(measuringContext())))
      .toEqual([15.8, 15.8]);
  });

  it('includes the character-grid pitch in minimum content width', () => {
    const source = paragraph([textRun('漢字')]);

    expect(measureParagraphIntrinsicWidths(
      source,
      intrinsicContext({ characterGrid: { active: true, kind: 'linesAndChars', pitchPt: 12, deltaPt: 2 } }),
      200,
      { context: measuringContext(), fontFamilyClasses: {} },
      {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: true,
      },
    )).toEqual({ minWidthPt: 7, maxWidthPt: 14 });
  });

  it('takes a whole ruby cell, its widening included, as one minimum-width atom', () => {
    // WORD_RUBY_ALIGN_PLACEMENT: the base 漢字 (two runs, 5pt per character)
    // is one indivisible cell, which a centred seven-letter guide widens.
    const align = { status: 'valid', raw: 'center', value: 'center' };
    const missing = { status: 'missing', raw: null, value: null };
    const ruby = { text: 'かきくけこさし', fontSizePt: 5, hpsRaisePt: 9 };
    const source = paragraph([
      textRun('前'),
      { ...textRun('漢'), ruby, typographyInput: { ruby: { align, baseFontSizePt: missing, raisePt: missing, language: missing, guideRuns: [] } } },
      { ...textRun('字'), rubyBaseContinuation: true },
      textRun('後'),
    ] as unknown as DocParagraph['runs']);
    const context = measuringContext();
    const widths = (runs: DocParagraph['runs']) => measureParagraphIntrinsicWidths(
      { ...source, runs },
      intrinsicContext({}),
      200,
      { context, fontFamilyClasses: {} },
      {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb', documentHasEastAsianText: true,
        layoutServices: createLayoutServices(model([]), { measureContext: context }),
      },
    );
    // The stub measures 5pt per letter at any size: the 35pt guide widens
    // the 10pt base, and 後 stays outside the cell.
    expect(widths(source.runs)).toEqual({ minWidthPt: 35, maxWidthPt: 45 });
    // Without the ruby the same characters break one by one.
    expect(widths([textRun('前'), textRun('漢'), textRun('字'), textRun('後')])).toEqual({ minWidthPt: 5, maxWidthPt: 20 });
  });

  it('works out no line box for the lines a manual break ends', () => {
    // Widths alone are read of these lines, however high their break is.
    const lineBreak = { type: 'break', breakType: 'line' };
    const texts: string[] = [];
    const context = measuringContext((text) => { texts.push(text); return [...text].length * 5; });
    const widths = measureParagraphIntrinsicWidths(
      paragraph([lineBreak, textRun('AB'), lineBreak, lineBreak, textRun('CDE')] as unknown as DocParagraph['runs']),
      intrinsicContext({}),
      200,
      { context, fontFamilyClasses: {} },
      {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb', documentHasEastAsianText: false,
        layoutServices: createLayoutServices(model([]), { measureContext: context }),
      },
    );
    expect(widths).toEqual({ minWidthPt: 15, maxWidthPt: 15 });
    // The character that stands for the break ('x') is never measured.
    expect(texts).toContain('AB');
    expect(texts).not.toContain('x');
  });

  it('does not merge runs with different character-grid participation', () => {
    const source = paragraph([
      { ...textRun('漢'), snapToGrid: true },
      { ...textRun('字'), snapToGrid: false },
    ] as DocParagraph['runs']);

    expect(measureParagraphIntrinsicWidths(
      source,
      intrinsicContext({ characterGrid: { active: true, kind: 'linesAndChars', pitchPt: 12, deltaPt: 2 } }),
      200,
      { context: measuringContext(), fontFamilyClasses: {} },
      {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: true,
      },
    )).toEqual({ minWidthPt: 7, maxWidthPt: 12 });
  });

  it('uses the balanced space cells and SBCS grid delta for intrinsic width', () => {
    const source = paragraph([textRun('AB  ')]);
    const context = measuringContext((text) => [...text].reduce(
      (sum, character) => sum + (character === ' ' ? 3 : character === '一' ? 10 : 5),
      0,
    ));

    expect(measureParagraphIntrinsicWidths(
      source,
      intrinsicContext({
        characterGrid: {
          active: true,
          kind: 'linesAndChars',
          pitchPt: 3,
          deltaPt: -2,
        },
      }),
      200,
      { context, fontFamilyClasses: {} },
      {
        pageIndex: 0,
        totalPages: 1,
        pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: true,
        compat: compatProfile({ balanceSingleByteDoubleByteWidth: true }),
        layoutServices: createLayoutServices(model([]), { measureContext: context }),
      },
    )).toEqual({
      // The breakable trailing-space sequence is excluded from the minimum;
      // the unbroken maximum retains both balanced half-width cells.
      minWidthPt: 8,
      maxWidthPt: 16,
    });
  });

  it('uses per-grapheme whole-cell allocation for snapToChars intrinsic widths', () => {
    const source = paragraph([textRun('漢字')]);

    expect(measureParagraphIntrinsicWidths(
      source,
      intrinsicContext({
        characterGrid: {
          active: true,
          kind: 'snapToChars',
          pitchPt: 4,
          deltaPt: -6,
        },
      }),
      200,
      { context: measuringContext(), fontFamilyClasses: {} },
      {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: true,
      },
    )).toEqual({ minWidthPt: 8, maxWidthPt: 16 });
  });

  it('keeps Latin and East-Asian snapToChars allocation blocks distinct', () => {
    const source = paragraph([textRun('A漢')]);

    expect(measureParagraphIntrinsicWidths(
      source,
      intrinsicContext({
        characterGrid: {
          active: true,
          kind: 'snapToChars',
          pitchPt: 4,
          deltaPt: -6,
        },
      }),
      200,
      { context: measuringContext(), fontFamilyClasses: {} },
      {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: true,
      },
    )).toEqual({ minWidthPt: 8, maxWidthPt: 16 });
  });

  it('keeps adjacent tate-chu-yoko runs as separate one-em cells', () => {
    const source = paragraph([
      { ...textRun('12'), eastAsianVert: true },
      { ...textRun('34'), eastAsianVert: true },
    ] as DocParagraph['runs']);

    expect(measureParagraphIntrinsicWidths(
      source,
      intrinsicContext(),
      200,
      { context: measuringContext(), fontFamilyClasses: {} },
      {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'vertical-rl',
        documentHasEastAsianText: true, verticalCJK: true,
      },
    )).toEqual({ minWidthPt: 20, maxWidthPt: 20 });
  });

  it('keeps an inline image as a minimum-content atom', () => {
    const source = table([row([cell([paragraph([{
      type: 'image', imagePath: 'word/media/image.png', mimeType: 'image/png',
      widthPt: 80, heightPt: 10, anchor: false,
    }]) as CellElement])])], [0]);

    expect(resolveColumnWidths(source, 200, columnState(measuringContext()))).toEqual([80]);
  });

  it('uses structural math metadata for minimum and maximum content width', () => {
    const resourceKey = 'math:body:0.0.0:inline';
    const run = {
      type: 'math', display: false, fontSize: 10, resourceKey,
      nodes: [{ kind: 'run', text: 'x', style: 'italic' }],
    } as unknown as DocParagraph['runs'][number];
    const source = table([row([cell([paragraph([run]) as CellElement])])], [0]);
    const ctx = measuringContext();
    const base = createLayoutServices(model([]), { measureContext: ctx });
    const services = Object.freeze({
      ...base,
      math: Object.freeze({
        fingerprint: 'table-intrinsic-math',
        resolve: (key: string) => ({
          resourceKey: key, widthEm: 5, ascentEm: 0.8, descentEm: 0.2, diagnostics: [],
        }),
      }),
    });

    expect(resolveColumnWidths(source, 200, columnState(ctx, services))).toEqual([50]);
  });

  it('keeps a left-tab leader and the text glued to the tab in minimum content width', () => {
    const source = table([row([cell([paragraph([textRun('\tX')], {
      tabStops: [{ pos: 60, alignment: 'left', leader: 'dot' }],
    }) as CellElement])])], [0]);

    // WORD_TAB_GLUED_TO_FOLLOWING_TEXT: no break between the tab and X, so the
    // minimum holds the 60 pt stop and the 5 pt glyph on one line.
    expect(resolveColumnWidths(source, 200, columnState(measuringContext()))).toEqual([65]);
  });

  const mode15 = (state: ColumnState): ColumnState => ({
    ...state, layoutSettings: { ...state.layoutSettings, compat: compatProfile({ compatibilityMode: 15 }) },
  }) as ColumnState;

  it.each([
    // [text, mode 15, before it]: a stop at 60, 5pt per letter.
    ['AB\tCD', {}, 60, 60], // gap 50 + CD
    ['ABCDEFGH\tCD', {}, 40, 40], // the word; gap 20 + CD = 30
    ['AB\t CD', {}, 50, 50], // the gap alone
    ['AB\t\tCD', { tabStops: [{ pos: 30, alignment: 'left', leader: 'none' }, { pos: 60, alignment: 'left', leader: 'none' }] }, 40, 40],
    ['\tCD', { tabStops: [{ pos: 60, alignment: 'right', leader: 'none' }] }, 60, 60],
    ['AB\tCD', { indentRight: 20 }, 80, 80],
    ['AB CDEFGHIJ', { indentLeft: 20, indentFirst: -10 }, 60, 50],
    ['ABCDEFGH IJ', { indentFirst: 20 }, 60, 40],
    ['AB\tCD', { indentLeft: 30, indentFirst: -20 }, 50, 40], // gap to the indent
    // Text that stands out to the left of the cell takes no room there.
    ['ABCDEFGHIJ', { indentLeft: -15 }, 35, 35],
    ['ABCDEFGHIJ', { indentLeft: -15, indentRight: -15 }, 35, 20],
    ['ABCDEFGH IJKLMN', { indentLeft: 10, indentFirst: -30 }, 40, 20],
    ['AB\tCDEFGH', { indentLeft: 10, indentFirst: -30, tabStops: [] }, 60, 36],
  ] as const)('asks for the furthest unit of %j %j', (text, overrides, in15, before) => {
    const source = table([row([cell([paragraph([textRun(text)], {
      tabStops: [{ pos: 60, alignment: 'left', leader: 'none' }], ...overrides,
    } as never) as CellElement])])], [0]);
    const rtl = table([row([cell([paragraph([{ ...textRun(text), rtl: true } as DocParagraph['runs'][number]], {
      tabStops: [{ pos: 60, alignment: 'left', leader: 'none' }], bidi: true, ...overrides,
    } as never) as CellElement])])], [0]);
    for (const [state, expected] of [[mode15(columnState(measuringContext())), in15], [columnState(measuringContext()), before]] as const) {
      expect(resolveColumnWidths(source, 400, state)).toEqual([expected]);
      expect(resolveColumnWidths(rtl, 400, state)).toEqual([expected]);
    }
  });

  it.each([
    { alignment: 'left', bidi: false, rtlRun: false, minimum: 125 },
    { alignment: 'start', bidi: false, rtlRun: false, minimum: 125 },
    { alignment: 'left', bidi: true, rtlRun: true, minimum: 125 },
    { alignment: 'start', bidi: true, rtlRun: true, minimum: 125 },
    { alignment: 'left', bidi: true, rtlRun: false, minimum: 125 },
    { alignment: 'start', bidi: true, rtlRun: false, minimum: 125 },
  ] as const)('gives a leading $alignment stop (bidi $bidi, rtl run $rtlRun) a $minimum pt minimum', ({ alignment, bidi, rtlRun, minimum }) => {
    // \tX then a 25-character word: the stop (60) and the glued X (5), or the
    // 125 pt word alone on the next line.
    const run = { ...textRun(`\tX ${'w'.repeat(25)}`), ...(rtlRun ? { rtl: true } : {}) } as DocParagraph['runs'][number];
    const source = table([row([cell([paragraph([run], {
      tabStops: [{ pos: 60, alignment, leader: 'none' }], bidi,
    }) as CellElement])])], [0]);

    expect(resolveColumnWidths(source, 400, columnState(measuringContext()))).toEqual([minimum]);
  });

  it('adds the gap of a tab to the whole word after it, whatever its formats', () => {
    const widthWith = (second: DocParagraph['runs'][number]) => resolveColumnWidths(
      table([row([cell([paragraph([textRun('\tAB'), second], {
        tabStops: [{ pos: 60, alignment: 'left', leader: 'none' }],
      }) as CellElement])])], [0]), 400, columnState(measuringContext()));
    expect(widthWith({ ...textRun('CDEF'), bold: true } as DocParagraph['runs'][number])).toEqual([90]);
    expect(widthWith({ ...textRun('CDEF'), color: 'FF0000' } as DocParagraph['runs'][number])).toEqual([90]);
    expect(resolveColumnWidths(table([row([cell([paragraph([textRun('\tABCDEF')], {
      tabStops: [{ pos: 60, alignment: 'left', leader: 'none' }],
    }) as CellElement])])], [0]), 400, columnState(measuringContext()))).toEqual([90]);

    // Only the first word after the tab counts (60 + 15).
    const later = table([row([cell([paragraph([textRun('\tABC de-f')], {
      tabStops: [{ pos: 60, alignment: 'left', leader: 'none' }],
    }) as CellElement])])], [0]);
    expect(resolveColumnWidths(later, 400, columnState(measuringContext()))).toEqual([75]);
  });

  it('uses following content when resolving a right-tab maximum', () => {
    const tabbed = cell([paragraph([textRun('\tX')], {
      tabStops: [{ pos: 60, alignment: 'right', leader: 'none' }],
    }) as CellElement]);
    const source = table([row([tabbed, cell([])])], [0, 100]);

    expect(resolveColumnWidths(source, 100, columnState(measuringContext()))).toEqual([60, 40]);
  });

  it('includes retained numbering-marker geometry and paragraph indents', () => {
    const numbered = paragraph([textRun('X')], {
      indentLeft: 18,
      indentFirst: -9,
      numbering: {
        numId: 1, level: 0, format: 'decimal', text: '12345.',
        indentLeft: 18, tab: 18, suff: 'tab', jc: 'left',
      } as NonNullable<DocParagraph['numbering']>,
    });
    const source = table([row([cell([numbered as CellElement])])], [0]);

    // The six-glyph marker overruns the 9pt hanging area, so the suffix tab
    // advances the body to the next 36pt default stop: 72 + 5 = 77pt from the
    // margin. Before mode 15 the least width counts the 30pt marker and its
    // tab from the start of the marker: 9 + 36 + 5 = 50pt.
    expect(resolveColumnWidths(source, 200, columnState(measuringContext()))).toEqual([50]);
    expect(resolveColumnWidths(source, 200, mode15(columnState(measuringContext())))).toEqual([77]);
  });

  it('measures a tab constraint from the start of the line that owns it', () => {
    // left = hanging = 36: the "1." marker (10pt) sits at the margin and a
    // nothing suffix starts the first-line body at 10pt (§17.9.28). The tab
    // starts at 40pt, so its gap to the 90pt stop is 50pt and y asks for 55pt
    // from the start of its line: 0 before mode 15, the 36pt indent in it.
    const numbered = paragraph([textRun('xxxxxx\ty')], {
      indentLeft: 36,
      indentFirst: -36,
      tabStops: [{ pos: 90, alignment: 'left', leader: 'none' }],
      numbering: {
        numId: 1, level: 0, format: 'decimal', text: '1.',
        indentLeft: 36, tab: 36, suff: 'nothing', jc: 'left',
      } as NonNullable<DocParagraph['numbering']>,
    });
    const source = table([row([cell([numbered as CellElement])])], [0]);

    expect(resolveColumnWidths(source, 400, columnState(measuringContext()))).toEqual([55]);
    expect(resolveColumnWidths(source, 400, mode15(columnState(measuringContext())))).toEqual([91]);
  });

  it.each(['nothing', 'space'] as const)(
    'keeps a right-to-left %s-suffix marker and body inside the AutoFit cell',
    (suff) => {
      // The right-to-left mirror of the case above: start = hanging = 36.
      const run = { ...textRun('\u05d0\u05d1\u05d2\u05d3\u05d4\u05d5\u05d6\u05d7\t\u05d8'), rtl: true };
      const numbered = paragraph([run as DocParagraph['runs'][number]], {
        bidi: true,
        indentLeft: 36,
        indentFirst: -36,
        tabStops: [{ pos: 90, alignment: 'left', leader: 'none' }],
        numbering: {
          numId: 1, level: 0, format: 'decimal', text: '1.',
          indentLeft: 36, tab: 36, suff, jc: 'left',
        } as NonNullable<DocParagraph['numbering']>,
      });
      const document = model([table([row([cell([numbered as CellElement])])], [0], 'autofit') as BodyElement]);
      const layout = layoutDocument(
        document,
        createLayoutServices(document, { measureContext: measuringContext() }),
        { currentDateMs: 0 },
      );
      const retained = layout.pages[0]?.layers.body.find((node) => node.kind === 'table');
      if (!retained || retained.kind !== 'table') throw new Error('Expected retained table');
      const block = retained.rows[0]?.cells[0]?.blocks[0]?.layout;
      if (!block || block.kind !== 'paragraph') throw new Error('Expected retained paragraph');
      const line = block.lines[0]!;
      const marker = line.placements.find((placement) => 'role' in placement
        && placement.role === 'numbering-marker')!;
      const cellWidthPt = retained.columnWidthsPt[0]!;
      expect(line.bounds.xPt).toBeGreaterThanOrEqual(0);
      expect(line.bounds.xPt + line.bounds.widthPt).toBeLessThanOrEqual(cellWidthPt);
      expect(marker.bounds!.xPt + marker.bounds!.widthPt).toBeLessThanOrEqual(cellWidthPt);
      // WORD_NUMBERING_HANGING_REGION_SUFFIX_BODY: the body follows the marker.
      const bodyRightPt = Math.max(...line.placements
        .filter((placement) => placement !== marker && placement.kind === 'text')
        .map((placement) => placement.bounds!.xPt + placement.bounds!.widthPt));
      expect(marker.bounds!.xPt - bodyRightPt).toBeCloseTo(suff === 'space' ? 5 : 0, 6);
    },
  );

  it.each([
    ['nothing', 0, 10],
    ['space', 0, 10],
    // left = hanging: the body enters the hanging region after the marker.
    ['nothing', 36, 10],
    ['space', 36, 15],
  ] as const)('keeps a %s-suffix cell body (left %dpt) inside the cell at %dpt', (suff, left, bodyX) => {
    // A zero-margin cell, hanging 36 and a 10pt marker: with left 0 the marker
    // sits outside the cell as on main, but the body never precedes the
    // paragraph frame edge (numbering-marker.ts).
    const numbered = paragraph([textRun('word')], {
      indentLeft: left,
      indentFirst: -36,
      numbering: {
        numId: 1, level: 0, format: 'decimal', text: '1.',
        indentLeft: left, tab: 36, suff, jc: 'left',
      } as NonNullable<DocParagraph['numbering']>,
    });
    const document = model([table([row([cell([numbered as CellElement])])], [150], 'fixed') as BodyElement]);
    const layout = layoutDocument(
      document,
      createLayoutServices(document, { measureContext: measuringContext() }),
      { currentDateMs: 0 },
    );
    const retained = layout.pages[0]?.layers.body.find((node) => node.kind === 'table');
    if (!retained || retained.kind !== 'table') throw new Error('Expected retained table');
    const block = retained.rows[0]?.cells[0]?.blocks[0]?.layout;
    if (!block || block.kind !== 'paragraph') throw new Error('Expected retained paragraph');
    const body = block.lines[0]!.placements.find((placement) => placement.kind === 'text'
      && placement.role !== 'numbering-marker');
    expect(body?.bounds?.xPt).toBe(left === 0 ? 0 : bodyX);
  });

  it('uses a fixed nested table as an outer minimum-content atom', () => {
    const nested = table([row([cell([])])], [80], 'fixed');
    const source = table([row([cell([nested as CellElement])])], [0]);

    expect(resolveColumnWidths(source, 200, columnState(measuringContext()))).toEqual([80]);
  });

  it('does not shrink a fixed nested table to its containing cell width', () => {
    const nested = table([
      row([cell([]), cell([])]),
    ], [60, 60], 'fixed');
    const outer = table([
      row([cell([nested as CellElement])]),
    ], [100], 'fixed');
    const document = model([outer as BodyElement]);
    const layout = layoutDocument(
      document,
      createLayoutServices(document, { measureContext: measuringContext() }),
      { currentDateMs: 0 },
    );
    const retainedOuter = layout.pages[0]?.layers.body.find((node) => node.kind === 'table');
    if (!retainedOuter || retainedOuter.kind !== 'table') {
      throw new Error('Expected outer retained table');
    }
    const retainedNested = retainedOuter.rows[0]?.cells[0]?.blocks[0]?.layout;
    if (!retainedNested || retainedNested.kind !== 'table') {
      throw new Error('Expected nested retained table');
    }

    // ECMA-376 §17.18.87 fixed layout resolves tblGrid/tcW against an authored
    // tblW; the containing cell is not an implicit preferred table width.
    // Word therefore permits a fixed nested table to overflow its cell.
    expect(retainedNested.columnWidthsPt).toEqual([60, 60]);
    expect(retainedNested.flowBounds.widthPt).toBe(120);
  });

  it.each([undefined, 0, 8, 10, 12])('uses threshold %s in AutoFit intrinsic widths', (kerning) => {
    const ctx = measuringContext((text) => [...text].length * 10
      - (ctx.fontKerning === 'normal' && text.includes('AV') ? 2 : 0));
    const run = { ...textRun('AV'), kerning };
    const source = paragraph([run]);
    const services = createLayoutServices(model([]), { measureContext: ctx });
    const widths = measureParagraphIntrinsicWidths(source, intrinsicContext(), 200,
      { context: ctx, fontFamilyClasses: {} },
      { pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: false, layoutServices: services,
        compat: compatProfile({ enableOpenTypeFeatures: true, compatibilityMode: 15 }) });
    expect(widths).toEqual(kerning === 8 || kerning === 10
      ? { minWidthPt: 18, maxWidthPt: 18 } : { minWidthPt: 20, maxWidthPt: 20 });
  });

  it('shapes identical formatting across a run seam as one proportional atom', () => {
    const ctx = measuringContext((text) => text === 'AV' ? 15 : [...text].length * 10);
    const source = table([row([cell([
      paragraph([textRun('A'), textRun('V')]) as CellElement,
    ])])], [0]);

    expect(resolveColumnWidths(source, 200, columnState(ctx))).toEqual([15]);
  });

  it.each([
    { parts: ['T', ' i'], kerning: 8, min: 10, max: 20 },
    { parts: ['T ', 'i'], kerning: 8, min: 10, max: 20 },
    { parts: ['T', ' ', 'i'], kerning: 8, min: 10, max: 20 },
    { parts: ['A', 'T', ' i'], kerning: 8, min: 18, max: 28 },
    { parts: ['T', ' iT', ' i'], kerning: 8, min: 11, max: 40 },
    { parts: [' ', 'T', ' i', ' '], kerning: 8, min: 10, max: 40 },
    { parts: ['T', ' i'], kerning: 10, min: 10, max: 20 },
    { parts: ['T', ' i'], kerning: 10.5, min: 10, max: 21 },
    { parts: ['T', ' i'], kerning: 0, min: 10, max: 21 },
  ])('measures trimmed atoms independently of run splits: $parts / kern=$kerning', ({ parts, kerning, min, max }) => {
    // Independent pair-sensitive metrics expose both the removed T-space pair
    // and the AT pair inside an unbreakable atom; no font installation needed.
    const ctx = measuringContext((text) => [...text].reduce((sum, c) => sum + (c === 'i' ? 1 : 10), 0)
      - (ctx.fontKerning === 'normal'
        ? (text.match(/T /gu)?.length ?? 0) + 2 * (text.match(/AT/gu)?.length ?? 0) : 0));
    const services = createLayoutServices(model([]), { measureContext: ctx });
    const widths = (texts: string[]) => measureParagraphIntrinsicWidths(
      paragraph(texts.map((text) => ({ ...textRun(text), kerning }))),
      intrinsicContext(), 200, { context: ctx, fontFamilyClasses: {} },
      { pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: false, compat: compatProfile({ compatibilityMode: 15 }), layoutServices: services },
    );
    expect(widths([parts.join('')])).toEqual({ minWidthPt: min, maxWidthPt: max });
    expect(widths(parts)).toEqual({ minWidthPt: min, maxWidthPt: max });
  });

  it.each(['font', 'formatting', 'threshold'])('retains a real %s boundary before a source-run space', (boundary) => {
    const ctx = measuringContext((text) => [...text].reduce((sum, c) => sum + (c === 'i' ? 1 : 10), 0)
      - (ctx.fontKerning === 'normal' && text.includes('T ') ? 1 : 0));
    const services = createLayoutServices(model([]), { measureContext: ctx });
    const runs = [
      { ...textRun('T'), kerning: 8 },
      { ...textRun(' i'), kerning: 8,
        ...(boundary === 'font' ? { fontFamily: 'sans-serif' }
          : boundary === 'formatting' ? { bold: true } : { kerning: 10.5 }) },
    ];
    expect(measureParagraphIntrinsicWidths(paragraph(runs), intrinsicContext(), 200,
      { context: ctx, fontFamilyClasses: {} },
      { pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: false, compat: compatProfile({ compatibilityMode: 15 }), layoutServices: services },
    )).toEqual({ minWidthPt: 10, maxWidthPt: 21 });
  });

  it('removes separator context from a minimum atom when scoped-font ownership prevents merging', () => {
    const ctx = measuringContext();
    const base = createLayoutServices(model([]), { measureContext: ctx });
    // Use the real scope classifier: even excluded Latin ranges retain their
    // separate full-run contexts and cannot be merged across source runs.
    const services = Object.freeze({ ...base, text: createTextLayoutService({
      fonts: createFontResolver([
        { requestedFamily: 'Scoped Face', resolvedFamily: 'Arabic Substitute',
          source: 'substitute', script: 'arabic' },
      ], { scriptScopedFamilies: { 'scoped face': {
        script: 'arabic', substituteFamilies: ['Arabic Substitute'],
      } } }),
      measurer: { fingerprint: 'intrinsic-scoped-space', measure: (request) => ({
        advancePt: [...request.text].reduce((sum, c) => sum + (c === 'i' ? 1 : 10), 0)
          - (request.kerning && request.text.includes('T ') ? 1 : 0),
        ascentPt: 8, descentPt: 2,
      }) },
    }) });
    const widths = (texts: string[]) => measureParagraphIntrinsicWidths(
      paragraph(texts.map((text) => ({ ...textRun(text), kerning: 8, fontFamily: 'Scoped Face' }))),
      intrinsicContext(), 200, { context: ctx, fontFamilyClasses: {} },
      { pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: false, compat: compatProfile({ compatibilityMode: 15 }), layoutServices: services },
    );
    expect(widths(['T i'])).toEqual({ minWidthPt: 10, maxWidthPt: 20 });
    expect(widths(['T', ' i'])).toEqual({ minWidthPt: 10, maxWidthPt: 20 });
  });

  it('keeps the cell of every punctuation mark across compatible run seams', () => {
    const ctx = measuringContext();
    const services = createLayoutServices(model([]), { measureContext: ctx });
    const source = paragraph([textRun('甲、'), textRun('乙。')]);
    const widths = (verticalFrameLines?: 'rotated') => measureParagraphIntrinsicWidths(
      source,
      intrinsicContext(),
      200,
      { context: ctx, fontFamilyClasses: {} },
      {
        pageIndex: 0,
        totalPages: 1,
        pageWritingMode: 'horizontal-tb',
        verticalFrameLines,
        documentHasEastAsianText: true,
        characterSpacingControl: 'compressPunctuation',
        layoutServices: services,
      },
    );

    // A mark keeps its cell in an AutoFit column (WORD_LINE_END_PUNCTUATION_OVERHANG),
    // on vertical lines too.
    expect(widths('rotated')).toEqual({ minWidthPt: 10, maxWidthPt: 20 });
    expect(widths()).toEqual({ minWidthPt: 10, maxWidthPt: 20 });
  });

  it('keeps a Latin word whole with the East Asian marks bound to it', () => {
    const ctx = measuringContext();
    const services = createLayoutServices(model([]), { measureContext: ctx });
    const optionalHyphen = { ...textRun(''), optionalHyphen: true } as never;
    let hint: 'eastAsia' | undefined;
    const least = (...texts: string[]) => measureParagraphIntrinsicWidths(
      paragraph(texts.map((text) => text === '\u00ad' ? optionalHyphen : { ...textRun(text), fontHint: hint } as never)),
      intrinsicContext(),
      500,
      { context: ctx, fontFamilyClasses: {} },
      {
        pageIndex: 0,
        totalPages: 1,
        pageWritingMode: 'horizontal-tb',
        documentHasEastAsianText: true,
        layoutServices: services,
      },
    ).minWidthPt / 5;

    // In characters, each 5pt wide here.
    expect([least('甲乙1234、丙'), least('Overview。丙'), least('甲（12）丙'), least('￥1000、丙')]).toEqual([5, 9, 4, 6]);
    expect([least('甲乙12', '、丙'), least('甲乙1', '2、丙'), least('AB、CD')]).toEqual([3, 3, 3]);
    // A hyphen, and East Asian text beside the word, divide it as without a mark.
    expect([least('甲乙12-34、丙'), least('甲乙1234丙')]).toEqual([3, 4]);
    // Symbols are letters of a word, unless w:hint gives them the East Asian font.
    expect([least('○○○○、丙'), least('AB○○'), least('αβγ')]).toEqual([5, 4, 3]);
    hint = 'eastAsia';
    // Hinted letters stay a word where no East Asian language is known.
    expect([least('○○○○、丙'), least('AB○○'), least('αβγ'), least('甲乙1234、丙'), least('①②③④')]).toEqual([2, 2, 3, 5, 1]);
    hint = undefined;
    expect([least('\u{20bb7}\u{20bb7}\u{20bb7}'), least('AB\u{20bb7}')]).toEqual([1, 2]);
    // The part before an optional hyphen shows the hyphen.
    expect([least('甲乙Overall', '\u00ad', 'view'), least('甲乙Overall', '\u00ad', 'view、丙')]).toEqual([8, 8]);
  });

  it('does not acquire content widths for fixed-layout columns', () => {
    const measured: string[] = [];
    const ctx = measuringContext((text) => {
      measured.push(text);
      return [...text].length * 5;
    });
    const source = table([row([cell([
      paragraph([textRun('fixed-only')]) as CellElement,
    ])])], [80], 'fixed');

    expect(resolveColumnWidths(source, 200, columnState(ctx))).toEqual([80]);
    expect(measured).toEqual([]);
  });
});

describe('table retained marker acquisition', () => {
  it('acquires numbering marker glyph geometry once', () => {
    const marker = '12345.';
    const numbered = paragraph([textRun('X')], {
      indentLeft: 18,
      indentFirst: -9,
      numbering: {
        numId: 1, level: 0, format: 'decimal', text: marker,
        indentLeft: 18, tab: 18, suff: 'tab', jc: 'left',
      } as NonNullable<DocParagraph['numbering']>,
    });
    const source = table([row([cell([numbered as CellElement])])], [100], 'fixed');
    const document = model([source as BodyElement]);
    const base = createLayoutServices(document, { measureContext: measuringContext() });
    let markerShapes = 0;
    const text: TextLayoutService = Object.freeze({
      fingerprint: base.text.fingerprint,
      localMetrics: base.text.localMetrics,
      resolve: (request: Parameters<TextLayoutService['resolve']>[0]) => base.text.resolve(request),
      shape: (request: Parameters<TextLayoutService['shape']>[0]) => {
        if (request.text === marker && request.clusterGeometry !== false) markerShapes += 1;
        return base.text.shape(request);
      },
    });

    layoutDocument(document, Object.freeze({ ...base, text }));

    expect(markerShapes).toBe(1);
  });
});

describe('page-owned story table width', () => {
  it.each([
    ['header', 'headers'],
    ['footer', 'footers'],
  ] as const)('keeps a negatively indented fixed %s table at its authored page-relative width', (
    story,
    collection,
  ) => {
    const storyTable = {
      ...table([
        row([
          cell([paragraph([textRun('L')]) as CellElement]),
          cell([paragraph([textRun('R')], { alignment: 'center' }) as CellElement]),
        ]),
      ], [150, 60], 'fixed'),
      tblInd: -10,
      widthPt: 210,
    } as DocTable;
    const base = model([paragraph([textRun('body')]) as BodyElement]);
    const document = {
      ...base,
      [collection]: {
        default: { body: [storyTable as BodyElement] },
        first: null,
        even: null,
      },
    } as DocxDocumentModel;

    const layout = layoutDocument(
      document,
      createLayoutServices(document, { measureContext: measuringContext() }),
      { currentDateMs: 0 },
    );
    const retained = layout.pages[0]?.layers[story].find((node) => node.kind === 'table');

    expect(retained).toBeDefined();
    if (retained?.kind !== 'table') return;
    expect(retained.flowBounds).toMatchObject({ xPt: 0, widthPt: 210 });
    expect(retained.columnWidthsPt).toEqual([150, 60]);
    expect(retained.rows[0]?.cells[1]?.flowBounds).toMatchObject({ xPt: 150, widthPt: 60 });
  });

  it('keeps a bidi fixed header table right-aligned while its negative leading indent reaches the page edge', () => {
    const storyTable = {
      ...table([
        row([
          cell([paragraph([]) as CellElement]),
          cell([paragraph([textRun('R')], { alignment: 'center' }) as CellElement]),
        ]),
      ], [150, 60], 'fixed'),
      borders: {
        ...borders,
        bottom: { width: 1, color: '#000000', style: 'single' },
      },
      tblInd: -10,
      widthPt: 210,
      bidiVisual: true,
    } as DocTable;
    const base = model([paragraph([textRun('body')]) as BodyElement]);
    const document = {
      ...base,
      headers: {
        default: { body: [storyTable as BodyElement] },
        first: null,
        even: null,
      },
    } as DocxDocumentModel;

    const layout = layoutDocument(
      document,
      createLayoutServices(document, { measureContext: measuringContext() }),
      { currentDateMs: 0 },
    );
    const retained = layout.pages[0]?.layers.header.find((node) => node.kind === 'table');

    expect(retained).toBeDefined();
    if (retained?.kind !== 'table') return;
    expect(retained.flowBounds).toMatchObject({ xPt: 10, widthPt: 210 });
    expect(retained.columnWidthsPt).toEqual([150, 60]);
    expect(retained.borders.filter((border) => border.edge === 'bottom')).toEqual([
      expect.objectContaining({
        from: { xPt: 10, yPt: expect.any(Number) },
        to: { xPt: 220, yPt: expect.any(Number) },
      }),
    ]);
  });
});
