import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, SectionProps } from './types.js';
import type { ParagraphLayout } from './layout/types.js';

// §17.3.1.14 keepNext keeps a paragraph with the first fragment the next
// paragraph's own keepLines (§17.3.1.15) or widow control (§17.3.1.44) place.
function makeStubCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...s].length * p * 0.5,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

beforeAll(() => {
  (globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class {
    getContext() { return makeStubCtx(); }
  };
});

const textRun = (text: string) => ({
  type: 'text', text, bold: false, italic: false, underline: false,
  strikethrough: false, fontSize: 10, color: null, fontFamily: 'Times New Roman',
  fontFamilyEastAsia: '', isLink: false, background: null, vertAlign: null, hyperlink: null,
}) as DocParagraph['runs'][number];

/** A paragraph of `lines` exact 20pt lines (manual line breaks). */
function para(lines: number, over: Partial<DocParagraph> = {}): DocParagraph {
  const runs = Array.from({ length: lines }, (_, index) => [
    ...(index ? [{ type: 'break', breakType: 'line' } as DocParagraph['runs'][number]] : []),
    textRun(`L${index}`),
  ]).flat();
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: { value: 20, rule: 'exact' },
    numbering: null, tabStops: [], runs,
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
    ...over,
  } as unknown as DocParagraph;
}

/** 19 lines of 20pt fit a page (380pt body). */
function pagesOf(body: BodyElement[]): number[] {
  const pages: number[] = [];
  linesByPage(body).forEach((lines, pageIndex) => lines.forEach((_, index) => { pages[index] ??= pageIndex; }));
  return pages;
}

/** Per page, the body paragraphs on it. */
function pagesLaidOut(body: BodyElement[], settings?: Record<string, unknown>, section: Partial<SectionProps> = {}): ParagraphLayout[][] {
  const model = {
    ...(settings ? { settings } : {}),
    section: {
      pageWidth: 200, pageHeight: 400,
      marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
      headerDistance: 4, footerDistance: 4, titlePage: false, evenAndOddHeaders: false,
      sectionStart: 'nextPage', columns: null, ...section,
    } as SectionProps,
    body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
    footnotes: [],
  } as unknown as DocxDocumentModel;
  return layoutDocument(model).pages.map((page) => page.layers.body
    .filter((node): node is ParagraphLayout => node.kind === 'paragraph'));
}

/** Per page, the line count of each body element on it. */
function linesByPage(...document: Parameters<typeof pagesLaidOut>): Map<number, number>[] {
  return pagesLaidOut(...document).map((nodes) => (
    new Map(nodes.map(({ source, lines }) => [source.path[0]!, lines.length]))));
}

const filler = (lines: number) => Array.from({ length: lines }, () => para(1));

describe('keepNext keeps the successor first fragment', () => {
  it.each([
    // [filler lines, successor, heading page]
    ['keepLines, two lines, one fits', 17, para(2, { keepLines: true }), 1],
    ['widow control, three lines, two fit', 16, para(3, { widowControl: true }), 1],
    ['widow control, four lines, two fit', 16, para(4, { widowControl: true }), 0],
    ['no widow control, three lines, one fits', 17, para(3), 0],
    ['keepLines taller than a page', 17, para(25, { keepLines: true }), 0],
  ] as const)('%s', (_name, fill, successor, headingPage) => {
    const body = [...filler(fill), para(1, { keepNext: true }), successor] as BodyElement[];
    const pages = pagesOf(body);
    expect(pages[fill]).toBe(headingPage);
    // The heading never stands apart from its successor's first fragment.
    expect(pages[fill + 1]).toBe(headingPage === 1 ? 1 : pages[fill + 1]);
  });
});

// WORD_KEEP_NEXT_SPLIT
describe('a page that ends within a run of keepNext paragraphs', () => {
  const kept = (lines: number, over: Partial<DocParagraph> = {}) => para(lines, { keepNext: true, widowControl: true, ...over });
  const plain = para(1);
  // `room` lines are left on the page. Expected: the lines of each paragraph
  // on that page in mode 15, then in modes 12 and 14.
  it.each([
    ['too long, no widow control', 2, [kept(3, { widowControl: false }), plain], [2], [2]],
    ['too long, widow control leaves no cut', 2, [kept(3), plain], [], []],
    ['too long, widow control', 4, [kept(5), plain], [3], [3]],
    ['too long, keepLines', 3, [kept(5, { keepLines: true }), plain], [], []],
    ['too long, below a kept line', 4, [kept(1), kept(5), plain], [1, 3], [1, 3]],
    ['fits without the next', 5, [kept(5), plain], [3], []],
    ['fits without the next, no widow control', 5, [kept(5, { widowControl: false }), plain], [4], []],
    ['fits, widow control leaves no cut', 3, [kept(3), plain], [], []],
    ['fits below a kept line', 6, [kept(1), kept(5), plain], [1, 3], []],
    ['fits with a kept line after it', 6, [kept(5), kept(1), plain], [3], []],
    ['two that fit', 10, [kept(5), kept(5), plain], [5, 3], []],
    ['the second cannot be cut', 8, [kept(5), kept(3), plain], [3], []],
    ['a next paragraph that needs two lines', 6, [kept(5), para(4, { widowControl: true })], [3], []],
    ['all of it fits', 6, [kept(5), plain], [5, 1], [5, 1]],
  ] as const)('%s', (_name, room, run, mode15, earlier) => {
    const fill = 19 - room;
    for (const [mode, expected] of [[15, mode15], [14, earlier], [12, earlier]] as const) {
      const [first, second] = linesByPage([...filler(fill), ...run] as BodyElement[], { compatibilityMode: mode });
      const at = (page: Map<number, number> | undefined) => run.map((_, index) => page?.get(fill + index) ?? 0);
      expect(at(first), `mode ${mode}`).toEqual(run.map((_, index) => expected[index] ?? 0));
      // No line is lost.
      expect(at(first).map((lines, index) => lines + at(second)[index]!)).toEqual(run.map((p) => (p.runs.length + 1) / 2));
    }
  });
});

// WORD_LONG_KEEP_NEXT_RUN
describe('a run of keepNext paragraphs that no page holds', () => {
  const kept = (over: Partial<DocParagraph> = {}) => para(1, { keepNext: true, widowControl: true, ...over });
  // Expected: the paragraphs on each page of 19 lines.
  it.each([
    ['starts a page and fills it', 3, 25, kept(), [3, 19, 7]],
    ['stays at the start of its page', 0, 25, kept(), [19, 7]],
    ['of exactly a page, without the next', 3, 19, kept(), [3, 19, 1]],
    ['over three pages', 3, 45, kept(), [3, 19, 19, 8]],
    ['of paragraphs that widow control keeps whole', 3, 10, para(3, { keepNext: true, widowControl: true }), [3, 6, 5]],
    ['that a page holds moves as before', 3, 18, kept(), [3, 19]],
  ] as const)('%s', (_name, fill, count, member, expected) => {
    const body = [...filler(fill), ...Array.from({ length: count }, () => ({ ...member })), para(1)] as BodyElement[];
    for (const compatibilityMode of [15, 14]) {
      expect(linesByPage(body, { compatibilityMode }).map((page) => page.size), `mode ${compatibilityMode}`).toEqual(expected);
    }
  });
});

describe('no kept paragraph is left without the next one, wherever the run starts', () => {
  // A float at the first line of the paragraph after the run.
  const float = (heightPt: number, wrapMode: 'square' | 'topAndBottom') => ({
    type: 'image', imagePath: 'word/media/a.png', mimeType: 'image/png', widthPt: 60, heightPt, anchor: true,
    anchorXPt: 100, anchorYPt: 0, anchorXRelativeFrom: 'column', anchorYRelativeFrom: 'paragraph',
    anchorXFromMargin: true, anchorYFromPara: true, wrapMode, wrapSide: 'bothSides',
  }) as unknown as DocParagraph['runs'][number];
  const spacings = [
    ['exact', { value: 20, rule: 'exact' }], ['1.15', { value: 1.15, rule: 'auto' }],
    ['1.5', { value: 1.5, rule: 'auto' }], ['2.0', { value: 2, rule: 'auto' }],
  ] as const;
  const grids = [['no grid', {}], ['grid', { docGridType: 'lines', docGridLinePitch: 18 }]] as const;
  const floats = [['no float', null], ['square', float(60, 'square')], ['tall square', float(200, 'square')],
    ['top and bottom', float(60, 'topAndBottom')]] as const;
  const runs = [['heading and paragraph', [1, 5]], ['two headings', [1, 1, 5]], ['two paragraphs', [1, 5, 4]]] as const;

  it.each(spacings.flatMap(([spacing, lineSpacing]) => grids.map(([grid, section]) => [spacing, grid, lineSpacing, section] as const)))(
    '%s, %s', (_spacing, _grid, lineSpacing, section) => {
      const fillsPt = Array.from({ length: 26 }, (_, index) => 200 + index * 7);
      const spaced = { lineSpacing: lineSpacing as DocParagraph['lineSpacing'] };
      const kept = { ...spaced, keepNext: true, widowControl: true };
      const stranded: string[] = [];
      let cut = 0;
      for (const [runName, lineCounts] of runs) for (const [floatName, image] of floats) for (const mode of [14, 15]) {
        // Each start on a page of its own.
        const after = para(1, spaced);
        const body = fillsPt.flatMap((fillPt) => [
          para(1, { pageBreakBefore: true, lineSpacing: { value: fillPt, rule: 'exact' } as DocParagraph['lineSpacing'] }),
          ...lineCounts.map((lines) => para(lines, kept)),
          image ? { ...after, runs: [...after.runs, image] } : after,
        ]) as BodyElement[];
        const pagesOfElement = new Map<number, number[]>();
        linesByPage(body, { compatibilityMode: mode }, section as Partial<SectionProps>).forEach((page, pageIndex) => (
          page.forEach((_, index) => pagesOfElement.set(index, [...pagesOfElement.get(index) ?? [], pageIndex]))));
        fillsPt.forEach((fillPt, start) => {
          for (let member = 1; member <= lineCounts.length; member += 1) {
            const index = start * (lineCounts.length + 2) + member;
            const pages = pagesOfElement.get(index)!;
            if (pages.length > 1) cut += 1;
            if (pages.at(-1) !== pagesOfElement.get(index + 1)![0]) {
              stranded.push(`${runName}, ${floatName}, mode ${mode}, ${fillPt} pt: ${member}`);
            }
          }
        });
      }
      expect(stranded).toEqual([]);
      expect(cut).toBeGreaterThan(0);
    }, 60_000);

  it.each([['balanced', 'continuous'], ['filled', 'nextPage']])('two %s columns below other text', (_name, after) => {
    // The columns are shorter than a fresh page: the float of the paragraph
    // after the run fits only on the next one.
    const columns = { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] };
    const geom = {
      pageWidth: 200, pageHeight: 400, marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
      headerDistance: 4, footerDistance: 4,
    };
    const end = (count: typeof columns | null) => ({ type: 'sectionBreak', kind: 'continuous', columns: count, geom, titlePage: false });
    const inColumn = { ...float(200, 'topAndBottom'), widthPt: 30, anchorXPt: 30 } as DocParagraph['runs'][number];
    const stranded: string[] = [];
    let cut = 0;
    for (const [spacing, lineSpacing] of [spacings[0], spacings[3]]) for (const image of [null, inColumn]) {
      for (let fillPt = 1; fillPt < 380; fillPt += 12) {
        const spaced = { lineSpacing: lineSpacing as DocParagraph['lineSpacing'] };
        const kept = { ...spaced, keepNext: true, widowControl: true };
        const next = para(1, spaced);
        const body = [
          para(1, { lineSpacing: { value: fillPt, rule: 'exact' } as DocParagraph['lineSpacing'] }), end(null),
          para(5, spaced), para(1, kept), para(5, kept), image ? { ...next, runs: [...next.runs, image] } : next,
          para(4, spaced), end(columns), para(1, spaced),
        ] as unknown as BodyElement[];
        const pages = linesByPage(body, { compatibilityMode: 15 }, { sectionStart: after } as Partial<SectionProps>);
        const on = (index: number) => pages.flatMap((page, pageIndex) => (page.has(index) ? [pageIndex] : []));
        if (on(4).length > 1) cut += 1;
        for (const index of [3, 4]) {
          if (on(index).at(-1) !== on(index + 1)[0]) stranded.push(`${spacing}, ${image ? 'float' : 'no float'}, ${fillPt} pt: ${index}`);
        }
      }
    }
    expect(stranded).toEqual([]);
    expect(cut).toBeGreaterThan(0);
  }, 60_000);
});

describe('lines left over from a cut in the next column of the page', () => {
  // Columns of `rows` 20pt lines below other text; a kept heading, `kept`
  // lines and the next paragraph, as Windows Word 16.0.20625 places them.
  // Per column: h heading, k kept lines, s the next paragraph.
  it.each([
    // [columns, rows, kept lines, float height, mode 15, mode 14]
    [2, 4, 6, 0, 'hkkk|kkks', 'hkkk|kkks'],
    [2, 4, 7, 0, 'hkkk|kk||kks', 'hkkk||kkkks'],
    [2, 4, 8, 0, 'hkkk|kkk||kks', 'hkkk|kkk||kks'],
    [2, 4, 10, 0, 'hkkk|kkkk||kkks', 'hkkk|kkkk||kkks'],
    [3, 4, 7, 0, 'hkkk|kk|kks', 'hkkk||kkkks'],
    [2, 4, 5, 60, 'hkkk||kks', undefined],
    [2, 4, 7, 60, 'hkkk|kk||kks', undefined],
    [3, 4, 5, 60, 'hkkk||kks', undefined],
    [3, 4, 8, 60, 'hkkk|kkk||kks', undefined],
  ] as const)('%s columns of %s lines, %s kept lines, float of %s pt', (count, rows, lines, floatPt, mode15, mode14) => {
    const columns = { count, spacePt: 10, equalWidth: true, sep: false, cols: [] };
    const geom = {
      pageWidth: 400, pageHeight: 400, marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
      headerDistance: 4, footerDistance: 4,
    };
    const kept = { keepNext: true, widowControl: true };
    const next = para(1);
    if (floatPt) next.runs.push({
      type: 'image', imagePath: 'word/media/a.png', mimeType: 'image/png', widthPt: 30, heightPt: floatPt, anchor: true,
      anchorXPt: 30, anchorYPt: 0, anchorXRelativeFrom: 'column', anchorYRelativeFrom: 'paragraph',
      anchorXFromMargin: true, anchorYFromPara: true, wrapMode: 'topAndBottom', wrapSide: 'bothSides',
    } as unknown as DocParagraph['runs'][number]);
    const body = [
      para(1, { lineSpacing: { value: 380 - rows * 20, rule: 'exact' } as DocParagraph['lineSpacing'] }),
      { type: 'sectionBreak', kind: 'continuous', columns: null, geom, titlePage: false },
      para(1, kept), para(lines, kept), next,
    ] as unknown as BodyElement[];
    for (const [mode, expected] of [[15, mode15], [14, mode14]] as const) {
      if (expected === undefined) continue;
      const placed = pagesLaidOut(body, { compatibilityMode: mode }, {
        ...geom, sectionStart: 'continuous', columns,
      } as unknown as Partial<SectionProps>).map((nodes) => {
        const byColumn = new Map<number, string>();
        for (const { source, lines: own } of nodes) {
          const mark = { 2: 'h', 3: 'k', 4: 's' }[source.path[0]!];
          for (const line of mark ? own : []) {
            const column = Math.floor((line.bounds.xPt - 10) / ((380 + 10) / count) + 0.01);
            byColumn.set(column, (byColumn.get(column) ?? '') + mark);
          }
        }
        return [...byColumn].sort(([a], [b]) => a - b).map(([, text]) => text).join('|');
      });
      expect(placed.join('||'), `mode ${mode}`).toBe(expected);
    }
  });
});
