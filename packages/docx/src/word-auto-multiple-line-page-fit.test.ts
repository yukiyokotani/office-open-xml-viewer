import { describe, expect, it } from 'vitest';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, DocxTextRun, LineSpacing, SectionProps } from './types';

// WORD_AUTO_MULTIPLE_LINE_PAGE_FIT (#2545): a page's last line under an
// automatic multiple above 1 needs only its single line above the bottom of
// the text area; the multiple's extra space may hang below the margin. The
// face's single line is 1.3 em with leading above and below the glyph box
// (design ascent 1.1 em, descent 0.2 em), so at 12 pt the single line is
// 15.6 pt while the Canvas glyph box is 12 pt: the threshold is the whole
// single line, never the glyph box.

const FACE: ResolvedFontMetric = {
  family: 'Lead Face', requestedFamily: 'Lead Face', sourceIdentity: 'test-resource:lead-face',
  farEastCodePage: false,
  lineHeightRatio: 1.3, designAscentRatio: 1.1, designDescentRatio: 0.2,
  normalAscentRatio: 0.8, normalDescentRatio: 0.2, normalLineGapRatio: 0.3,
};
const METRICS = { 'lead face': FACE };
const SINGLE = 15.6;

function linearCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = (): number => Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText: (text: string) => ({
      width: [...text].length * px() * 0.5,
      fontBoundingBoxAscent: px() * 0.8,
      fontBoundingBoxDescent: px() * 0.2,
      actualBoundingBoxAscent: px() * 0.8,
      actualBoundingBoxDescent: px() * 0.2,
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

/** A 200 pt page with 20 pt margins: the text area ends at 180 pt. */
function section(extra: Partial<SectionProps> = {}): SectionProps {
  return {
    pageWidth: 200, pageHeight: 200,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false, ...extra,
  };
}

function run(text: string, extra: Partial<DocxTextRun> = {}): DocParagraph['runs'][number] {
  const textRun: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 12, color: null, fontFamily: 'Lead Face', isLink: false, background: null,
    vertAlign: null, hyperlink: null, ...extra,
  };
  return { type: 'text', ...textRun } as DocParagraph['runs'][number];
}
const BR = { type: 'break', breakType: 'line' } as DocParagraph['runs'][number];

function para(runs: DocParagraph['runs'], lineSpacing: LineSpacing | null = null, extra: object = {}): BodyElement {
  return {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing, numbering: null, tabStops: [],
    runs, defaultFontSize: 12, defaultFontFamily: 'Lead Face', widowControl: false, ...extra,
  } as unknown as BodyElement;
}

const auto = (value: number): LineSpacing => ({ rule: 'auto', value, explicit: true } as LineSpacing);
/** A paragraph of one fixed line that leaves `room` points above 180 pt. */
const filler = (room: number, runs = [run('x')]) =>
  para(runs, { rule: 'exact', value: 160 - room, explicit: true } as LineSpacing);

function bodyPages(body: readonly BodyElement[], props: Partial<SectionProps> = {}): ParagraphLayout[][] {
  return layoutBodyModel(body, section(props), linearCtx(), {}, undefined, METRICS).pages
    .map((page) => page.layers.body.filter((node): node is ParagraphLayout => node.kind === 'paragraph'));
}
/** Lines laid out on each page. */
const lineCounts = (body: readonly BodyElement[], props?: Partial<SectionProps>) =>
  bodyPages(body, props).map((paragraphs) => paragraphs.reduce((sum, paragraph) => sum + paragraph.lines.length, 0));

/** The probe's advance as laid out at the top of a page. */
function advanceOf(probe: BodyElement): number {
  return bodyPages([probe])[0]![0]!.lines[0]!.advancePt;
}

describe('WORD_AUTO_MULTIPLE_LINE_PAGE_FIT', () => {
  it.each([1.15, 1.5, 2, 3])('keeps a %s line whose single line fits, its extra space hanging below', (multiple) => {
    const probe = para([run('Probe')], auto(multiple));
    expect(advanceOf(probe)).toBeCloseTo(SINGLE * multiple, 6);
    const body = (room: number) => [filler(room), probe, para([run('After')])];
    expect(lineCounts(body(SINGLE + 0.05))).toEqual([2, 1]);
    expect(lineCounts(body(SINGLE - 0.05))).toEqual([1, 2]);
    // The kept line keeps its whole advance and its text in its single line.
    const [kept] = bodyPages(body(SINGLE));
    const line = kept![1]!.lines[0]!;
    expect(line.bounds.yPt).toBeCloseTo(180 - SINGLE, 6);
    expect(line.advancePt).toBeCloseTo(SINGLE * multiple, 6);
    expect(line.bounds.yPt + line.advancePt).toBeGreaterThan(180);
  });

  it('keeps a compressed multiple charging its whole advance', () => {
    const probe = para([run('Probe')], auto(0.8));
    const advancePt = advanceOf(probe);
    expect(advancePt).toBeLessThan(SINGLE);
    const body = (room: number) => [filler(room), probe, para([run('After')])];
    expect(lineCounts(body(advancePt + 0.05))).toEqual([2, 1]);
    expect(lineCounts(body(advancePt - 0.05))).toEqual([1, 2]);
  });

  it('needs no room for the space after', () => {
    const probe = para([run('Probe')], auto(1.5), { spaceAfter: 12 });
    const body = (room: number) => [filler(room), probe, para([run('After')])];
    expect(lineCounts(body(SINGLE + 0.05))).toEqual([2, 1]);
    expect(lineCounts(body(SINGLE - 0.05))).toEqual([1, 2]);
    // After starts the next page at its top.
    const [, next] = bodyPages(body(SINGLE + 0.05));
    expect(next![0]!.lines[0]!.bounds.yPt).toBeCloseTo(20, 6);
  });

  it('applies to the last line a multi-line paragraph leaves on a page', () => {
    const advancePt = SINGLE * 1.5;
    const probe = para([run('One'), BR, run('Two'), BR, run('Three')], auto(1.5));
    const body = (room: number) => [filler(room), probe];
    expect(lineCounts(body(2 * advancePt + SINGLE + 0.05))).toEqual([4]);
    expect(lineCounts(body(2 * advancePt + SINGLE - 0.05))).toEqual([3, 1]);
  });

  // A two-column section before a continuous one ends in balanced columns.
  // One column admits its last line by less than its advance at some page
  // heights; the balance must not see that. Returns each column's line count.
  const balanced = (lines: number, oneParagraph: boolean, bottom: number, multiple: number, props: Partial<SectionProps> = {}) => {
    const columns = { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] };
    const runs = Array.from({ length: lines }, (_, index) => run(`L${index}`));
    const body = oneParagraph
      ? [para(runs.flatMap((text, index) => (index ? [BR, text] : [text])), auto(multiple))]
      : runs.map((text) => para([text], auto(multiple)));
    const geometry = { marginBottom: bottom, ...props };
    const [paragraphs] = bodyPages([
      ...body,
      { type: 'sectionBreak', kind: 'continuous', columns, geom: section(geometry), titlePage: false } as unknown as BodyElement,
      para([run('End')], { rule: 'exact', value: 1, explicit: true } as LineSpacing),
    ], { ...geometry, sectionStart: 'continuous' } as Partial<SectionProps>);
    const counts = new Map<number, number>();
    for (const paragraph of paragraphs!) for (const line of paragraph.lines) {
      if (line.advancePt > 2) counts.set(line.bounds.xPt, (counts.get(line.bounds.xPt) ?? 0) + 1);
    }
    return [...counts.values()];
  };

  it.each([true, false])('balances columns by whole lines at every page height (one paragraph: %s)', (oneParagraph) => {
    // Four to five 31.2 pt lines fill a column.
    for (const lines of [7, 8, 9]) {
      for (let bottom = 20; bottom <= 52; bottom += 4) {
        // The longer column fits with its last line's extra space hanging.
        if (180 - bottom < Math.ceil(lines / 2) * SINGLE * 2 - SINGLE) continue;
        expect([lines, bottom, balanced(lines, oneParagraph, bottom, 2)])
          .toEqual([lines, bottom, [Math.ceil(lines / 2), Math.floor(lines / 2)]]);
      }
    }
  });

  it.each([true, false])('balances columns of grid lines alike (one paragraph: %s)', (oneParagraph) => {
    // 36 pt lines, 25.8 pt of which the last line of a full column needs.
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    for (const lines of [5, 6, 7]) {
      for (let bottom = 20; 180 - bottom >= Math.ceil(lines / 2) * 36 - 10; bottom += 4) {
        expect([lines, bottom, balanced(lines, oneParagraph, bottom, 2, grid)])
          .toEqual([lines, bottom, [Math.ceil(lines / 2), Math.floor(lines / 2)]]);
      }
    }
  });

  it('starts the text below balanced columns after the space of their last paragraph', () => {
    // Two lines and one. The third line ends the single column they are first
    // laid out in, at some page heights without its extra space or space after.
    const columns = { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] };
    const lines = [0, 1, 2].map((index) => para([run(`L${index}`)], auto(1.08), { spaceAfter: 8 }));
    const belowColumns = (bottom: number) => {
      const geometry = { marginBottom: bottom };
      const [page] = bodyPages([
        ...lines,
        { type: 'sectionBreak', kind: 'continuous', columns, geom: section(geometry), titlePage: false } as unknown as BodyElement,
        para([run('End')], { rule: 'exact', value: 1, explicit: true } as LineSpacing),
      ], { ...geometry, sectionStart: 'continuous' } as Partial<SectionProps>);
      return page!.find((paragraph) => paragraph.source.path[0] === 4)?.lines[0]!.bounds.yPt;
    };
    for (let bottom = 100; bottom <= 120; bottom += 1) {
      expect([bottom, belowColumns(bottom)]).toEqual([bottom, expect.closeTo(20 + 2 * (SINGLE * 1.08 + 8), 6)]);
    }
  });

  it('leaves widow control acting on the lines the rule admits', () => {
    const advancePt = SINGLE * 1.5;
    const probe = para([run('One'), BR, run('Two'), BR, run('Three'), BR, run('Four')], auto(1.5), { widowControl: true });
    const body = (room: number) => [filler(room), probe];
    expect(lineCounts(body(3 * advancePt + SINGLE + 0.05))).toEqual([5]);
    // Three lines fit; the fourth alone would be a widow, so two move.
    expect(lineCounts(body(3 * advancePt + SINGLE - 0.05))).toEqual([3, 2]);
  });

  it('keeps a keepNext predecessor with a successor whose single line fits', () => {
    const lead = para([run('Lead')], null, { keepNext: true });
    const body = (room: number) => [filler(room), lead, para([run('Probe')], auto(1.5)), para([run('After')])];
    expect(lineCounts(body(SINGLE + SINGLE + 0.05))).toEqual([3, 1]);
    expect(lineCounts(body(SINGLE + SINGLE - 0.05))).toEqual([1, 3]);
  });

  it('keeps grid-snapped lines on the earlier path', () => {
    const probe = para([run('Probe')], auto(1.5));
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    const [[top]] = bodyPages([probe], grid);
    expect(top!.lines[0]!.pageEdgeOverhangPt).toBeUndefined();
  });

  it.each([
    // [pitch, multiple, advance]: a single line above one pitch takes two cells.
    [18, 1, 18], [18, 1.15, 20.7], [18, 2, 36], [24, 1.5, 36], [12, 1.5, 24], [12, 2, 24],
  ])('on a %s pt grid keeps a %s line whose centred single line fits', (pitch, multiple, advancePt) => {
    // WORD_GRID_LINE_CONTENT_FIT_ADMISSION
    const need = (advancePt + SINGLE) / 2;
    const probe = para([run('Probe')], auto(multiple));
    const grid = { docGridType: 'lines', docGridLinePitch: pitch };
    expect(bodyPages([probe], grid)[0]![0]!.lines[0]!.advancePt).toBeCloseTo(advancePt, 6);
    const body = (room: number) => [filler(room), probe, para([run('After')])];
    expect(lineCounts(body(need + 0.05), grid)).toEqual([2, 1]);
    expect(lineCounts(body(need - 0.05), grid)).toEqual([1, 2]);
    // An empty paragraph's mark alike.
    const empty = (room: number) => [filler(room), para([], auto(multiple)), para([run('After')])];
    expect(bodyPages(empty(need + 0.05), grid).map((nodes) => nodes.length)).toEqual([2, 1]);
    expect(bodyPages(empty(need - 0.05), grid).map((nodes) => nodes.length)).toEqual([1, 2]);
  });

  it('keeps charging an atLeast minimum on a grid', () => {
    const probe = para([run('Probe')], { rule: 'atLeast', value: 25, explicit: true } as LineSpacing);
    const grid = { docGridType: 'lines', docGridLinePitch: 18 };
    const body = (room: number) => [filler(room), probe, para([run('After')])];
    expect(lineCounts(body(25.05), grid)).toEqual([2, 1]);
    expect(lineCounts(body(24.95), grid)).toEqual([1, 2]);
  });

  it('applies at the bottom of every column of a multi-column section', () => {
    const columns = { columns: { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] } };
    const probe = para([run('Probe')], auto(1.5));
    const [[, moved]] = bodyPages([filler(SINGLE - 0.05), probe], columns);
    expect(moved!.lines[0]!.bounds.xPt).toBeGreaterThan(100);
    const [[, first]] = bodyPages([filler(SINGLE + 0.05), probe], columns);
    expect(first!.lines[0]!.bounds.xPt).toBeCloseTo(20, 6);
    // The last column.
    const full = para([run('x')], { rule: 'exact', value: 160, explicit: true } as LineSpacing);
    expect(lineCounts([full, filler(SINGLE + 0.05), probe, para([run('After')])], columns)).toEqual([3, 1]);
    expect(lineCounts([full, filler(SINGLE - 0.05), probe, para([run('After')])], columns)).toEqual([2, 2]);
  });

  describe('keep sets', () => {
    // A 130 pt filler leaves 30 pt; a 24 pt keepNext predecessor and a
    // six-line keepLines successor of 23.4 pt lines follow. The whole keep
    // set needs 164.4 pt, 156.6 pt with the last line's overhang.
    const exact = (heightPt: number): LineSpacing => ({ rule: 'exact', value: heightPt, explicit: true } as LineSpacing);
    const body = [
      para([run('x')], exact(130)),
      para([run('Pred')], exact(24), { keepNext: true }),
      para([run('1'), BR, run('2'), BR, run('3'), BR, run('4'), BR, run('5'), BR, run('6')], auto(1.5), { keepLines: true }),
    ];

    it('lets the kept lead\'s last line hang in the next column', () => {
      const columns = { columns: { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] } };
      const pages = bodyPages(body, columns);
      expect(pages.map((paragraphs) => paragraphs.reduce((sum, paragraph) => sum + paragraph.lines.length, 0)))
        .toEqual([8]);
      // The whole keep set goes to column 2.
      expect(pages[0]![1]!.lines[0]!.bounds.xPt).toBeGreaterThan(100);
      expect(pages[0]![2]!.lines[0]!.bounds.yPt).toBeCloseTo(44, 6);
    });

    it('lets the kept lead\'s last line hang in a single-column section', () => {
      // The keep set starts page 2 and fits there with the last line's
      // extra space below the margin.
      expect(lineCounts(body)).toEqual([1, 7]);
    });
  });

  it('judges a fresh page by the whole line, whatever its bottom', () => {
    // Odd pages end at the physical bottom (170 pt of body); a 20 pt even
    // footer shortens even pages to 160 pt, where the overhang is not
    // admitted. A 110 pt filler leaves 60 pt; a seven-line keepLines
    // paragraph of 23.4 pt lines needs 163.8 pt whole (156 pt with the
    // last line's overhang). It cannot fit page 2 whole, so it splits on
    // page 1 as before.
    const exact = (heightPt: number): LineSpacing => ({ rule: 'exact', value: heightPt, explicit: true } as LineSpacing);
    const model = {
      body: [
        para([run('x')], exact(110)),
        para([run('1'), BR, run('2'), BR, run('3'), BR, run('4'), BR, run('5'), BR, run('6'), BR, run('7')],
          auto(1.5), { keepLines: true }),
      ],
      section: section({ marginBottom: 10, evenAndOddHeaders: true }),
      headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: { body: [para([run('Footer')], exact(20))] } },
      footnotes: [], endnotes: [], fontFamilyClasses: {}, settings: undefined,
    } as unknown as DocxDocumentModel;
    const pages = layoutDocument(model, createLayoutServices(model, {
      measureContext: linearCtx(), localMetrics: METRICS,
    }), { currentDateMs: 0 }).pages;
    expect(pages.map((page) => page.layers.body
      .filter((node): node is ParagraphLayout => node.kind === 'paragraph')
      .reduce((sum, paragraph) => sum + paragraph.lines.length, 0))).toEqual([3, 5]);
  });

  it('keeps every line of a section with a document grid on the earlier path', () => {
    // linesAndChars with snapToGrid off: the paragraph leaves the line grid
    // but its section still has one.
    const probe = para([run('Probe')], auto(1.5), { snapToGrid: false });
    const grid = { docGridType: 'linesAndChars', docGridLinePitch: 18 };
    const body = [filler(16), probe, para([run('After')])];
    expect(lineCounts(body, grid)).toEqual([1, 2]);
    expect(lineCounts(body)).toEqual([2, 1]);
  });

  describe('above a footer that raises the body bottom', () => {
    // The footer is taller than the 20 pt margin, so the text area ends
    // `raisedPt` above 180 pt.
    const pages = (body: readonly BodyElement[], raisedPt: number, props: Partial<SectionProps> = {}) => {
      const footer = para([run('Footer')], { rule: 'exact', value: 20 + raisedPt, explicit: true } as LineSpacing);
      const model = {
        body, section: section(props), headers: { default: null, first: null, even: null },
        footers: { default: { body: [footer] }, first: null, even: null },
        footnotes: [], endnotes: [], fontFamilyClasses: {}, settings: undefined,
      } as unknown as DocxDocumentModel;
      return layoutDocument(model, createLayoutServices(model, {
        measureContext: linearCtx(), localMetrics: METRICS,
      }), { currentDateMs: 0 }).pages.map((page) => page.layers.body
        .filter((node): node is ParagraphLayout => node.kind === 'paragraph'));
    };
    const counts = (...args: Parameters<typeof pages>) =>
      pages(...args).map((paragraphs) => paragraphs.reduce((sum, paragraph) => sum + paragraph.lines.length, 0));

    it.each([0.4, 7, 30])('judges the single line by the bottom raised by %s pt', (raisedPt) => {
      for (const multiple of [1.5, 2, 3]) {
        const body = (room: number) => [
          filler(raisedPt + room), para([run('Probe')], auto(multiple)), para([run('After')]),
        ];
        expect(counts(body(SINGLE + 0.05), raisedPt)).toEqual([2, 1]);
        expect(counts(body(SINGLE - 0.05), raisedPt)).toEqual([1, 2]);
      }
    });

    it('judges a grid line by the raised bottom, its single line centred', () => {
      const grid = { docGridType: 'lines', docGridLinePitch: 18 };
      const body = (room: number) => [filler(7 + room), para([run('Probe')], auto(1.5)), para([run('After')])];
      expect(counts(body((27 + SINGLE) / 2 + 0.05), 7, grid)).toEqual([2, 1]);
      expect(counts(body((27 + SINGLE) / 2 - 0.05), 7, grid)).toEqual([1, 2]);
    });

    it('judges a column, and an empty paragraph, alike', () => {
      const columns = { columns: { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] } };
      const probe = para([run('Probe')], auto(1.5));
      const [[, first]] = pages([filler(7 + SINGLE + 0.05), probe], 7, columns);
      expect(first!.lines[0]!.bounds.xPt).toBeCloseTo(20, 6);
      const [[, moved]] = pages([filler(7 + SINGLE - 0.05), probe], 7, columns);
      expect(moved!.lines[0]!.bounds.xPt).toBeGreaterThan(100);
      const body = (room: number) => [filler(7 + room), para([], auto(1.5)), para([run('After')])];
      expect(pages(body(SINGLE + 0.05), 7).map((nodes) => nodes.length)).toEqual([2, 1]);
      expect(pages(body(SINGLE - 0.05), 7).map((nodes) => nodes.length)).toEqual([1, 2]);
    });
  });

  describe('in a vertical section', () => {
    // The pages of a tbRl section end at the left margin, 180 pt along the flow.
    // A line there is 16 pt high at a single multiple.
    const VERTICAL_SINGLE = 16;
    const body = (room: number, multiple: number) =>
      [filler(room), para([run('Probe')], auto(multiple)), para([run('After')])];

    it.each([undefined, 18])('judges a tbRl line by the left margin (grid pitch %s)', (pitch) => {
      const props = { textDirection: 'tbRl', ...(pitch ? { docGridType: 'lines', docGridLinePitch: pitch } : {}) };
      for (const multiple of [1.5, 2]) {
        const need = pitch ? (pitch * multiple + VERTICAL_SINGLE) / 2 : VERTICAL_SINGLE;
        expect(lineCounts(body(need + 0.05, multiple), props)).toEqual([2, 1]);
        expect(lineCounts(body(need - 0.05, multiple), props)).toEqual([1, 2]);
      }
    });

    it('charges the whole line in a tbLrV section, which is not measured', () => {
      for (const grid of [{}, { docGridType: 'lines', docGridLinePitch: 18 }]) {
        const props = { textDirection: 'tbLrV', ...grid };
        const whole = 'docGridType' in grid ? 27 : VERTICAL_SINGLE * 1.5;
        expect(lineCounts(body(whole + 0.05, 1.5), props)).toEqual([2, 1]);
        expect(lineCounts(body(whole - 0.05, 1.5), props)).toEqual([1, 2]);
      }
    });
  });

  describe('with a footnote area', () => {
    const reference = run('1', { noteRef: { kind: 'footnote', id: '1' } });
    const layout = (body: readonly BodyElement[], props: Partial<SectionProps> = {}) => {
      const model = {
        body, section: section(props), headers: { default: null, first: null, even: null },
        footers: { default: null, first: null, even: null },
        footnotes: [{ id: '1', content: [para([run('', { noteRef: { kind: 'footnote', id: '' } }), run('Note')])] }],
        endnotes: [], fontFamilyClasses: {}, settings: undefined,
      } as unknown as DocxDocumentModel;
      return layoutDocument(model, createLayoutServices(model, {
        measureContext: linearCtx(), localMetrics: METRICS,
      }), { currentDateMs: 0 });
    };
    const probeLines = (body: readonly BodyElement[], props: Partial<SectionProps> = {}) => layout(body, props).pages.map((page) => page.layers.body
      .filter((node): node is ParagraphLayout => node.kind === 'paragraph')
      .flatMap((paragraph) => paragraph.lines.map((line) => line.bounds.yPt + line.advancePt)));

    it('charges the whole line above an earlier note\'s area', () => {
      const pages = layout([filler(100, [run('x'), reference]), para([run('Probe')])]).pages;
      const bandTopPt = pages[0]!.layers.notes[0]!.flowBounds.yPt;
      // The band takes 180 - bandTop of the room the filler leaves.
      const bandPt = 180 - bandTopPt;
      const body = (r: number) => [filler(r, [run('x'), reference]), para([run('Probe')], auto(1.5)), para([run('After')])];
      const ends = probeLines(body(bandPt + SINGLE * 1.5 + 0.05));
      expect(ends[0]).toHaveLength(2);
      expect(ends[0]![1]!).toBeLessThanOrEqual(bandTopPt + 1e-6);
      // The single line would fit above the band, the whole line does not.
      expect(probeLines(body(bandPt + SINGLE + 0.05))[0]).toHaveLength(1);
    });

    it('charges the whole line of a tbRl section above an earlier note\'s area', () => {
      for (const grid of [{}, { docGridType: 'lines', docGridLinePitch: 18 }]) {
        const props = { textDirection: 'tbRl', ...grid };
        const whole = 'docGridType' in grid ? 27 : 24;
        const pages = layout([filler(100, [run('x'), reference]), para([run('Probe')])], props).pages;
        const bandPt = 180 - pages[0]!.layers.notes[0]!.flowBounds.yPt;
        const body = (r: number) => [filler(r, [run('x'), reference]), para([run('Probe')], auto(1.5)), para([run('After')])];
        expect(probeLines(body(bandPt + whole + 0.05), props)[0]).toHaveLength(2);
        expect(probeLines(body(bandPt + whole - 0.05), props)[0]).toHaveLength(1);
      }
    });

    it('charges the whole line that brings its own note', () => {
      const pages = layout([filler(100, [run('x'), reference]), para([run('Probe')])]).pages;
      const bandPt = 180 - pages[0]!.layers.notes[0]!.flowBounds.yPt;
      const body = (r: number) => [filler(r), para([run('Probe'), reference], auto(1.5)), para([run('After')])];
      expect(probeLines(body(bandPt + SINGLE * 1.5 + 0.05))[0]).toHaveLength(2);
      expect(probeLines(body(bandPt + SINGLE + 0.05))[0]).toHaveLength(1);
    });

    it('charges the whole line ending a keep set that brings a note', () => {
      const pages = layout([filler(100, [run('x'), reference]), para([run('Probe')])]).pages;
      const bandPt = 180 - pages[0]!.layers.notes[0]!.flowBounds.yPt;
      const lead = para([run('Lead'), reference], null, { keepNext: true });
      const body = (r: number) => [filler(r), lead, para([run('Probe')], auto(1.5)), para([run('After')])];
      expect(probeLines(body(bandPt + SINGLE + SINGLE * 1.5 + 0.05)).map((ends) => ends.length)).toEqual([3, 1]);
      // The keep set moves whole although the probe's single line would fit.
      expect(probeLines(body(bandPt + SINGLE + SINGLE + 0.05)).map((ends) => ends.length)).toEqual([1, 3]);
    });
  });
});
