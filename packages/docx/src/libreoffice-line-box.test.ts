import { describe, expect, it, vi } from 'vitest';
import * as lineLayout from './line-layout.js';

// Counts keepsWordLineBoxes calls (pass-through) for the per-paragraph test.
vi.mock('./line-layout.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./line-layout.js')>();
  return { ...original, keepsWordLineBoxes: vi.fn(original.keepsWordLineBoxes) };
});
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { libreOfficeNormalLine, libreOfficeProducerLineMetric, openTypeNormalLine, pageGridGapPt } from './layout/line-compatibility.js';
import { snapshotFontMetrics } from './layout/text.js';
import { projectedResourceMetric } from './line-breaker/font-metrics.js';
import type { LineLayout, ParagraphLayout, TableLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, DocSettings, DocxDocumentModel, DocxTextRun, LineSpacing, SectionProps } from './types';

// LIBREOFFICE_FONT_LINE_BOX and LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT: a
// model source that lays lines out as LibreOffice does sets
// `__libreOfficeLineBoxes`. The face below has LibreOffice's own geometry
// in proportion: an ascent of 0.8 em, a descent of 0.2 em and a 0.3 em line
// gap (the gap fixture font's hhea 800/-200/300), so Word's projection puts
// 1.1 em above the baseline and LibreOffice 0.8 em.

const GAP_FACE: ResolvedFontMetric = {
  family: 'Gap Face', requestedFamily: 'Gap Face', sourceIdentity: 'test-resource:gap-face',
  farEastCodePage: false,
  lineHeightRatio: 1.3, designAscentRatio: 1.1, designDescentRatio: 0.2,
  normalAscentRatio: 0.8, normalDescentRatio: 0.2, normalLineGapRatio: 0.3,
};
type LayoutBlock = ParagraphLayout | TableLayout;
const LIBREOFFICE = { __libreOfficeLineBoxes: true } as unknown as DocSettings;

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

function section(pageHeight = 200): SectionProps {
  return {
    pageWidth: 200, pageHeight,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
  };
}

function run(text: string, fontSize = 12, extra: Partial<DocxTextRun> = {}): DocParagraph['runs'][number] {
  const textRun: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize, color: null, fontFamily: 'Gap Face', isLink: false, background: null,
    vertAlign: null, hyperlink: null, ...extra,
  };
  return { type: 'text', ...textRun } as DocParagraph['runs'][number];
}
const BR = { type: 'break', breakType: 'line' } as DocParagraph['runs'][number];

function para(runs: DocParagraph['runs'], lineSpacing: LineSpacing | null = null, extra: object = {}): BodyElement {
  return {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing, numbering: null, tabStops: [],
    runs, defaultFontSize: 12, defaultFontFamily: 'Gap Face', widowControl: false, ...extra,
  } as unknown as BodyElement;
}

const auto = (value: number): LineSpacing => ({ rule: 'auto', value, explicit: true } as LineSpacing);

function pages(body: readonly BodyElement[], settings?: DocSettings, pageHeight?: number): LineLayout[][] {
  const layout = layoutBodyModel(body, section(pageHeight), linearCtx(), {}, settings, { 'gap face': GAP_FACE });
  return layout.pages.map((page) => page.layers.body
    .filter((node): node is ParagraphLayout => node.kind === 'paragraph')
    .flatMap((paragraph) => paragraph.lines));
}

describe('LIBREOFFICE_FONT_LINE_BOX', () => {
  it('reads a face\'s own normal line as LibreOffice selects it', () => {
    expect(libreOfficeNormalLine({ unitsPerEm: 1000, hhea: [880, -120, 500], win: [1015, 242] }))
      .toEqual({ normalAscentRatio: 0.88, normalDescentRatio: 0.12, normalLineGapRatio: 0.5 });
    // fsSelection USE_TYPO_METRICS: the OS/2 typo values instead.
    expect(libreOfficeNormalLine({ unitsPerEm: 1000, hhea: [880, -120, 500], typo: [750, -250, 200] }))
      .toEqual({ normalAscentRatio: 0.75, normalDescentRatio: 0.25, normalLineGapRatio: 0.2 });
    // An empty hhea falls back to usWin without a gap.
    expect(libreOfficeNormalLine({ unitsPerEm: 1000, hhea: [0, 0, 100], win: [900, 300] }))
      .toEqual({ normalAscentRatio: 0.9, normalDescentRatio: 0.3, normalLineGapRatio: 0 });
    expect(openTypeNormalLine({
      unitsPerEm: 1000, hheaAscent: 800, hheaDescent: -200, hheaLineGap: 300,
      typoAscent: 700, typoDescent: -300, typoLineGap: 0, useTypoMetrics: false, hasEastAsianCmap: false,
    })).toEqual({ normalAscentRatio: 0.8, normalDescentRatio: 0.2, normalLineGapRatio: 0.3 });
  });

  it('sizes a face for a LibreOffice producer from its own tables only', () => {
    // No OS/2 code-page class: Word's projection declines; the plain hhea
    // box (grid lines) and the normal line (LibreOffice's box) remain.
    expect(libreOfficeProducerLineMetric({
      unitsPerEm: 1000, hheaAscent: 800, hheaDescent: -200, hheaLineGap: 300,
      farEastCodePage: null, hasEastAsianCmap: true,
    }, [[0x20, 0x7e]])).toEqual({
      lineHeightRatio: 1.3, designAscentRatio: 1.1, designDescentRatio: 0.2,
      normalAscentRatio: 0.8, normalDescentRatio: 0.2, normalLineGapRatio: 0.3,
      unicodeRanges: [[0x20, 0x7e]], eastAsianLineHeightRatio: 1.3,
    });
  });

  it('keeps a Far East face\'s grid, LibreOffice and Word geometry apart', () => {
    const farEast = { unitsPerEm: 1000, hheaAscent: 800, hheaDescent: -200, hheaLineGap: 0, winAscent: 1000, winDescent: 300,
      farEastCodePage: true, hasEastAsianCmap: true };
    const metric = { family: 'FE', ...libreOfficeProducerLineMetric(farEast, undefined)! } as ResolvedFontMetric;
    // Grid lines: the plain hhea box (1 em), as catalogued faces give it.
    expect(projectedResourceMetric(metric, 'plain')!.lineHeightRatio).toBeCloseTo(1, 9);
    // Unsnapped lines: the face's own box, grown by 27% above under
    // MsWordCompGridMetrics.
    expect(projectedResourceMetric(metric, 'libreoffice')!.designAscentRatio).toBeCloseTo(0.8, 9);
    expect(projectedResourceMetric(metric, 'libreoffice-ms-word-grid')).toMatchObject({
      lineHeightRatio: expect.closeTo(1.27, 9), designAscentRatio: expect.closeTo(1.07, 9), designDescentRatio: expect.closeTo(0.2, 9) });
    // Vertical text keeps Word's projection: the same box.
    expect(projectedResourceMetric(metric, 'word')!.lineHeightRatio).toBeCloseTo(1.69, 9);
  });

  it('sizes a face with an empty hhea from usWin or typo values', () => {
    const empty = { unitsPerEm: 1000, hheaAscent: 0, hheaDescent: 0, hheaLineGap: 0, winAscent: 900, winDescent: 300,
      farEastCodePage: false, hasEastAsianCmap: false };
    expect(libreOfficeProducerLineMetric(empty, undefined)).toMatchObject({
      lineHeightRatio: 1.2, designAscentRatio: 0.9, designDescentRatio: 0.3, normalLineGapRatio: 0,
    });
    expect(libreOfficeProducerLineMetric({ ...empty, useTypoMetrics: true, typoAscent: 700, typoDescent: -300, typoLineGap: 200 },
      undefined)).toMatchObject({ lineHeightRatio: 1.2, designAscentRatio: 0.7, designDescentRatio: 0.5 });
  });

  it('keeps a measured negative gap as projection input, never an error', () => {
    const snapshot = snapshotFontMetrics({
      'tight face': { family: 'Tight Face', lineHeightRatio: 0.98, designAscentRatio: 0.78, designDescentRatio: 0.2,
        lineGapRatio: -0.02, normalAscentRatio: 0.8, normalDescentRatio: 0.2, normalLineGapRatio: -0.02 },
    });
    expect(snapshot['tight face']).toMatchObject({ normalLineGapRatio: -0.02, lineHeightRatio: 0.98 });
  });

  it('pins the text to the line top and puts the whole line gap below it', () => {
    const body = [para([run('One')]), para([run('Two')])];
    const [lines] = pages(body, LIBREOFFICE);
    // LibreOffice: baseline 0.8 em below the top, pitch 1.3 em.
    expect(lines!.map((line) => line.baselinePt)).toEqual([20 + 9.6, 20 + 15.6 + 9.6].map((v) => expect.closeTo(v, 6)));
    expect(lines!.map((line) => line.advancePt)).toEqual([15.6, 15.6].map((v) => expect.closeTo(v, 6)));
    // DOCX keeps Word's projection, the gap above the text.
    const [word] = pages(body);
    expect(word!.map((line) => line.baselinePt)).toEqual([20 + 13.2, 20 + 15.6 + 13.2].map((v) => expect.closeTo(v, 6)));
  });

  it('lets a tab take its text\'s box, not a synthetic em box', () => {
    // A face whose ascent (0.7 em) is below the synthetic 0.8 em tab box.
    const low: ResolvedFontMetric = { ...GAP_FACE, family: 'Low Face', requestedFamily: 'Low Face',
      sourceIdentity: 'test-resource:low-face', normalAscentRatio: 0.7, normalDescentRatio: 0.2, normalLineGapRatio: 0.4 };
    const layout = layoutBodyModel([para([{ ...run('a\tb'), fontFamily: 'Low Face' } as DocParagraph['runs'][number]])],
      section(), linearCtx(), {}, LIBREOFFICE, { 'low face': low });
    const line = (layout.pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!;
    expect(line.advancePt).toBeCloseTo(15.6, 6);
    expect(line.baselinePt).toBeCloseTo(20 + 8.4, 6);
    // A line holding only a tab keeps its face's box too.
    const tabOnly = layoutBodyModel([para([{ ...run('\t'), fontFamily: 'Low Face' } as DocParagraph['runs'][number]])],
      section(), linearCtx(), {}, LIBREOFFICE, { 'low face': low });
    const tabLine = (tabOnly.pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!;
    expect(tabLine.advancePt).toBeCloseTo(15.6, 6);
    expect(tabLine.baselinePt).toBeCloseTo(20 + 8.4, 6);
    // Without admitted face geometry the tab keeps the synthetic em box.
    const unknown = layoutBodyModel([para([{ ...run('\t'), fontFamily: 'Unknown Face' } as DocParagraph['runs'][number]])],
      section(), linearCtx(), {}, LIBREOFFICE, {});
    expect((unknown.pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!.baselinePt).toBeCloseTo(20 + 9.6, 6);
  });

  it('takes a mixed line\'s largest ascent and largest descent with its gap', () => {
    const [lines] = pages([para([run('ab', 6), run('cd', 24)])], LIBREOFFICE);
    // 0.8 x 24 above, 0.5 x 24 below.
    expect(lines![0]!.baselinePt).toBeCloseTo(20 + 19.2, 6);
    expect(lines![0]!.advancePt).toBeCloseTo(31.2, 6);
  });

  it('keeps the text at the top of a proportional line', () => {
    const [lines] = pages([para([run('One'), BR, run('Two')], auto(2))], LIBREOFFICE);
    expect(lines!.map((line) => line.baselinePt)).toEqual([20 + 9.6, 20 + 31.2 + 9.6].map((v) => expect.closeTo(v, 6)));
  });

  it('keeps another producer\'s fixed line off the Word exact baseline (WORD_EXACT_LINE_BASELINE)', () => {
    const exact30 = { rule: 'exact', value: 30, explicit: true } as LineSpacing;
    // A Word document: four fifths of the 30pt line.
    const [word] = pages([para([run('Fixed')], exact30)]);
    expect(word![0]!.baselinePt).toBeCloseTo(20 + 24, 6);
    // A LibreOffice-producer line without its own fixed-line placement
    // (`__lineExtraAbove`, as for vertical LibreOffice pages) keeps the centred box.
    const [other] = pages([para([run('Fixed')], exact30)], LIBREOFFICE);
    expect(other![0]!.advancePt).toBe(30);
    expect(other![0]!.baselinePt).toBeCloseTo(20 + (30 - 12) / 2 + 9.6, 6);
  });

  it('decides a fixed paragraph\'s line-box kind once, not once per line', () => {
    const keeps = vi.mocked(lineLayout.keepsWordLineBoxes);
    const calls = (count: number) => {
      const runs: DocParagraph['runs'] = [];
      for (let i = 0; i < count; i++) runs.push(run(`r${i}`), BR);
      keeps.mockClear();
      pages([para(runs, { rule: 'exact', value: 12, explicit: true } as LineSpacing)], LIBREOFFICE, 20000);
      return keeps.mock.calls.length;
    };
    // The count follows the paragraph's acquisitions, not its 50 or 100 lines.
    expect(calls(100)).toBe(calls(50));
  });

  it('places a proportional line below 100% as a fixed line of its height', () => {
    const [lines] = pages([para([run('Low')], auto(0.8), { __lineExtraAbove: true })], LIBREOFFICE);
    expect(lines![0]!.advancePt).toBeCloseTo(12.48, 6);
    expect(lines![0]!.baselinePt).toBeCloseTo(20 + 12.48 * 4 / 5, 6);
  });
});

describe('LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT', () => {
  // A 200 pt page with 20 pt margins: the text area ends at 180 pt. A
  // filler paragraph of fixed lines leaves `room` points above the bottom.
  const filler = (heightPt: number) => para([run('x')], { rule: 'exact', value: heightPt, explicit: true } as LineSpacing);
  const pageOf = (room: number, settings?: DocSettings) => {
    const body = [filler(160 - room), para([run('Probe'), BR, run('Next')], auto(2)), para([run('After')])];
    return pages(body, settings).map((lines) => lines.length);
  };

  it('keeps a line whose natural line fits, its extra space hanging below the margin', () => {
    // Probe takes its full 31.2 pt advance; Next needs its natural 15.6 pt.
    expect(pageOf(31.2 + 15.65, LIBREOFFICE)).toEqual([3, 1]);
    expect(pageOf(31.2 + 15.5, LIBREOFFICE)).toEqual([2, 2]);
  });

  it('gives an empty paragraph the allowance of a text line', () => {
    // The empty line (31.2 pt advance) stays when its 15.6 pt natural line
    // fits: After then starts page 2.
    const layout = (room: number) => layoutBodyModel([filler(160 - room), para([], auto(2)), para([run('After')])],
      section(), linearCtx(), {}, LIBREOFFICE, { 'gap face': GAP_FACE }).pages
      .map((page) => page.layers.body.filter((node) => node.kind === 'paragraph').length);
    expect(layout(15.65)).toEqual([2, 1]);
    expect(layout(15.5)).toEqual([1, 2]);
  });

  it('lets the extra space hang into a footnote area as into the margin', () => {
    // The note band (6 pt separator band and one 15.6 pt note line) starts
    // at 158.4 pt. Next carries the reference: it stays when its natural
    // line ends above the band, its extra 15.6 pt hanging into it, and the
    // body's flow charge ends at the band instead of claiming it.
    const reference = run('1', 12, { noteRef: { kind: 'footnote', id: '1' } });
    const layout = (room: number) => {
      const model = {
        body: [filler(160 - room), para([run('Probe'), BR, run('Next'), reference, BR, run('Third')], auto(2))],
        section: section(), headers: { default: null, first: null, even: null },
        footers: { default: null, first: null, even: null },
        footnotes: [{ id: '1', content: [para([run('', 12, { noteRef: { kind: 'footnote', id: '' } }), run('Note')])] }],
        endnotes: [], fontFamilyClasses: {}, settings: LIBREOFFICE,
      } as unknown as DocxDocumentModel;
      return layoutDocument(model, createLayoutServices(model, {
        measureContext: linearCtx(), localMetrics: { 'gap face': GAP_FACE },
      }), { currentDateMs: 0 });
    };
    // The probe starts at 111 pt: Probe's 31.2 pt and Next's natural
    // 15.6 pt end at 157.8 pt, 0.6 pt above the band.
    const fits = layout(69);
    const page = fits.pages[0]!;
    const probe = page.layers.body[1] as ParagraphLayout;
    const [band] = page.layers.notes;
    expect(probe.lines.length).toBe(2);
    expect(band!.flowBounds.yPt).toBeCloseTo(158.4, 6);
    const next = probe.lines[1]!;
    expect(next.bounds.yPt + 15.6).toBeLessThanOrEqual(158.4);
    expect(next.bounds.yPt + next.advancePt).toBeGreaterThan(158.4);
    expect(probe.flowBounds.yPt + probe.flowBounds.heightPt).toBeCloseTo(158.4, 6);
    // 1 pt less room: the natural line would end 0.4 pt inside the band,
    // so Next takes its note to the next page.
    const moved = layout(68);
    expect((moved.pages[0]!.layers.body[1] as ParagraphLayout).lines.length).toBe(1);
    expect(moved.pages[0]!.layers.notes).toEqual([]);
    expect(moved.pages[1]!.layers.notes.length).toBe(1);
  });

  it.each([
    { note: false, continuation: false },
    { note: true, continuation: false },
    { note: true, continuation: true },
  ])('cuts the space after before the hanging line (note $note, continuation $continuation)', ({ note, continuation }) => {
    // A completed two-line probe with 25 pt space after and contextual
    // spacing, followed by a paragraph of the same style. The region bottom
    // (the margin at 180 pt, or the note band at 158.4 pt) cuts the space
    // after first, so the following paragraph's collapse cannot rewind the
    // cursor into the hanging line: After starts the next page.
    const reference = note ? [run('1', 12, { noteRef: { kind: 'footnote', id: '1' } })] : [];
    const model = {
      body: [
        filler(91),
        para([run('Probe'), BR, run('Next'), ...reference], auto(2), { spaceAfter: 25, contextualSpacing: true, styleId: 'a' }),
        para([run('After')], null, { styleId: 'a' }),
      ],
      section: section(), headers: { default: null, first: null, even: null },
      footers: { default: null, first: null, even: null },
      footnotes: [{ id: '1', content: [para([run('', 12, { noteRef: { kind: 'footnote', id: '' } }), run('Note')])] }],
      endnotes: [], fontFamilyClasses: {}, settings: LIBREOFFICE,
    } as unknown as DocxDocumentModel;
    const layout = layoutDocument(model, createLayoutServices(model, {
      measureContext: linearCtx(), localMetrics: { 'gap face': GAP_FACE }, allowFootnoteContinuation: continuation,
    }), { currentDateMs: 0 });
    const [first, second] = layout.pages;
    const probe = first!.layers.body[1] as ParagraphLayout;
    expect(first!.layers.body).toHaveLength(2);
    expect(probe.lines.map((line) => line.bounds.yPt)).toEqual([111, 142.2].map((v) => expect.closeTo(v, 6)));
    const bottomPt = note ? 158.4 : 180;
    const flowEndPt = probe.flowBounds.yPt + probe.flowBounds.heightPt;
    expect(flowEndPt).toBeGreaterThanOrEqual(142.2 + 15.6);
    expect(flowEndPt).toBeLessThanOrEqual(bottomPt + 1e-6);
    expect((second!.layers.body[0] as ParagraphLayout).lines[0]!.bounds.yPt).toBeCloseTo(20, 6);
  });

  it.each([LIBREOFFICE, undefined])('judges the single line above a footer that raises the bottom (settings %#)', (settings) => {
    // A 30 pt footer on 20 pt margins: the text area ends at 170 pt. The
    // Word layout, a DOC file's too, and the LibreOffice one agree there.
    const linesOf = (room: number) => {
      const model = {
        body: [filler(150 - room), para([run('Probe')], auto(2)), para([run('After')])],
        section: section(), headers: { default: null, first: null, even: null },
        footers: {
          default: { body: [para([run('Footer')], { rule: 'exact', value: 30, explicit: true } as LineSpacing)] },
          first: null, even: null,
        },
        footnotes: [], endnotes: [], fontFamilyClasses: {}, settings,
      } as unknown as DocxDocumentModel;
      return layoutDocument(model, createLayoutServices(model, {
        measureContext: linearCtx(), localMetrics: { 'gap face': GAP_FACE },
      }), { currentDateMs: 0 }).pages.map((page) => page.layers.body.length);
    };
    expect(linesOf(15.65)).toEqual([2, 1]);
    expect(linesOf(15.5)).toEqual([1, 2]);
  });

  it('balances columns by whole lines, whether or not a last line hangs', () => {
    const columns = { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] };
    for (let height = 200; height >= 180; height -= 4) {
      const body = [
        para(Array.from({ length: 7 }, (_, index) => (index ? [BR, run(`L${index}`)] : [run('L0')])).flat(), auto(2)),
        { type: 'sectionBreak', kind: 'continuous', columns, geom: section(height), titlePage: false } as unknown as BodyElement,
        para([run('End')], { rule: 'exact', value: 1, explicit: true } as LineSpacing),
      ];
      const [page] = layoutBodyModel(body, { ...section(height), sectionStart: 'continuous' } as SectionProps,
        linearCtx(), {}, LIBREOFFICE, { 'gap face': GAP_FACE }).pages;
      const lines = page!.layers.body.flatMap((node) => (node.kind === 'paragraph' ? node.lines : []))
        .filter((line) => line.advancePt > 2);
      const first = lines.filter((line) => line.bounds.xPt < 100).length;
      expect([height, first, lines.length - first]).toEqual([height, 4, 3]);
    }
  });

  it('leaves DOCX lines to WORD_AUTO_MULTIPLE_LINE_PAGE_FIT', () => {
    // Next's Word single line (1.3 em, 15.6 pt) decides, as LibreOffice's
    // natural line does here (word-auto-multiple-line-page-fit.test.ts).
    expect(pageOf(31.2 + 15.65)).toEqual([3, 1]);
    expect(pageOf(31.2 + 15.5)).toEqual([2, 2]);
  });
});

describe('LIBREOFFICE_GRID_LINE_CELLS', () => {
  // A 14 pt grid. The low face's 12 pt box is 13.2 pt high (0.7 and 0.4 em),
  // the gap face's 15.6 pt (0.8 and 0.5 em).
  const LOW: ResolvedFontMetric = { ...GAP_FACE, family: 'Low Face', requestedFamily: 'Low Face',
    sourceIdentity: 'test-resource:low-face', normalAscentRatio: 0.7, normalDescentRatio: 0.2, normalLineGapRatio: 0.2 };
  const low = (text: string, size = 12, extra: Partial<DocxTextRun> = {}) => run(text, size, { fontFamily: 'Low Face', ...extra });
  const advances = (runs: DocParagraph['runs'], settings: object, extra: object = {}) => {
    const page = { ...section(), docGridType: 'lines', docGridLinePitch: 14 };
    const layout = layoutBodyModel([para(runs, null, extra), para([run('After', 1)])], page as SectionProps, linearCtx(), {},
      settings as DocSettings, { 'gap face': GAP_FACE, 'low face': LOW });
    const [first, after] = layout.pages[0]!.layers.body as ParagraphLayout[];
    return { lines: first!.lines.map((line) => [line.advancePt, line.baselinePt]), heightPt: after!.flowBounds.yPt - first!.flowBounds.yPt };
  };
  const PRODUCER = { ...LIBREOFFICE, __plainFontLineBoxes: true };

  it('counts the cells of the whole line, whatever its script', () => {
    // 13.2 pt in one cell, centred.
    expect(advances([low('\u6f22')], PRODUCER).lines).toEqual([[14, expect.closeTo(20 + 0.4 + 8.4, 6)]]);
    // Latin text of the taller face beside it: 9.6 above and 6 below.
    expect(advances([low('\u6f22'), run('ab')], PRODUCER).lines).toEqual([[28, expect.closeTo(20 + 6.2 + 9.6, 6)]]);
    expect(advances([run('ab')], PRODUCER).lines).toEqual([[28, expect.closeTo(20 + 6.2 + 9.6, 6)]]);
    // Two boxes of 13.2 pt, one raised by 6 pt: 19.2 pt together.
    expect(advances([low('\u6f22'), low('a', 12, { position: 6 } as Partial<DocxTextRun>)], PRODUCER).lines[0]![0]).toBe(28);
    // The anchor of a floating object adds nothing beside text.
    const anchor = { type: 'anchorHost', fontSize: 24, fontFamily: 'Gap Face', bold: false, italic: false } as unknown as DocParagraph['runs'][number];
    expect(advances([anchor, low('\u6f22')], PRODUCER).lines[0]![0]).toBe(14);
    // MsWordCompGridMetrics adds nothing on the grid.
    expect(advances([low('\u6f22')], { ...PRODUCER, __libreOfficeMsWordGridMetrics: true }).lines[0]![0]).toBe(14);
  });

  it('gives an empty start-aligned paragraph one cell whatever its size', () => {
    const height = (extra: object) => advances([], PRODUCER, { defaultFontSize: 30, ...extra }).heightPt;
    expect(height({})).toBeCloseTo(14, 6);
    // 39 pt of the mark, aligned otherwise.
    expect(height({ alignment: 'center' })).toBeCloseTo(42, 6);
  });

  it('leaves Word\'s cells alone', () => {
    // Word gives the mark the cells of its size.
    expect(advances([], {}, { defaultFontSize: 30 }).heightPt).toBeCloseTo(42, 6);
  });
});

describe('LIBREOFFICE_PAGE_GRID_START', () => {
  // A 14 pt grid from the body top at 20 pt; a line of the low face (13.2 pt) takes one cell.
  const LOW: ResolvedFontMetric = { ...GAP_FACE, family: 'Low Face', requestedFamily: 'Low Face',
    sourceIdentity: 'test-resource:low-face', normalAscentRatio: 0.7, normalDescentRatio: 0.2, normalLineGapRatio: 0.2 };
  const PRODUCER = { ...LIBREOFFICE, __plainFontLineBoxes: true } as unknown as DocSettings;
  const p = (text: string, extra: object = {}, spacing: LineSpacing | null = null) =>
    para([run(text, 12, { fontFamily: 'Low Face' })], spacing, extra);
  const table = (rows: BodyElement[][][], extra: object = {}, pad = 3): BodyElement => ({
    type: 'table', colWidths: rows[0]!.map(() => 40), borders: { top: null, right: null, bottom: null, left: null, insideH: null, insideV: null },
    cellMarginTop: pad, cellMarginRight: 0, cellMarginBottom: pad, cellMarginLeft: 0, jc: 'left',
    rows: rows.map((cells) => ({ isHeader: false, rowHeight: null, rowHeightRule: 'auto', cells: cells.map((content) => ({
      content, colSpan: 1, vMerge: null, borders: { top: null, right: null, bottom: null, left: null, insideH: null, insideV: null },
      background: null, vAlign: 'top', widthPt: 40, ...extra,
    })) })),
  }) as unknown as BodyElement;
  /** First line tops from the body top by text, on later pages after the page's index. */
  const tops = (body: BodyElement[], settings = PRODUCER, page: object = {}) => {
    const layout = layoutBodyModel(body, { ...section(), docGridType: 'lines', docGridLinePitch: 14, ...page } as SectionProps,
      linearCtx(), {}, settings, { 'gap face': GAP_FACE, 'low face': LOW });
    const found: Record<string, string | number> = {};
    const visit = (block: LayoutBlock, dyPt: number, pageIndex: number): void => {
      if (block.kind === 'paragraph') {
        const [line] = block.lines;
        if (!line) return;
        const text = line.placements.map((item) => ('text' in item ? item.text : '')).join('');
        const topPt = Math.round((line.bounds.yPt + dyPt - 20) * 100) / 100;
        found[text] = pageIndex ? `${pageIndex}:${topPt}` : topPt;
      } else for (const row of block.rows) for (const cell of row.cells) for (const child of cell.blocks) {
        visit(child.layout as LayoutBlock, dyPt + cell.flowBounds.yPt + child.offsetPt - child.layout.flowBounds.yPt, pageIndex);
      }
    };
    layout.pages.forEach((page, index) => { for (const block of page.layers.body as LayoutBlock[]) visit(block, 0, index); });
    return found;
  };

  it('starts paragraphs on a line of the grid, after their spacing and border', () => {
    expect(tops([p('a', { spaceBefore: 3 }), p('b'), p('c', { spaceBefore: 1 }), p('d', {}, { rule: 'exact', value: 9 } as LineSpacing), p('e')]))
      .toEqual({ a: 14, b: 28, c: 56, d: 70, e: 84 });
    const edge = { style: 'single', color: '000000', width: 1, space: 2 };
    expect(tops([p('a', { borders: { top: edge, bottom: edge, left: edge, right: edge, between: null } }), p('b')])).toEqual({ a: 14, b: 42 });
    // Not a paragraph off the grid, and nothing in a document of Word's.
    expect(tops([p('a', {}, { rule: 'exact', value: 9 } as LineSpacing), p('b', { snapToGrid: false }), p('c')])).toEqual({ a: 0, b: 9, c: 28 });
    expect(tops([p('a', { spaceBefore: 3 }), p('b')], {} as DocSettings).a).not.toBe(14);
  });

  it('puts the extra space of a proportional line below its cells', () => {
    expect(tops([p('a', {}, { rule: 'auto', value: 1.5 } as LineSpacing), p('b')])).toEqual({ a: 0, b: 28 });
    const layout = layoutBodyModel([p('a', {}, { rule: 'auto', value: 1.5 } as LineSpacing)],
      { ...section(), docGridType: 'lines', docGridLinePitch: 14 } as SectionProps, linearCtx(), {}, PRODUCER, { 'low face': LOW });
    // 13.2 pt centred in the first 14 pt.
    expect((layout.pages[0]!.layers.body[0] as ParagraphLayout).lines[0]!.baselinePt).toBeCloseTo(20 + 0.4 + 8.4, 6);
  });

  it('counts an empty paragraph that holds a bookmark as text', () => {
    const heightTo = (extra: object) => tops([para([], null, { defaultFontSize: 20, ...extra }), p('b')]).b;
    expect(heightTo({})).toBe(14);
    expect(heightTo({ bookmarks: ['x'] })).toBe(28);
  });

  it('starts tables, the text of their cells and nested tables on the grid', () => {
    // The table at 14 (after 9); its cells' text at 17 and 45, so 28 and 56.
    expect(tops([p('a', {}, { rule: 'exact', value: 9 } as LineSpacing), table([[[p('b')]], [[p('c')]]]), p('d')]))
      .toEqual({ a: 0, b: 28, c: 56, d: 84 });
    // The nested table starts at 14, its text at 28.
    expect(tops([table([[[table([[[p('b')]]]), p('c')]]]), p('d')])).toEqual({ b: 28, c: 56, d: 84 });
    expect(tops([table([[[p('b')]], [[p('c')]]])], {} as DocSettings).b).toBe(3);
  });

  it('does not move what stands on a grid line but for rounding', () => {
    for (const offsetPt of [14 * 7 - 1e-12, 14 * 7 - 0.02, 14 * 7, 14 * 7 + 1e-12, 14 * 7 + 0.02]) {
      expect(pageGridGapPt(offsetPt, 14)).toBe(0);
    }
    expect(pageGridGapPt(14 * 7 + 0.05, 14)).toBeCloseTo(13.95, 9);
  });

  it('starts the rows of each page from the top of that page', () => {
    const rows = 'abcdefg'.split('').map((text) => [[p(text)]]);
    // Rows of 31 pt: text at 14, 42, 70 and 98 on a page of 130 pt.
    expect(tops([table(rows)], PRODUCER, { pageHeight: 170 })).toEqual({
      a: 14, b: 42, c: 70, d: 98, e: '1:14', f: '1:42', g: '1:70',
    });
  });

  it('goes on inside a row on the next page', () => {
    const spaced = 'abcdef'.split('').map((text) => p(text, { spaceBefore: 3 }));
    expect(tops([table([[spaced], [[p('g')]]])], PRODUCER, { pageHeight: 130 })).toEqual({
      a: 14, b: 42, c: 70, d: '1:14', e: '1:42', f: '1:70', g: '2:14',
    });
  });
});
