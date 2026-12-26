import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, SectionProps } from './types';

// WORD_CONTINUOUS_SECTION_MARK_SPACING (observed Office behaviour, not
// ECMA-376): an EMPTY paragraph that carries the properties of a section
// followed by a continuous start takes no space at all, whatever its own
// spacing; across it the previous paragraph keeps its space after and the
// first paragraph of the new section its space before less the mark's space
// after. Windows Word controls of #2405 vary the mark's before/after, line and
// size. A normal empty paragraph (not followed by a section break) keeps its line and before.

interface Call { text: string; y: number; }

function makeRecordingCanvas(): { canvas: HTMLCanvasElement; calls: Call[] } {
  let font = '10px serif';
  const calls: Call[] = [];
  const ctx = {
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
    save() {}, restore() {}, beginPath() {}, closePath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fill() {}, fillRect() {},
    strokeRect() {}, clip() {}, rect() {}, scale() {}, translate() {}, rotate() {},
    setLineDash() {}, clearRect() {}, arc() {}, quadraticCurveTo() {},
    bezierCurveTo() {}, createLinearGradient() { return { addColorStop() {} }; },
    drawImage() {},
    fillText(s: string, _x: number, y: number) { calls.push({ text: s, y }); },
    strokeText(s: string, _x: number, y: number) { calls.push({ text: s, y }); },
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = { width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx };
  return { canvas: canvas as unknown as HTMLCanvasElement, calls };
}

function para(text: string, spaceBefore = 0, spaceAfter = 0): DocParagraph {
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore, spaceAfter, lineSpacing: null,
    numbering: null, tabStops: [],
    runs: text
      ? [{
          type: 'text', text, bold: false, italic: false, underline: false,
          strikethrough: false, fontSize: 10, color: null, fontFamily: 'Times New Roman',
          fontFamilyEastAsia: '', isLink: false, background: null, vertAlign: null, hyperlink: null,
        } as DocParagraph['runs'][number]]
      : [],
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
  } as unknown as DocParagraph;
}

const MATCHING_SECTION_GEOMETRY = {
  pageWidth: 400, pageHeight: 600,
  marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
  headerDistance: 4, footerDistance: 4,
};

function docOf(body: BodyElement[]): DocxDocumentModel {
  const section: SectionProps = {
    ...MATCHING_SECTION_GEOMETRY, titlePage: false, evenAndOddHeaders: false,
    // The final section (containing B) starts CONTINUOUS so the section break is
    // not a page break and B stays on page 0 (§17.6.22 — the break is governed by
    // the FOLLOWING section's start type).
    sectionStart: 'continuous',
  } as SectionProps;
  return {
    section,
    body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
  } as unknown as DocxDocumentModel;
}

async function baselineOf(body: BodyElement[], text: string): Promise<number> {
  const { canvas, calls } = makeRecordingCanvas();
  await renderDocumentToCanvas(docOf(body), canvas, 0, { dpr: 1, width: 400 });
  const c = calls.find((k) => k.text === text);
  expect(c, `expected to paint ${text}`).toBeDefined();
  return (c as Call).y;
}

const SPACER_BEFORE = 20;

describe('section-break spacer suppresses spacing-before (Word/LibreOffice interop)', () => {
  it('an empty paragraph followed by a continuous section break takes no line or before', async () => {
    // [A] [empty before=20] [sectionBreak continuous] [B]
    const spacerBody: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('', SPACER_BEFORE) as unknown as BodyElement,
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    // Control: same, but the empty paragraph is NOT followed by a section break,
    // so it is a normal empty paragraph and keeps its 20pt before.
    const controlBody: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('', SPACER_BEFORE) as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];

    const aSpacer = await baselineOf(spacerBody, 'A');
    const bSpacer = await baselineOf(spacerBody, 'B');
    const aControl = await baselineOf(controlBody, 'A');
    const bControl = await baselineOf(controlBody, 'B');
    const bAdjacent = await baselineOf([para('A'), para('B')] as unknown as BodyElement[], 'B');

    // 'A' is at the same place in both (nothing above it changed).
    expect(aSpacer).toBeCloseTo(aControl, 3);
    // The control lays out the empty paragraph's 20pt before and its line;
    // the collapsed mark takes neither, so B sits right below A.
    expect(bSpacer).toBeCloseTo(bAdjacent, 3);
    expect(bControl - bSpacer).toBeGreaterThan(SPACER_BEFORE + 6);
  });

  it('collapses the mark whatever its spacing and keeps the surrounding spacing', async () => {
    const withMark = (markBefore: number, markAfter: number, aAfter: number, bBefore: number) => [
      para('A', 0, aAfter),
      para('', markBefore, markAfter),
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY },
      para('B', bBefore),
    ] as unknown as BodyElement[];
    const reference = await baselineOf(withMark(0, 0, 0, 0), 'B');
    for (const [before, after] of [[20, 0], [0, 10], [50, 10]] as const) {
      expect(await baselineOf(withMark(before, after, 0, 0), 'B')).toBeCloseTo(reference, 3);
    }
    // Word paints no number, border or shading of the mark and starts no
    // page for its pageBreakBefore (#2405 decorated-mark controls).
    const decorated = withMark(22, 0, 0, 0);
    decorated[1] = {
      ...(decorated[1] as unknown as DocParagraph),
      pageBreakBefore: true,
      shading: 'FFFF00',
    } as unknown as BodyElement;
    expect(await baselineOf(decorated, 'B')).toBeCloseTo(reference, 3);
    // The previous after and the follower before both apply across the
    // section start (20 + 12), unlike the max of an ordinary paragraph gap.
    expect(await baselineOf(withMark(22, 0, 20, 12), 'B') - reference).toBeCloseTo(32, 3);
  });

  it('suppresses when the break MARKER is nextPage but the section resolves continuous (§17.6.22 — sample-13 shape)', async () => {
    // sample-13: the sectPr-bearing spacer's break marker is kind="nextPage", yet
    // the FOLLOWING section starts continuous (docOf sets section.sectionStart),
    // so the EFFECTIVE break is continuous and the spacer's before is dropped. Two
    // empty paragraphs like the real doc; the SECOND (immediately before the break)
    // is the spacer whose before collapses against the first.
    const body: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('', SPACER_BEFORE) as unknown as BodyElement, // empty 1
      para('', SPACER_BEFORE) as unknown as BodyElement, // empty 2 = spacer
      // Author the outgoing page box explicitly so this test isolates the
      // resolved continuous boundary; §17.6.22 does not let a non-continuous
      // section inherit omitted geometry from the following section.
      { type: 'sectionBreak', kind: 'nextPage', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    const control: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('', SPACER_BEFORE) as unknown as BodyElement,
      para('', SPACER_BEFORE) as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    const bBody = await baselineOf(body, 'B');
    const bWithoutMark = await baselineOf([
      para('A'), para('', SPACER_BEFORE), para('B'),
    ] as unknown as BodyElement[], 'B');
    // …but the section resolves continuous, so the SECOND empty (the mark)
    // takes no space while the first keeps its line and before.
    expect(bBody).toBeCloseTo(bWithoutMark, 3);
  });

  it('a NON-empty paragraph followed by a section break keeps its before (only empty spacers are suppressed)', async () => {
    // The section-ending paragraph here has text, so it is not an inkless spacer.
    const withText: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('X', SPACER_BEFORE) as unknown as BodyElement,
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    const control: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('X', SPACER_BEFORE) as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    const xWith = await baselineOf(withText, 'X');
    const xControl = await baselineOf(control, 'X');
    // The non-empty paragraph keeps its before regardless of the following break.
    expect(xWith).toBeCloseTo(xControl, 1);
  });
});

describe('collapsed continuous-section spacer — Word section-mark collapse (sample-12)', () => {
  // A continuous-section spacer renders NO paragraph-mark line box (sample-12 —
  // Word shows ONE blank line, not two, and the heading sits ~24pt higher),
  // with or without a space-before of its own (#2405 Windows Word controls).
  it('a continuous spacer drops its mark line with and without a space before', async () => {
    const collapse: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('') as unknown as BodyElement, // spacer before=0 → collapses (no line box)
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    const keepBox: BodyElement[] = [
      para('A') as unknown as BodyElement,
      para('', SPACER_BEFORE) as unknown as BodyElement, // spacer before>0 → keeps its line box
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    const aCollapse = await baselineOf(collapse, 'A');
    const bCollapse = await baselineOf(collapse, 'B');
    const aKeep = await baselineOf(keepBox, 'A');
    const bKeep = await baselineOf(keepBox, 'B');
    // 'A' is unchanged in both (nothing above it differs).
    expect(aCollapse).toBeCloseTo(aKeep, 3);
    // Neither spacer adds a mark line or its before.
    expect(bKeep).toBeCloseTo(bCollapse, 3);
  });

  // The space after of the collapsed mark folds with the space before of the
  // paragraph that opens the section; that of the text above stays.
  it('folds the space after of the mark with the first space before of the new section', async () => {
    const mk = (textAfter: number, markAfter: number, before: number): BodyElement[] => [
      para('A', 0, textAfter) as unknown as BodyElement,
      para('') as unknown as BodyElement,
      para('', 0, markAfter) as unknown as BodyElement,
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B', before) as unknown as BodyElement,
    ];
    const plain = await baselineOf(mk(0, 0, 0), 'B');
    const distance = async (...spaces: [number, number, number]) => await baselineOf(mk(...spaces), 'B') - plain;
    expect(await distance(40, 0, 0)).toBeCloseTo(40, 1);
    expect(await distance(40, 6, 0)).toBeCloseTo(40, 1);
    expect(await distance(40, 6, 12)).toBeCloseTo(46, 1);
    expect(await distance(40, 14, 12)).toBeCloseTo(40, 1);
  });

  it('folds the space after of a text paragraph that ends the section', async () => {
    const mk = (after: number, before: number): BodyElement[] => [
      para('A', 0, after) as unknown as BodyElement,
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B', before) as unknown as BodyElement,
    ];
    const plain = await baselineOf(mk(0, 0), 'B');
    // docx-097-column-top-spacing: the opening heading stands at the region top.
    expect(await baselineOf(mk(12, 12), 'B') - plain).toBeCloseTo(12, 1);
    expect(await baselineOf(mk(72, 12), 'B') - plain).toBeCloseTo(72, 1);
  });

  it('folds the space before at an overflowed column top with the text above it, not with the mark', async () => {
    const geometry = { ...MATCHING_SECTION_GEOMETRY, pageHeight: 200 };
    const opening = async (markAfter: number, columnAfter: number, before: number) => {
      const doc = docOf([
        para('A') as unknown as BodyElement,
        para('', 0, markAfter) as unknown as BodyElement,
        { type: 'sectionBreak', kind: 'continuous', geom: geometry } as unknown as BodyElement,
        para('B', 12) as unknown as BodyElement,
        ...Array.from({ length: 13 }, () => para('x') as unknown as BodyElement),
        para('L', 0, columnAfter) as unknown as BodyElement,
        para('C', before) as unknown as BodyElement,
      ]);
      Object.assign(doc.section, geometry, {
        columns: { count: 2, spacePt: 10, equalWidth: true, sep: false, cols: [] },
      });
      const { canvas, calls } = makeRecordingCanvas();
      await renderDocumentToCanvas(doc, canvas, 0, { dpr: 1, width: 400 });
      const y = (text: string) => calls.find((call) => call.text === text)!.y;
      expect(y('L')).toBeGreaterThan(y('C'));
      return y('C') - y('A');
    };
    // Windows Word, relative to the region top controls.
    const top = await opening(0, 6, 0);
    expect(await opening(0, 0, 12) - top).toBeCloseTo(12, 1);
    expect(await opening(6, 0, 12) - top).toBeCloseTo(12, 1);
    expect(await opening(0, 6, 12) - top).toBeCloseTo(6, 1);
    expect(await opening(6, 6, 12) - top).toBeCloseTo(6, 1);
    expect(await opening(14, 10, 12) - top).toBeCloseTo(2, 1);
    expect(await opening(0, 14, 12) - top).toBeCloseTo(0, 1);
  });

  // Windows Word controls: 0, 10 and 30pt after against 24pt before keep 24, 14
  // and 0pt at the page top.
  it.each([
    ['a nextPage section', 14, true, 'nextPage', false, [24, 14, 0]],
    ['a nextPage section', 15, true, 'nextPage', false, [24, 14, 0]],
    ['pageBreakBefore in a continuous section', 14, true, 'continuous', true, [24, 14, 0]],
    ['pageBreakBefore in a continuous section', 15, true, 'continuous', true, [24, 14, 0]],
    ['pageBreakBefore alone', 14, false, 'continuous', true, [24, 14, 0]],
    ['pageBreakBefore alone', 15, false, 'continuous', true, [0, 0, 0]],
  ] as const)('keeps the unfolded space before at the page top of %s in mode %i', async (
    _, mode, section, sectionStart, pageBreakBefore, expected,
  ) => {
    const top = async (after: number, before: number) => {
      const doc = docOf([
        para('A', 0, after) as unknown as BodyElement,
        ...(section
          ? [{ type: 'sectionBreak', kind: sectionStart, geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement]
          : []),
        { ...para('B', before), pageBreakBefore } as unknown as BodyElement,
      ]);
      doc.section = { ...doc.section, sectionStart } as typeof doc.section;
      Object.assign(doc, { settings: { compatibilityMode: mode } });
      const { canvas, calls } = makeRecordingCanvas();
      await renderDocumentToCanvas(doc, canvas, 1, { dpr: 1, width: 400 });
      return calls.find((call) => call.text === 'B')!.y;
    };
    const plain = await top(0, 0);
    for (const [index, after] of [0, 10, 30].entries()) {
      expect(await top(after, 24) - plain).toBeCloseTo(expected[index]!, 1);
    }
  });
});
