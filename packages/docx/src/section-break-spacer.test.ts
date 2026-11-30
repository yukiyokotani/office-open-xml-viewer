import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, SectionProps } from './types';

// WORD_CONTINUOUS_SECTION_MARK_SPACING (observed Office behaviour, not
// ECMA-376): an EMPTY paragraph that carries the properties of a section
// followed by a continuous start takes no space at all, whatever its own
// spacing; across it the previous paragraph keeps its space after and the
// first paragraph of the new section keeps its space before. Windows Word
// controls of #2405 vary the mark's before/after, line and size. A normal
// empty paragraph (not followed by a section break) keeps its line and before.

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

  // NEW-b (leadsCollapsedRun): the empty paragraph that begins the section-break
  // run (immediately before the collapsed spacer) sits FLUSH below the preceding
  // paragraph — its space-after is dropped (sample-12: "[Format…]"'s 6pt after
  // vanishes, placing the heading at Word's 446pt). No-op when not collapsing.
  it('drops the previous paragraph space-after when an empty run leads into a collapsed spacer', async () => {
    const mk = (aAfter: number): BodyElement[] => [
      para('A', 0, aAfter) as unknown as BodyElement, // A carries a space-after
      para('') as unknown as BodyElement, // empty-run start (inkless), leads the spacer
      para('') as unknown as BodyElement, // spacer before=0 → collapses
      { type: 'sectionBreak', kind: 'continuous', geom: MATCHING_SECTION_GEOMETRY } as unknown as BodyElement,
      para('B') as unknown as BodyElement,
    ];
    const bNoAfter = await baselineOf(mk(0), 'B');
    const bBigAfter = await baselineOf(mk(40), 'B');
    // A's 40pt space-after is dropped at the section-break run, so B does NOT move
    // down — it stays within rounding of the no-after case.
    expect(bBigAfter - bNoAfter).toBeCloseTo(0, 1);
  });
});
