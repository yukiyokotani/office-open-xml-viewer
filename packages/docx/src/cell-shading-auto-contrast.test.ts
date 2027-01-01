import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocTable,
  DocTableCell,
  DocTableRow,
  DocxDocumentModel,
  DocxTextRun,
  SectionProps,
} from './types';

// ECMA-376 §17.3.2.6 — `<w:color w:val="auto"/>` (or no color anywhere in the
// style hierarchy) means the consumer picks a color that CONTRASTS with the
// background BEHIND the run. The synthetic case below uses a table cell with a
// near-black fill and a run with no authored color. The run has no run-level
// `<w:shd>`, so the effective background is the CELL shading and must be folded
// into the auto-contrast decision.
//
// These tests capture the canvas fillStyle at each fillText so the glyph color is
// asserted directly (autoContrastColor's own black/white math is unit-tested in
// core/shape/paint.test.ts; here we prove the CELL background reaches it).

interface DrawnGlyph { text: string; style: string }

function makeRecordingCanvas(): { canvas: HTMLCanvasElement; glyphs: DrawnGlyph[] } {
  const glyphs: DrawnGlyph[] = [];
  let font = '16px Arial';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '16');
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
    save() {}, restore() {}, beginPath() {}, closePath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fill() {}, clip() {}, rect() {},
    scale() {}, translate() {}, setLineDash() {}, drawImage() {}, clearRect() {},
    arc() {}, quadraticCurveTo() {}, bezierCurveTo() {},
    createLinearGradient() { return { addColorStop() {} }; },
    fillRect() {}, strokeRect() {}, strokeText() {},
    fillText(text: string) {
      if (text.trim()) glyphs.push({ text, style: String(this.fillStyle).toUpperCase() });
    },
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = {
    width: 0, height: 0, style: {} as Record<string, string>,
    getContext: () => ctx,
  };
  return { canvas: canvas as unknown as HTMLCanvasElement, glyphs };
}

function textRun(text: string, extra: Partial<DocxTextRun> = {}): DocxTextRun {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 16, color: null, fontFamily: 'Arial', fontFamilyEastAsia: 'Arial',
    isLink: false, background: null, vertAlign: null, hyperlink: null,
    ...extra,
  };
}

function cellPara(run: DocxTextRun, shading?: string | null): DocParagraph {
  return {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [{ type: 'text', ...run } as DocParagraph['runs'][number]],
    defaultFontSize: 16, defaultFontFamily: 'Arial', widowControl: false,
    shading: shading ?? null,
  } as DocParagraph;
}

function cell(content: DocParagraph[], background: string | null): DocTableCell {
  return {
    content: content.map((p) => ({ type: 'paragraph', ...p })) as unknown as DocTableCell['content'],
    colSpan: 1, vMerge: null,
    borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
    background,
    vAlign: 'top', widthPt: null,
  } as DocTableCell;
}

function tableDoc(cells: DocTableCell[]): DocxDocumentModel {
  const rows: DocTableRow[] = [{ cells, rowHeight: null, rowHeightRule: null, isHeader: false } as unknown as DocTableRow];
  const table: DocTable = {
    colWidths: cells.map(() => 100),
    rows,
    borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
    cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left',
  } as unknown as DocTable;
  return {
    section: {
      pageWidth: 400, pageHeight: 400,
      marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body: [{ type: 'table', ...table } as unknown as BodyElement],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { Arial: 'swiss' },
  } as unknown as DocxDocumentModel;
}

async function renderGlyphs(cells: DocTableCell[]): Promise<DrawnGlyph[]> {
  const { canvas, glyphs } = makeRecordingCanvas();
  await renderDocumentToCanvas(tableDoc(cells), canvas, 0, { dpr: 1, width: 400 });
  return glyphs;
}

describe('auto text color folds in table-cell shading (§17.3.2.6)', () => {
  it('paints a color-less run white inside a near-black cell', async () => {
    // The run has NO `<w:color>` element anywhere in the
    // style hierarchy, so the parser resolves color=null AND colorAuto=false
    // (styles.rs: an absent element is pure inherit; explicit w:val="auto" is the
    // only colorAuto producer). §17.3.2.6: "If this element is never applied in
    // the style hierarchy, then the characters are set to allow the consumer to
    // automatically choose an appropriate color based on the background color
    // behind the run's content" — the never-applied state IS auto. A resolved-null
    // run on a dark cell fill must therefore paint white.
    // (An earlier revision of this test hardcoded colorAuto: true — a state the
    // parser-realistic shape never produces — which validated the renderer
    // branch while hiding that the never-authored case was unreachable. Keep
    // this case on the parser-realistic shape: color null, colorAuto absent.)
    const glyphs = await renderGlyphs([
      cell([cellPara(textRun('X'))], '0C0C0C'),
    ]);
    const g = glyphs.find((x) => x.text.includes('X'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#FFFFFF');
  });

  it('paints an EXPLICIT `w:color w:val="auto"` run WHITE inside a near-black cell', async () => {
    // The explicit-auto spelling (parser: color=null + colorAuto=true) takes the
    // same contrast path as the never-applied state.
    const glyphs = await renderGlyphs([
      cell([cellPara(textRun('A', { colorAuto: true }))], '0C0C0C'),
    ]);
    const g = glyphs.find((x) => x.text.includes('A'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#FFFFFF');
  });

  it('keeps a color-less run BLACK inside a light cell (fill=D9D9D9)', async () => {
    // The neighbouring light-grey header cells: the contrast pick against a light
    // fill stays black (no inversion) — pixel-identical to the previous default.
    const glyphs = await renderGlyphs([
      cell([cellPara(textRun('Y'))], 'D9D9D9'),
    ]);
    const g = glyphs.find((x) => x.text.includes('Y'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#000000');
  });

  it('keeps a color-less UN-shaded run on the defaultTextColor option (no contrast rerouting)', async () => {
    // A run with no color AND no background anywhere must NOT be rerouted through
    // the contrast pick (which hard-codes black): it stays on the public
    // `defaultTextColor` render option. §17.3.2.6's "appropriate color against the
    // page background" for an unshaded run IS the application default text color.
    const { canvas, glyphs } = makeRecordingCanvas();
    await renderDocumentToCanvas(
      tableDoc([cell([cellPara(textRun('D'))], null)]), canvas, 0,
      { dpr: 1, width: 400, defaultTextColor: '#123456' },
    );
    const g = glyphs.find((x) => x.text.includes('D'));
    expect(g).toBeDefined();
    expect(g?.style.toUpperCase()).toBe('#123456');
  });

  it('lets an EXPLICIT run color win over the cell-shading contrast pick', async () => {
    // A run with an explicit color is not "auto" — the cell fill must NOT override
    // it (only auto folds in the background). Red stays red on black.
    const glyphs = await renderGlyphs([
      cell([cellPara(textRun('Z', { color: 'FF0000' }))], '0C0C0C'),
    ]);
    const g = glyphs.find((x) => x.text.includes('Z'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#FF0000');
  });

  // Word's PDF: black from a luma of 60 on. The shared picker (128), which
  // run shading keeps, would paint all but the last of these white.
  it.each([
    ['3B3B3B', '#FFFFFF', '#FFFFFF'], ['3C3C3C', '#000000', '#FFFFFF'],
    ['C00000', '#FFFFFF', '#FFFFFF'], ['0070C0', '#000000', '#FFFFFF'],
    ['008000', '#000000', '#FFFFFF'], ['C0C0C0', '#000000', '#000000'],
  ])('changes automatic text at a luma of 60 on cell and paragraph shading (%s)', async (fill, onShading, onRun) => {
    const glyphs = await renderGlyphs([
      cell([cellPara(textRun('C'))], fill), cell([cellPara(textRun('P'), fill)], null),
      cell([cellPara(textRun('R', { background: fill }))], null),
    ]);
    expect(glyphs.map((x) => [x.text, x.style])).toEqual([['C', onShading], ['P', onShading], ['R', onRun]]);
  });

  it('prefers RUN shading over cell shading for the auto contrast (run fill wins)', async () => {
    // A run-level light `<w:shd>` inside a dark cell: the background immediately
    // behind the glyphs is the RUN fill, so auto contrasts against THAT (stays
    // black on the light run fill), not the cell.
    const glyphs = await renderGlyphs([
      cell([cellPara(textRun('W', { colorAuto: true, background: 'FFFFFF' }))], '0C0C0C'),
    ]);
    const g = glyphs.find((x) => x.text.includes('W'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#000000');
  });
  it('contrasts automatic text with a highlight that covers dark run shading', async () => {
    // §17.3.2.15 highlight paints over §17.3.2.32 run shading, so the
    // visible colour behind the glyphs is the white highlight.
    const g = (await renderGlyphs([
      cell([cellPara(textRun('H', { colorAuto: true, background: '000000', highlight: 'white' }))], null),
    ])).find((x) => x.text.includes('H'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#000000');
  });
  it('keeps automatic text black on a pct50 #7F7F7F auto-fill composite (docx-037 Word PDFs)', async () => {
    const run = {
      ...textRun('P', { colorAuto: true, background: '7F7F7F' }),
      __typographyAcquisition: { autoFillShading: true },
    } as DocxTextRun;
    const g = (await renderGlyphs([cell([cellPara(run)], null)])).find((x) => x.text.includes('P'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#000000');
  });

  it('keeps the shared contrast picker on an explicit #7F7F7F fill', async () => {
    const g = (await renderGlyphs([
      cell([cellPara(textRun('Q', { colorAuto: true, background: '7F7F7F' }))], null),
    ])).find((x) => x.text.includes('Q'));
    expect(g).toBeDefined();
    expect(g?.style).toBe('#FFFFFF');
  });
  it('does not merge a composite run with an equal explicit fill run', async () => {
    const composite = {
      ...textRun('AAA', { colorAuto: true, background: '7F7F7F' }),
      __typographyAcquisition: { autoFillShading: true },
    } as DocxTextRun;
    const para = cellPara(composite);
    para.runs = [
      ...para.runs,
      { type: 'text', ...textRun('BBB', { colorAuto: true, background: '7F7F7F' }) } as DocParagraph['runs'][number],
    ];
    const glyphs = await renderGlyphs([cell([para], null)]);
    // (FORMATTING_SEAM_NO_BREAK: the two runs are one text, drawn once in
    // each run's colour over that run's stretch.)
    expect(glyphs.map((x) => [x.text, x.style])).toEqual([['AAABBB', '#000000'], ['AAABBB', '#FFFFFF']]);
  });
});
