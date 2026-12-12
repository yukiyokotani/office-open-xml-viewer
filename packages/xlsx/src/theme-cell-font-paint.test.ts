import { afterEach, describe, expect, it, vi } from 'vitest';
import { bindXlsxCanvasFonts, drawResolvedRichLine, renderViewport } from './renderer.js';
import type { CellFont, CellValue, CellXf, Styles, Worksheet } from './types.js';

afterEach(() => vi.unstubAllGlobals());

const base: CellFont = { name: 'Calibri', scheme: 'minor', size: 11, bold: false,
  italic: false, underline: false, strike: false, color: '#123456' };

type Paint = { text: string; font: string; x: number; y: number;
  color: unknown; lineWidth: number; dash: number[] };

function renderCells(
  cells: { font: CellFont; value?: CellValue; xf?: Partial<CellXf>; showPhonetic?: boolean }[],
  theme: Partial<Worksheet> = {},
) {
  const fonts = cells.map((cell) => cell.font);
  const styles: Styles = { fonts, fills: [], borders: [], numFmts: [], dxfs: [],
    cellXfs: cells.map((cell, fontId) => ({ fontId, fillId: 0, borderId: 0, numFmtId: 0,
      alignH: null, alignV: null, wrapText: false, ...cell.xf })) };
  // Rows of a set height, with room for two lines and for rotated text.
  const worksheet = { name: 'Fonts', defaultColWidth: 20, defaultRowHeight: 30, defaultRowHeightCustom: true,
    colWidths: {}, rowHeights: {}, mergeCells: [], freezeRows: 0, freezeCols: 0,
    themeJapaneseMajorFont: 'Yu Gothic Light', themeJapaneseMinorFont: 'Yu Mincho',
    conditionalFormats: [], images: [], charts: [], ...theme,
    rows: cells.map((cell, index) => ({ index: index + 1, height: null,
      cells: [{ row: index + 1, col: 1, styleIndex: index, showPhonetic: cell.showPhonetic,
        value: cell.value ?? { type: 'text', text: `cell${index}` } }] })) } as Worksheet;
  const fills: Paint[] = [], strokes: Paint[] = [];
  const state: Record<string, unknown> = { canvas: { width: 400, height: 800 },
    font: '', lineWidth: 3, fillStyle: '#000', strokeStyle: '#abc', dash: [2, 3] };
  const stack: Record<string, unknown>[] = [];
  const record = (target: Paint[], text: string, x: number, y: number, color: unknown) => {
    target.push({ text, x, y, font: state.font as string, color,
      lineWidth: state.lineWidth as number, dash: [...state.dash as number[]] });
  };
  const ctx = new Proxy({ ...state,
    save: () => stack.push({ ...state }),
    restore: () => Object.assign(state, stack.pop()),
    measureText: (text: string) => ({ width: [...text].length * 7 }),
    setLineDash: (dash: number[]) => { state.dash = dash; },
    fillText: (text: string, x: number, y: number) => record(fills, text, x, y, state.fillStyle),
    strokeText: (text: string, x: number, y: number) => record(strokes, text, x, y, state.strokeStyle),
  }, {
    get: (target, key) => key in state ? state[key as string]
      : key in target ? target[key as keyof typeof target] : () => {},
    set: (_, key, value) => { state[key as string] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderViewport(ctx, worksheet, styles, { row: 1, col: 1, rows: cells.length, cols: 1 });
  return { fills, strokes, ctx, worksheet };
}

describe('theme cell bold paint', () => {
  it('requests the bold weight from the theme face and never strokes a synthetic bold', () => {
    vi.stubGlobal('navigator', { language: 'ja-JP' });
    const { fills, strokes } = renderCells([
      { font: { ...base, scheme: 'major', bold: true } },
      { font: { ...base, bold: true, size: 22 } },
      { font: base },
    ]);
    // Which weights a theme face has is not knowable from the document, so a
    // bold cell asks CSS for 700 and font matching picks or synthesizes it.
    expect(strokes).toEqual([]);
    expect(fills.find((paint) => paint.text === 'cell0')?.font).toMatch(/^700 15px "Yu Gothic Light"/);
    expect(fills.find((paint) => paint.text === 'cell1')?.font).toMatch(/^700 29px "Yu Mincho"/);
    expect(fills.find((paint) => paint.text === 'cell2')?.font).toMatch(/^15px "Yu Mincho"/);
  });

  it('paints rich runs, furigana, wrapped, rotated and stacked text without a stroke', () => {
    vi.stubGlobal('navigator', { language: 'ja-JP' });
    const bold = { ...base, bold: true };
    const { fills, strokes } = renderCells([
      { font: bold, value: { type: 'text', text: 'rich', runs: [{ text: 'rich' }] } },
      { font: bold, value: { type: 'text', text: 'base',
        phoneticRuns: [{ sb: 0, eb: 4, text: 'hint' }], phoneticPr: { fontId: 0 } }, showPhonetic: true },
      { font: bold, xf: { wrapText: true }, value: { type: 'text', text: 'wrap\nline' } },
      { font: bold, xf: { textRotation: 45 }, value: { type: 'text', text: 'rotate' } },
      { font: bold, xf: { textRotation: 255 }, value: { type: 'text', text: 'Aー' } },
    ]);
    expect(strokes).toEqual([]);
    for (const text of ['rich', 'base', 'hint', 'wrap', 'line', 'rotate', 'A', 'ー']) {
      expect(fills.find((paint) => paint.text === text)?.font).toMatch(/"Yu Mincho"/);
    }
  });

  it('replaces compact context font state when rebinding to another sheet', () => {
    vi.stubGlobal('navigator', { language: 'ja-JP' });
    const { ctx, worksheet, fills } = renderCells([{ font: { ...base, bold: true } }]);
    // A binding snapshots only theme names and language. Later worksheet
    // mutation cannot keep its cell graph involved in context font resolution.
    worksheet.themeJapaneseMinorFont = 'Yu Gothic';
    const paint = () => drawResolvedRichLine(ctx,
      [{ text: 'bound', font: { ...base, bold: true }, width: 35 }],
      0, 0, 'top', 1, 1, {});
    paint();
    expect(fills.at(-1)?.font).toMatch(/^700 15px "Yu Mincho"/);
    bindXlsxCanvasFonts(ctx, worksheet);
    paint();
    expect(fills.at(-1)?.font).toMatch(/^700 15px "Yu Gothic"/);
  });
});
