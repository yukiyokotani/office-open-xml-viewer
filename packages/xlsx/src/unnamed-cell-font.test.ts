import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import { xlsxOfficeFontRequests } from './font-requests.js';
import type { CellFont, ParsedWorkbook, Styles, Worksheet } from './types.js';

// A style font that names no face (no `<name>`, §18.8.29) paints with the
// workbook's default font, `<fonts>[0]` (§18.8.23), together with that font's
// own records; no face name is assumed in its place.

const font = (name: string | null, extra: Partial<CellFont> = {}): CellFont =>
  ({ name, bold: false, italic: false, underline: false, strike: false, size: 11, color: null, ...extra });

function sheet(defaults: Partial<Worksheet>): Worksheet {
  return {
    name: 'S',
    rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 1, value: { type: 'text', text: 'unnamed' } }] }],
    colWidths: { 1: 20 }, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, conditionalFormats: [], images: [], charts: [],
    ...defaults,
  } as Worksheet;
}

function styles(fonts: CellFont[]): Styles {
  return {
    fonts, fills: [], borders: [], numFmts: [], dxfs: [],
    cellXfs: fonts.map((_, fontId) => ({
      fontId, fillId: 0, borderId: 0, numFmtId: 0, alignH: null, alignV: null, wrapText: false,
    })),
  } as Styles;
}

function drawnFont(ws: Worksheet, st: Styles, text: string): string | undefined {
  let current = '';
  const drawn = new Map<string, string>();
  const noop = () => {};
  const ctx = new Proxy({
    canvas: { width: 400, height: 200 },
    get font() { return current; },
    set font(value: string) { current = value; },
    measureText(value: string) { return { width: [...value].length * 7 } as TextMetrics; },
    fillText(value: string) { drawn.set(value, current); },
    createLinearGradient: () => ({ addColorStop: noop }),
  } as Record<string | symbol, unknown>, {
    get: (target, key) => (key in target ? target[key] : noop),
    set: (target, key, value) => { target[key] = value; return true; },
  });
  renderViewport(ctx as unknown as CanvasRenderingContext2D, ws, st, { row: 1, col: 1, rows: 1, cols: 1 });
  return drawn.get(text);
}

describe('a cell font naming no face', () => {
  it('paints with the workbook default font and its records', () => {
    const st = styles([font('Example Mono', { family: 3 }), font(null, { bold: true })]);
    const painted = drawnFont(sheet({
      defaultFontFamily: 'Example Mono', defaultFontSize: 11, defaultFontFamilyClass: 3,
    }), st, 'unnamed');
    expect(painted).toMatch(/px "Example Mono", /u);
    // `<family val="3"/>` of font 0 classes the face monospace.
    expect(painted).toMatch(/monospace$/u);
  });

  it('keeps the generic chain when the workbook names no default face', () => {
    const painted = drawnFont(sheet({}), styles([font(null), font(null)]), 'unnamed');
    expect(painted).toMatch(/px "Noto Sans", /u);
    expect(painted).toMatch(/, sans-serif(,|$)/u);
  });

  it('requests the default face in the unnamed font\'s style', () => {
    const workbook = { styles: { fonts: [font('Calibri'), font(null, { bold: true })] } } as unknown as ParsedWorkbook;
    expect(xlsxOfficeFontRequests(workbook)).toContainEqual({ family: 'Calibri', weight: 700, style: 'normal' });
  });
});

describe('a rich-text run font', () => {
  it('paints with the generic class its own <family> records', () => {
    const run = (text: string, extra: object) => ({ text, font: {
      bold: false, italic: false, underline: false, strike: false, ...extra,
    } });
    const ws = sheet({ defaultFontFamily: 'Calibri', defaultFontSize: 11 });
    ws.rows = [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value: {
      type: 'text', text: 'monoplain',
      runs: [run('mono', { name: 'Courier New', family: 3 }), run('plain', {})],
    } }] }] as Worksheet['rows'];
    const st = styles([font('Calibri', { family: 2 })]);
    // `<rFont val="Courier New"/><family val="3"/>`: the run's face is modern.
    expect(drawnFont(ws, st, 'mono')).toMatch(/px "Courier New", monospace$/u);
    // A run without `<rFont>` keeps the cell face and its records.
    expect(drawnFont(ws, st, 'plain')).toMatch(/px "Calibri", .*sans-serif(,|$)/u);
  });
});
