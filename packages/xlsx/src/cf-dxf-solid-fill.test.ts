import { describe, expect, it } from 'vitest';
import { compileCf, evaluateCf } from './conditional-format.js';
import { renderViewport } from './renderer.js';
import type { Cell, CellFill, CfRule, Dxf, Worksheet } from './types.js';

// A conditional format that colours a row when one column's text matches
// (`$C2="Done"` over A2:D2). A Windows Excel PDF of a control workbook, one
// such rule per row with a different dxf `<patternFill>`, paints a solid
// fill's bgColor whatever its fgColor is, and black for a black bgColor.
// Each fill below is the parser's output for one control row. (A solid fill
// with no bgColor, which Excel leaves unfilled, keeps its fgColor as before:
// the legacy XLS reader emits that model for an unspecified background.)

const PINK = '#FFC7CE';

const CONTROLS: ReadonlyArray<readonly [string, CellFill, string | null]> = [
  // <patternFill><bgColor rgb="FFFFC7CE"/></patternFill>
  ['bgColor only', { patternType: 'solid', fgColor: PINK, bgColor: PINK }, PINK],
  // patternType="solid", <fgColor indexed="64"/>, <bgColor rgb="FFFFC7CE"/>
  ['system foreground fgColor', { patternType: 'solid', fgColor: '#000000', bgColor: PINK }, PINK],
  // patternType="solid", <fgColor rgb="00000000"/>, <bgColor rgb="FFFFC7CE"/>
  ['zero-alpha black fgColor', { patternType: 'solid', fgColor: '#000000', bgColor: PINK }, PINK],
  // patternType="solid", <fgColor rgb="FF00B050"/>, <bgColor rgb="FFFFC7CE"/>
  ['another real fgColor', { patternType: 'solid', fgColor: '#00B050', bgColor: PINK }, PINK],
  // patternType="solid", <fgColor rgb="FFFFC7CE"/>, <bgColor rgb="00000000"/>
  ['black bgColor', { patternType: 'solid', fgColor: PINK, bgColor: '#000000' }, '#000000'],
  // patternType="solid", <fgColor rgb="FFFFC7CE"/> (no bgColor): unchanged
  ['no bgColor', { patternType: 'solid', fgColor: PINK, bgColor: null }, PINK],
];

function text(row: number, col: number, value: string): Cell {
  return { row, col, styleIndex: 0, value: { type: 'text', text: value } };
}

function sheet(dxfCount: number): Worksheet {
  const rows = Array.from({ length: dxfCount }, (_, i) => ({
    index: i + 2,
    height: null,
    cells: [text(i + 2, 1, `row ${i}`), text(i + 2, 3, 'Done')],
  }));
  return {
    name: 'Sheet1',
    rows,
    colWidths: {},
    rowHeights: {},
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
    mergeCells: [],
    freezeRows: 0,
    freezeCols: 0,
    conditionalFormats: rows.map((row, i) => ({
      sqref: [{ top: row.index, bottom: row.index, left: 1, right: 4 }],
      rules: [{ type: 'expression', formula: `$C${row.index}="Done"`, dxfId: i, priority: i + 1 } as CfRule],
    })),
    images: [],
    charts: [],
  } as Worksheet;
}

describe('conditional-format solid fill paints its bgColor', () => {
  const dxfs: Dxf[] = CONTROLS.map(([, fill]) => ({ font: null, fill, border: null }));
  const ws = sheet(dxfs.length);
  const ctx = compileCf(ws);

  it.each(CONTROLS.map((control, i) => [...control, i] as const))('%s', (_name, _fill, painted, i) => {
    const row = i + 2;
    for (const col of [1, 2, 3, 4]) {
      const cell = ws.rows[i]!.cells.find(c => c.col === col) ?? { row, col, styleIndex: 0, value: { type: 'empty' } } as Cell;
      const result = evaluateCf(cell, row, col, ctx, dxfs);
      expect(result.fill, `col ${col}`).toBeDefined();
      expect(result.fill!.fgColor ?? null, `col ${col}`).toBe(painted);
    }
  });

  it('leaves a non-solid pattern its own foreground and background colours', () => {
    const pattern: CellFill = { patternType: 'gray125', fgColor: '#00B050', bgColor: PINK };
    const one = sheet(1);
    const result = evaluateCf(one.rows[0]!.cells[0]!, 2, 1, compileCf(one), [{ font: null, fill: pattern, border: null }]);
    expect(result.fill).toEqual(pattern);
  });
});

describe('conditional-format solid fill at the Canvas boundary', () => {
  it('paints the bgColor, not a black fgColor, behind the matching row', () => {
    const ws = sheet(1);
    ws.colWidths = { 1: 10, 2: 10, 3: 10, 4: 10 };
    const styles = {
      fonts: [{ bold: false, italic: false, underline: false, strike: false, size: 11, color: null, name: 'Arial' }],
      fills: [],
      borders: [],
      cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, alignH: null, alignV: null, wrapText: false }],
      numFmts: [],
      // patternType="solid", <fgColor indexed="64"/>, <bgColor rgb="FFFFC7CE"/>
      dxfs: [{ font: null, fill: { patternType: 'solid', fgColor: '#000000', bgColor: PINK }, border: null }],
    };
    const fills: string[] = [];
    let fillStyle = '';
    const noop = () => {};
    const ctx = new Proxy({
      canvas: { width: 600, height: 200 },
      get fillStyle() { return fillStyle; },
      set fillStyle(value: string) { fillStyle = value; },
      fillRect() { fills.push(String(fillStyle).toUpperCase()); },
      measureText: (t: string) => ({ width: [...t].length * 7 }) as TextMetrics,
      createLinearGradient: () => ({ addColorStop: noop }),
    } as Record<string | symbol, unknown>, {
      get: (target, key) => (key in target ? target[key] : noop),
      set: (target, key, value) => { target[key] = value; return true; },
    });
    renderViewport(ctx as unknown as CanvasRenderingContext2D, ws, styles as never, { row: 2, col: 1, rows: 1, cols: 4 });
    const rgb = (value: string) => value.replace(/\s/g, '').replace(/^#([0-9A-F]{2})([0-9A-F]{2})([0-9A-F]{2})$/,
      (_m, r, g, b) => `RGBA(${parseInt(r, 16)},${parseInt(g, 16)},${parseInt(b, 16)},1)`);
    const painted = fills.map(rgb);
    expect(painted).toContain('RGBA(255,199,206,1)');
    expect(painted).not.toContain('RGBA(0,0,0,1)');
  });
});
