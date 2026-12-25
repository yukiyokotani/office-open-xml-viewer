import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { Styles, Worksheet } from './types.js';

/** Paints one number in a merged A1:C1 of `charWidth`-character columns and
 *  returns the texts drawn. The anchor is on screen, or scrolled out of view
 *  with the merge still visible (issue #2179). */
function paint(opts: {
  value: number; anchorOffscreen: boolean; charWidth: number;
  icon?: boolean; wrap?: boolean; formatCode?: string; numFmtId?: number; alignH?: 'left';
  /** Receives the fill colour of each filled path and the x of each text. */
  record?: { fills: unknown[]; textX: number[] };
}): string[] {
  const texts: string[] = [];
  const noop = () => {};
  const target: Record<string | symbol, unknown> = {
    canvas: { width: 600, height: 300 },
    measureText: (text: string) => ({ width: text.length * 7 }),
    fillText: (text: string, x: number) => { texts.push(text); opts.record?.textX.push(x); },
    fill: () => { opts.record?.fills.push(target.fillStyle); },
  };
  const ctx = new Proxy(target, {
    get: (target, key) => key in target ? target[key] : noop,
    set: (target, key, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const styles: Styles = {
    fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
    fills: [], borders: [], dxfs: [],
    cellXfs: [{
      fontId: 0, fillId: 0, borderId: 0, numFmtId: opts.numFmtId ?? (opts.formatCode ? 164 : 0), wrapText: opts.wrap === true,
      alignH: opts.alignH ?? null,
    }] as Styles['cellXfs'],
    numFmts: opts.formatCode ? [{ numFmtId: 164, formatCode: opts.formatCode }] : [],
  };
  const w = opts.charWidth;
  const ws = {
    name: 'General',
    rows: [{ index: 1, height: null, cells: [
      { row: 1, col: 1, styleIndex: 0, value: { type: 'number', number: opts.value } },
    ] }],
    colWidths: { 1: w, 2: w, 3: w }, rowHeights: {},
    defaultColWidth: w, defaultRowHeight: 15,
    mergeCells: [{ top: 1, left: 1, bottom: 1, right: 3 }],
    freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: opts.icon ? [{
      sqref: [{ top: 0, left: 0, bottom: 10, right: 10 }],
      rules: [{
        type: 'iconSet', iconSet: '3Arrows', reverse: false, priority: 1,
        cfvos: [{ kind: 'percent', value: '0' }, { kind: 'percent', value: '33' }, { kind: 'percent', value: '67' }],
      }],
    }] : [],
  } as unknown as Worksheet;
  renderViewport(ctx, ws, styles, opts.anchorOffscreen
    ? { row: 1, col: 2, rows: 1, cols: 2 }
    : { row: 1, col: 1, rows: 1, cols: 3 });
  return texts;
}

const hashes = (texts: string[]) => texts.filter((text) => /^#+$/.test(text));
const both = [false, true];
const ACCOUNTING = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)';
const YEN = '_ "¥"* #,##0_ ;_ "¥"* \\-#,##0_ ;_ "¥"* "-"_ ;_ @_ ';

describe('General numbers in a merged cell (issue #2179)', () => {
  it.each(both)('shortens to the merged width (anchor offscreen: %s)', (anchorOffscreen) => {
    // Three 3-character columns leave room for nine 7 px characters.
    const narrow = paint({ value: Math.PI, anchorOffscreen, charWidth: 3 });
    expect(narrow).toContain('3.1415927');
    expect(narrow).not.toContain('3.141592654');
  });

  it('shortens identically whether the anchor is on screen or not, icon included', () => {
    for (const icon of [false, true]) {
      const shown = (anchorOffscreen: boolean) =>
        paint({ value: Math.PI, anchorOffscreen, charWidth: 3, icon }).filter((t) => t.startsWith('3'));
      expect(shown(true)).toEqual(shown(false));
    }
    // The icon reserves width, so the icon cell shows a shorter form.
    const plain = paint({ value: Math.PI, anchorOffscreen: true, charWidth: 3 }).find((t) => t.startsWith('3'));
    const iconed = paint({ value: Math.PI, anchorOffscreen: true, charWidth: 3, icon: true }).find((t) => t.startsWith('3'));
    expect((iconed ?? '').length).toBeLessThan((plain ?? '').length);
  });

  it('paints the icon and insets the text whether the anchor is on screen or not', () => {
    const seen = (anchorOffscreen: boolean, icon: boolean) => {
      const record = { fills: [] as unknown[], textX: [] as number[] };
      paint({ value: 7, anchorOffscreen, charWidth: 3, icon, alignH: 'left', record });
      return { fills: record.fills.length, textX: record.textX[0] };
    };
    const inset = both.map((anchorOffscreen) => {
      const plain = seen(anchorOffscreen, false), iconed = seen(anchorOffscreen, true);
      expect(iconed.fills, `icon painted (anchor offscreen: ${anchorOffscreen})`).toBe(plain.fills + 1);
      return iconed.textX - plain.textX;
    });
    // The side of the icon of an 11 pt cell, without a margin.
    expect(inset[0]).toBeCloseTo(16);
    expect(inset[1]).toBeCloseTo(16);
  });

  it.each(both)('fills the cell with "#" when no form fits (anchor offscreen: %s)', (anchorOffscreen) => {
    // Three 1-character columns: 21 px, 16 px of text area, two 7 px marks.
    const texts = paint({ value: 123456789, anchorOffscreen, charWidth: 1 });
    expect(hashes(texts)).toEqual(['##']);
    expect(texts).not.toContain('1E+08');
  });

  it.each(both)('fills the cell with "#" for an explicit format too wide (anchor offscreen: %s)', (anchorOffscreen) => {
    const texts = paint({ value: 123456.789, anchorOffscreen, charWidth: 1, formatCode: '0.000' });
    expect(hashes(texts)).toEqual(['##']);
    expect(texts).not.toContain('123456.789');
  });

  it.each(both)('shortens in a wrapped cell too: a number does not wrap (anchor offscreen: %s)', (anchorOffscreen) => {
    // Excel shows a General number at the same widths with Wrap Text on and off.
    const wrapped = paint({ value: Math.PI, anchorOffscreen, charWidth: 3, wrap: true });
    expect(wrapped).toContain('3.1415927');
    expect(wrapped).not.toContain('3.141592654');
  });

  // Windows Excel PDFs of columns narrower than one `#`, or than the icon.
  describe.each([{ icon: true, charWidth: 1 }, { icon: false, charWidth: 0.2 }])('without room for one "#" (icon: $icon)', (cell) => {
    // The cell's text: the headings are A to C and 1.
    const shown = (value: number, formatCode?: string, numFmtId?: number) =>
      paint({ value, anchorOffscreen: false, ...cell, formatCode, numFmtId }).filter((text) => !/^[ABC1]$/.test(text));

    it('keeps one character of a plain General number', () => {
      expect(shown(12345)).toEqual(['#']);
      expect(shown(12345, '[Red]General')).toEqual(['#']);
      expect(shown(3)).toEqual(['3']);
      expect(shown(0.1)).toEqual(['0']);
    });

    it.each(['0', '0.00', '@', 'General" k"', ACCOUNTING, YEN, '* 0', '0_W', '_(0_)'])('leaves the cell empty under %s', (formatCode) => {
      expect(shown(12345, formatCode)).toEqual([]);
      expect(shown(3, formatCode)).toEqual([]);
      expect(shown(-3, formatCode)).toEqual([]);
      expect(shown(0, formatCode)).toEqual([]);
    });

    it.each([41, 43])('leaves the cell empty under built-in format %s without a code', (numFmtId) => {
      for (const value of [12345, 3, -3, 0]) expect(shown(value, undefined, numFmtId)).toEqual([]);
    });
  });
});
