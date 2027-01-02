import { describe, expect, it } from 'vitest';
import { parseFamilyList, SENTINELS, SENTINEL_UPM } from '@silurus/ooxml-core/internal/font-sources';
import { applyAutoRowHeights } from './render/auto-row-height.js';
import { bindXlsxCanvasFonts, HEADER_H, HEADER_W, renderViewport } from './renderer.js';
import type { CellValue, CellXf, Styles, Worksheet, XlsxLoadedFontSources } from './types.js';

// Stacked text (ECMA-376 §18.8.1 `textRotation="255"`) as Excel for Windows
// prints it: control workbooks of issue #2984 exported to PDF, one cell per
// case below. Letters are 15 px (11 pt); a slot is 18 px high and a column 18 px
// wide, 1.1 times the box of Arial, which the canvas below reports.

interface Drawn { text: string; x: number; y: number; font: string }
type Case = {
  value: string | CellValue; xf?: Partial<CellXf>;
  /** Row height in points; absent: automatic. The column is 8 px a letter wide. */
  rowHeight?: number; charWidth?: number;
  merges?: Worksheet['mergeCells']; firstCol?: number; cellScale?: number;
  /** Font box in em by family; null: the engine reports none. */
  boxes?: Record<string, number> | null;
  /** Families the host lacks: the next one of the list paints. */
  absent?: string[]; fontSources?: XlsxLoadedFontSources; rows?: number;
};

const font = { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null };

function paint({ value, xf, rowHeight, charWidth, merges = [], firstCol = 1, cellScale, boxes = {}, absent = [], fontSources, rows = 1 }: Case) {
  const drawn: Drawn[] = [];
  const noop = () => {};
  const ctx = new Proxy({
    canvas: { width: 600, height: 2000 },
    measureText(this: { font: string }, text: string) {
      const [, size, list] = /([\d.]+)px (.+)$/u.exec(this.font)!;
      const px = Number(size);
      const family = parseFamilyList(list!)!.find(({ name }) => !absent.includes(name))!.name;
      const sentinel = SENTINELS.find((s) => s.family === family);
      if (sentinel) {
        const em = (units: number) => units * px / SENTINEL_UPM;
        return { width: em(sentinel.advance) * [...text].length, actualBoundingBoxLeft: 0, actualBoundingBoxRight: em(sentinel.advance),
          actualBoundingBoxAscent: em(sentinel.inkUp), actualBoundingBoxDescent: em(sentinel.inkDown),
          ...boxes && { fontBoundingBoxAscent: em(sentinel.ascent), fontBoundingBoxDescent: em(sentinel.descent) } };
      }
      const box = boxes && (boxes[family] ?? 1.117) * px;
      return { width: [...text].length * 7, actualBoundingBoxLeft: 0, actualBoundingBoxRight: 7,
        actualBoundingBoxAscent: 5, actualBoundingBoxDescent: 0,
        ...box && { fontBoundingBoxAscent: box * 0.8, fontBoundingBoxDescent: box * 0.2 } };
    },
    fillText(this: { font: string }, text: string, x: number, y: number) {
      drawn.push({ text, x, y, font: this.font });
    },
  } as Record<string | symbol, unknown>, {
    get: (target, key) => key in target ? target[key] : noop,
    set: (target, key, next) => { target[key] = next; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const styles = {
    fonts: [font], fills: [], borders: [], dxfs: [], numFmts: [],
    cellXfs: [{
      fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, wrapText: true,
      alignH: 'center', alignV: 'top', textRotation: 255, ...xf,
    }],
  } as unknown as Styles;
  const cell = typeof value === 'string' ? { type: 'text' as const, text: value } : value;
  const ws = {
    name: 'Sheet1',
    rows: [{ index: 1, height: rowHeight ?? null, cells: [{ row: 1, col: 1, styleIndex: 0, value: cell }] }],
    colWidths: { 1: charWidth ?? 12 }, rowHeights: rowHeight ? Object.fromEntries(Array.from({ length: rows }, (_, i) => [i + 1, rowHeight])) : {},
    defaultColWidth: 8.43, defaultRowHeight: 14.25, mergeCells: merges,
    freezeRows: 0, freezeCols: 0, images: [], charts: [], conditionalFormats: [],
  } as unknown as Worksheet;
  bindXlsxCanvasFonts(ctx, ws, undefined, fontSources);
  if (!rowHeight) applyAutoRowHeights(ctx, ws, styles);
  renderViewport(ctx, ws, styles, { row: 1, col: firstCol, rows, cols: 1 }, { cellScale, fontSources });
  return { drawn: drawn.slice(0, -1 - rows), rowHeight: ws.rowHeights[1] };
}

/** The painted columns, left to right, each with its letters top to bottom
 *  (`_` an empty slot between them) and where its first letter is. */
function columns(of: Case): { text: string; x: number; y: number }[] {
  const byX = new Map<number, Drawn[]>();
  for (const letter of paint(of).drawn) byX.set(letter.x, [...byX.get(letter.x) ?? [], letter]);
  return [...byX].sort(([a], [b]) => a - b).map(([x, letters]) => ({
    text: letters.map((letter, i) => (i === 0 ? '' : '_'.repeat(
      Math.round((letter.y - letters[i - 1]!.y) / 18) - 1)) + letter.text).join(''),
    x: x - HEADER_W, y: letters[0]!.y - HEADER_H,
  }));
}
const texts = (of: Case) => columns(of).map((column) => column.text);
const T = 'ABCD\nEF\nGHI';
const TALL = 84; // 112 px

describe('columns of stacked text', () => {
  it('starts a column at each line feed, right to left, under Wrap Text', () => {
    expect(texts({ value: T, rowHeight: TALL })).toEqual(['GHI', 'EF', 'ABCD']);
    const [last, , first] = columns({ value: T, rowHeight: TALL });
    expect(first!.x - last!.x).toBe(36);
  });

  it('keeps one column without Wrap Text, the line feed an empty slot', () => {
    expect(texts({ value: 'AB\nC', rowHeight: TALL, xf: { wrapText: false } })).toEqual(['AB_C']);
    // Fill never breaks.
    expect(texts({ value: 'AB\nC', rowHeight: TALL, xf: { alignH: 'fill' } })).toEqual(['AB_C']);
  });

  it.each([{ alignV: 'justify' }, { alignV: 'distributed' }, { alignH: 'justify' }, { alignH: 'distributed' }])(
    'breaks under %o without Wrap Text', (align) => {
      expect(texts({ value: T, rowHeight: TALL, xf: { wrapText: false, ...align } as Partial<CellXf> }))
        .toEqual(['GHI', 'EF', 'ABCD']);
    });

  it('breaks at the explicit breaks of a text and not at the height', () => {
    const value = { type: 'text', text: 'ABCDEFGHIJ\nK', explicitBreaks: true } as CellValue;
    expect(texts({ value, rowHeight: 48, xf: { wrapText: false } })).toEqual(['K', 'ABCDEFGHIJ']);
  });

  it('reserves an empty column for an empty line', () => {
    const x = (value: string) => columns({ value, rowHeight: TALL, xf: { alignH: 'left' } }).at(-1)!.x;
    expect(x('ABC')).toBe(12);
    expect(x('ABC\n')).toBe(12 + 18);
    expect(x('ABC\n\n')).toBe(12 + 36);
    expect(x('\nABC')).toBe(12);
    const [second, first] = columns({ value: 'A\n\nB', rowHeight: TALL });
    expect(first!.x - second!.x).toBe(36);
  });

  it('gives a carriage return and a tab a slot and paints neither', () => {
    expect(texts({ value: 'AB\r\nC\tD', rowHeight: TALL })).toEqual(['C_D', 'AB']);
    expect(texts({ value: 'AB\r\nC', rowHeight: TALL, xf: { wrapText: false } })).toEqual(['AB__C']);
  });

  it('gives a combining mark a slot, a variation selector none', () => {
    expect(texts({ value: 'e\u0301a\n\u845b\u{E0100}A', rowHeight: TALL }))
      .toEqual(['\u845b\u{E0100}A', 'e\u0301a']);
    expect(columns({ value: 'e\u0301a', rowHeight: TALL }).length).toBe(1);
    expect(paint({ value: 'e\u0301a', rowHeight: TALL }).drawn).toHaveLength(3);
  });

  it('paints vertical forms in every column', () => {
    expect(texts({ value: '「日」\n、本。', rowHeight: TALL })).toEqual(['\ufe11本\ufe12', '\ufe41日\ufe42']);
  });
});

describe('a stacked column taller than the cell', () => {
  const at = (letters: number) => letters * 13.5; // 18 px a letter
  it('breaks at spaces, dropping them, and splits a longer word or a number', () => {
    expect(texts({ value: 'ABC DEF GHI', rowHeight: at(4) })).toEqual(['GHI', 'DEF', 'ABC']);
    expect(texts({ value: 'AB CDEFGHIJ', rowHeight: at(4) })).toEqual(['GHIJ', 'CDEF', 'AB']);
    expect(texts({ value: { type: 'number', number: 123456 } as CellValue, rowHeight: at(4) })).toEqual(['56', '1234']);
  });

  it('breaks between East Asian characters under kinsoku', () => {
    expect(texts({ value: '日本語の文、「字」。', rowHeight: at(4) }))
      .toEqual(['\ufe41字\ufe42\ufe12', '文\ufe11', '日本語の']);
  });

  it('keeps a slot a column in a row lower than a letter', () => {
    expect(texts({ value: 'ABC', rowHeight: 6 })).toEqual(['C', 'B', 'A']);
  });

  it.each([0.75, 0.9, 1.1, 1.25, 1.5, 2])('keeps its columns at zoom %d', (cellScale) => {
    const letters = paint({ value: 'ABCDEFGHIJ', rowHeight: at(5) + 1, cellScale }).drawn;
    expect(new Set(letters.slice(0, 5).map((letter) => letter.x)).size).toBe(1);
    expect(letters[5]!.x).toBeLessThan(letters[4]!.x);
  });
});

describe('stacked columns at a zoom level', () => {
  // Slots of 18 px in rows of 18 px, which a zoom level rounds one by one.
  it.each([0.5, 0.65, 0.8, 1, 1.15, 1.3, 1.7, 2.5, 4])('fill the cell exactly at %d', (cellScale) => {
    const of = (letters: number, rows: number): Case => ({
      value: 'ABCDEFGHIJKLMNOPQRST'.slice(0, letters), rowHeight: 13.5, rows, cellScale,
      merges: [{ top: 1, left: 1, bottom: rows, right: 1 }],
    });
    const xs = (drawn: Drawn[]) => new Set(drawn.map((letter) => letter.x)).size;
    expect(xs(paint(of(20, 20)).drawn)).toBe(1);
    expect(xs(paint(of(20, 19)).drawn)).toBe(2);
  });
});

describe('alignment of stacked columns', () => {
  // The column is 96 px wide and the row 112 px high. A letter is 2 px below the
  // top of its slot, the em box in its middle.
  it.each([
    [null, [30, 48, 66]], ['left', [12, 30, 48]], ['center', [30, 48, 66]], ['right', [48, 66, 84]],
    ['justify', [12, 48, 84]], ['distributed', [12, 48, 84]], ['centerContinuous', [30, 48, 66]],
  ])('places them horizontally: %s', (alignH, expected) => {
    expect(columns({ value: T, rowHeight: TALL, xf: { alignH } as Partial<CellXf> }).map((c) => c.x)).toEqual(expected);
  });

  it('places a single column', () => {
    const x = (alignH: string | null) => columns({ value: 'AB', rowHeight: TALL, xf: { alignH } as Partial<CellXf> })[0]!.x;
    expect(['fill', 'justify', 'distributed', 'right', null].map(x)).toEqual([12, 84, 48, 84, 48]);
  });

  it.each([
    ['top', [4, 4, 4]], ['center', [31, 40, 22]], ['bottom', [58, 76, 40]],
    ['justify', [4, 4, 4]], ['distributed', [31, 40, 22]],
  ])('places each by its own height: %s', (alignV, expected) => {
    expect(columns({ value: T, rowHeight: TALL, xf: { alignV } as Partial<CellXf> }).map((c) => c.y)).toEqual(expected);
  });

  it('places an unwrapped value by its first line', () => {
    const y = (alignV: string) => columns({ value: 'ABCD\nE', rowHeight: TALL, xf: { alignV, wrapText: false } as Partial<CellXf> })[0]!.y;
    expect(['top', 'center', 'bottom'].map(y)).toEqual([4, 22, 40]);
  });

  it('takes the indent from the top or bottom edge', () => {
    const at = (alignH: string, alignV: string) => {
      const [{ x, y }] = columns({ value: 'AB', rowHeight: TALL, xf: { alignH, alignV, indent: 1 } as Partial<CellXf> });
      return [x, y];
    };
    // Three spaces of 7 px.
    expect(at('left', 'top')).toEqual([12, 4 + 21]);
    expect(at('right', 'top')).toEqual([84, 4 + 21]);
    expect(at('left', 'bottom')).toEqual([12, 112 - 36 - 2 - 21 + 2]);
    expect(at('left', 'center')).toEqual([12, 40]);
  });

  it('paints a merged cell whose anchor is scrolled out of view alike', () => {
    const merges = [{ top: 1, left: 1, bottom: 1, right: 3 }];
    const shown = columns({ value: T, rowHeight: TALL, merges });
    const scrolled = columns({ value: T, rowHeight: TALL, merges, firstCol: 2 });
    expect(shown.map((c) => c.text)).toEqual(['GHI', 'EF', 'ABCD']);
    expect(scrolled.map(({ text, x, y }) => [text, x + 96, y])).toEqual(shown.map(({ text, x, y }) => [text, x, y]));
  });
});

describe('stacked rich text', () => {
  const run = (text: string, size: number, name = 'Arial') => ({ text, font: { ...font, size, name } });
  it.each(['Arial', 'Wingdings'])('gives each letter its font and a column its largest (%s)', (name) => {
    const value = { type: 'text', text: 'AB\nC', runs: [run('A', 11), run('B\n', 22, name), run('C', 11)] } as CellValue;
    const { drawn } = paint({ value, rowHeight: TALL });
    expect(drawn.map((letter) => /(\d+)px/u.exec(letter.font)![1])).toEqual(['15', '29', '15']);
    // Slots of 18 and 36 px, their letters 2 and 4 px below the top.
    expect(drawn[1]!.y - drawn[0]!.y).toBe(18 + 4 - 2);
    // Half of a 22 pt column of 36 px and half of an 11 pt one of 18 px.
    expect(drawn[0]!.x - drawn[2]!.x).toBe(27);
  });
});

describe('automatic height of a stacked cell', () => {
  const letters = (of: Case) => (paint(of).rowHeight! * 4 / 3 - 4) / 18;
  it('stacks an unwrapped value in one column, its line feeds included', () => {
    expect(letters({ value: 'ABCD\nEFGH', xf: { wrapText: false } })).toBe(9);
  });

  it('takes the fewest letters whose columns fit the width under Wrap Text', () => {
    // 96 px hold five columns.
    expect(letters({ value: 'ABCDE' })).toBe(1);
    expect(letters({ value: 'ABCD\nEFGH' })).toBe(2);
    expect(letters({ value: 'AB\nEFGHI\nC' })).toBe(2);
    expect(letters({ value: 'ABC DEF GH' })).toBe(2);
    expect(texts({ value: 'AB\nEFGHI\nC' })).toEqual(['C', 'I', 'GH', 'EF', 'AB']);
  });

  it('keeps one letter where the lines alone are too many', () => {
    expect(letters({ value: 'ABC\nDE\nF\nG\nH\nIJ' })).toBe(1);
  });

  // Slots are painted in whole pixels and break by their real height, so a long
  // column rounded down needs more than it paints.
  const sizes = Array.from({ length: 133 }, (_, i) => 6 + i / 2);
  it.each([['1.1 em', null], ['a box of 1.117 em', { Arial: 1.117 }], ['a box of 1.55 em', { Arial: 1.55 }]] as const)(
    'is one that paint lays out in the same columns, 6 to 72 pt, slots of %s', (_, boxes) => {
      for (const size of sizes) {
        const slot = size * 4 / 3 * 1.1 * (boxes?.Arial ?? 1);
        // One column in a row lower than the highest, in a cell with no room for two.
        for (const count of [15, 40]) {
          const n = Math.min(count, Math.floor(530 / slot));
          const text = '日'.repeat(n);
          const value = { type: 'text', text, runs: [{ text, font: { ...font, size } }] } as CellValue;
          const of: Case = { value, charWidth: slot * 1.3 / 8, xf: { alignH: 'right', indent: size % 3 }, boxes };
          for (const cellScale of size % 6 ? [1] : [0.5, 0.9, 1, 1.25, 2]) {
            expect([size, n, cellScale, new Set(paint({ ...of, cellScale }).drawn.map(({ x }) => x)).size]).toEqual([size, n, cellScale, 1]);
          }
        }
      }
    });

  it('grows only where the padding does not hold the difference', () => {
    // 15.4 px a slot: 231 px against 15 painted ones of 15 px and 4 px of padding.
    const tall = (n: number) => {
      const text = '日'.repeat(n);
      return paint({ value: { type: 'text', text, runs: [{ text, font: { ...font, size: 10.5 } }] } as CellValue, charWidth: 2.25, boxes: null }).rowHeight! * 4 / 3;
    };
    expect([10, 11, 12, 15].map((n) => Math.round(tall(n)))).toEqual([154, 169, 185, 231]);
  });
});

describe('the slot of a stacked letter', () => {
  const inFont = (name: string, boxes: Case['boxes'], text = 'ABCDEFGHIJKL') => {
    const value = { type: 'text', text, runs: [{ text, font: { ...font, name } }] } as CellValue;
    const pitch = (of: Case) => { const { drawn } = paint(of); return drawn[1]!.y - drawn[0]!.y; };
    return {
      letters: texts({ value, rowHeight: 90, boxes }).at(-1)!.length,
      pitch: pitch({ value, rowHeight: 90, boxes }),
      rowHeight: paint({ value, xf: { wrapText: false }, boxes }).rowHeight,
    };
  };
  // Letters a column has in a row of 90 pt in Excel.
  it.each([['Arial', 1.117, 6], ['Calibri', 1.221, 6], ['MS Gothic', 1, 7], ['Meiryo', 1.5, 4]])(
    'follows the box of the font: %s', (name, box, letters) => {
      const { pitch, rowHeight, ...of } = inFont(name, { [name]: box });
      expect(of.letters).toBe(letters);
      expect(pitch).toBe(Math.round(11 * 4 / 3 * 1.1 * box));
      expect(rowHeight).toBeCloseTo((12 * pitch + 4) * 3 / 4, 1);
    });

  it('is 1.1 em where the engine reports no box', () => {
    expect(inFont('Meiryo', null).pitch).toBe(16);
  });

  // Excel's own sizes for a value in MS PGothic, painted in a fallback of a
  // box 1.45 times as high.
  describe('of a face the host lacks', () => {
    const name = 'MS PGothic';
    // Every other face of the list has the box of Noto Sans JP.
    const boxes: Record<string, number> = new Proxy({}, { get: () => 1.448 });
    const lacking: Partial<Case> = { boxes, absent: [name, 'Calibri'] };
    const inRuns = (text: string, family = name) =>
      ({ type: 'text', text, runs: [{ text, font: { ...font, name: family } }] }) as CellValue;
    const pitch = (of: Case) => { const { drawn } = paint({ rowHeight: 90, ...lacking, ...of }); return drawn[1]!.y - drawn[0]!.y; };

    it.each([4, 10, 20])('keeps %d letters in one column over as many rows', (rows) => {
      const value = inRuns('日'.repeat(rows));
      const merges = [{ top: 1, left: 1, bottom: rows, right: 1 }];
      expect(texts({ value, rowHeight: 13.5, rows, merges, ...lacking })).toHaveLength(1);
    });

    it('keeps eight letters in one column in the automatic height of Excel', () => {
      const value = inRuns('ABCDEFGH');
      expect(texts({ value, rowHeight: 99.6, ...lacking })).toEqual(['ABCDEFGH']);
      const { drawn } = paint({ value, rowHeight: 99.6, xf: { wrapText: false, alignV: 'center' }, ...lacking });
      expect(drawn[0]!.y).toBeGreaterThanOrEqual(HEADER_H);
      expect(drawn[7]!.y + 15).toBeLessThanOrEqual(HEADER_H + 133);
      expect(paint({ value, xf: { wrapText: false }, ...lacking }).rowHeight! * 4 / 3).toBeCloseTo(8 * 16 + 4, 1);
    });

    it('follows the box once the face is there', () => {
      const value = inRuns('AB');
      expect(pitch({ value })).toBe(16);
      expect(pitch({ value, absent: [], boxes: { [name]: 1.3 } })).toBe(21);
    });

    it('does not take the box of a substitute', () => {
      const fontSources = {
        substitutions: new Map([['calibri', { family: 'Carlito' }]]), regularAliases: new Map(), families: new Map(),
      };
      expect(pitch({ value: inRuns('AB', 'Calibri'), fontSources })).toBe(16);
    });

    it('takes the box of the face a font source serves for it', () => {
      const served = { substitutions: new Map(), regularAliases: new Map() };
      const boxes = { __private: 1.3, Lato: 1.2 };
      expect(pitch({ value: inRuns('AB'), boxes, fontSources: { ...served, families: new Map([['ms pgothic', '__private']]) } })).toBe(21);
      expect(pitch({ value: inRuns('AB', 'Lato Regular'), boxes, absent: ['Lato Regular'],
        fontSources: { ...served, regularAliases: new Map([['lato regular', 'Lato']]), families: new Map() } })).toBe(19);
    });
  });

  it('is as wide as high, a column taking the widest', () => {
    const value = { type: 'text', text: 'AB\nCD', runs: [
      { text: 'AB\n', font: { ...font, name: 'Meiryo' } }, { text: 'CD', font }] } as CellValue;
    const { drawn } = paint({ value, rowHeight: TALL, boxes: { Meiryo: 1.5 } });
    expect(drawn[0]!.x - drawn[2]!.x).toBe((24 + 18) / 2);
  });
});
