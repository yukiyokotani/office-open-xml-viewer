import { describe, expect, it } from 'vitest';
import { createSymbolFaceOracleCache } from '@silurus/ooxml-core';
import { applyAutoRowHeights, bindXlsxCanvasFonts, derivedAutoRowHeights, drawShapeText, drawSlicerFrame, renderViewport } from './renderer.js';
import { SYMBOL_ENCODED, symbolRealm, type SymbolRealm } from './test-support/symbol-realm.js';
import type { CellFont, CellValue, CellXf, ShapeText, Styles, Worksheet } from './types.js';

// Symbol-encoded cell, run, shape and slicer text (symbol-paint.ts) in a
// realm whose route sentinels work: a face the realm draws keeps its codes,
// a missing one converts them to Unicode, and every measurement uses the
// painted form and font the paint uses.

const font = (name: string, size = 11): CellFont => ({ name, size, bold: false, italic: false,
  underline: false, strike: false, color: null });
const WINGDINGS = { wingdings: SYMBOL_ENCODED };
const VS15 = '︎';

interface CellSpec { font: CellFont; value: CellValue; xf?: Partial<CellXf>; numFmt?: string }

function sheet(cells: CellSpec[], colWidth = 40): { worksheet: Worksheet; styles: Styles } {
  const styles: Styles = {
    fonts: cells.map((cell) => cell.font), fills: [], borders: [], dxfs: [],
    numFmts: cells.flatMap((cell, index) => cell.numFmt ? [{ numFmtId: 164 + index, formatCode: cell.numFmt }] : []),
    cellXfs: cells.map((cell, index) => ({ fontId: index, fillId: 0, borderId: 0,
      numFmtId: cell.numFmt ? 164 + index : 0, alignH: null, alignV: null, wrapText: false, ...cell.xf })),
  } as Styles;
  const worksheet = { name: 'Symbols', defaultColWidth: colWidth, defaultRowHeight: 15,
    colWidths: {}, rowHeights: {}, mergeCells: [], freezeRows: 0, freezeCols: 0,
    conditionalFormats: [], images: [], charts: [],
    rows: cells.map((cell, index) => ({ index: index + 1, height: null,
      cells: [{ row: index + 1, col: 1, styleIndex: index, value: cell.value }] })) } as unknown as Worksheet;
  return { worksheet, styles };
}

function render(realm: SymbolRealm, cells: CellSpec[], colWidth?: number) {
  const { worksheet, styles } = sheet(cells, colWidth);
  renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: cells.length, cols: 2 }, { dpr: 1 });
  return worksheet;
}

const text = (value: string): CellValue => ({ type: 'text', text: value });
const painted = (realm: SymbolRealm, needle: string) => realm.fills.filter((fill) => fill.text.includes(needle));

describe('XLSX symbol-font cell text', () => {
  it('converts the codes of a missing face and keeps those of a face the realm draws', () => {
    const missing = symbolRealm();
    render(missing, [
      { font: font('Symbol'), value: text('abg') },
      { font: font('Wingdings'), value: text('üJ') },
    ]);
    expect(painted(missing, 'αβγ')[0]?.font).not.toMatch(/Symbol/u);
    expect(painted(missing, `✓☺${VS15}`)[0]?.font).not.toMatch(/Wingdings/u);
    expect(painted(missing, 'abg')).toEqual([]);

    const installed = symbolRealm(WINGDINGS);
    render(installed, [{ font: font('Wingdings'), value: text('üJ') }]);
    expect(painted(installed, 'üJ')[0]?.font).toMatch(/^15px "Wingdings"/u);
    expect(painted(installed, '✓')).toEqual([]);
  });

  it('paints each code of a partial face in the face that draws it', () => {
    // The face draws J (the smiley) and U+F0FF (no Unicode equivalent) but
    // not ü / U+F0FC (the check): the drawn codes stay, the check converts,
    // each stretch measured and painted in its own font.
    const partial = { wingdings: (ch: string) => 'J\uF04A\uF0FF'.includes(ch) };
    const realm = symbolRealm(partial);
    render(realm, [
      { font: font('Wingdings'), value: text('Jü') },
      { font: font('Wingdings'), value: text('\uF0FF\uF0FC'), xf: { textRotation: 90 } },
    ]);
    expect(painted(realm, 'J')[0]?.font).toMatch(/^15px "Wingdings"/u);
    expect(painted(realm, '\uF0FF')[0]?.font).toMatch(/^15px "Wingdings"/u);
    const checks = painted(realm, '✓');
    expect(checks).toHaveLength(2);
    for (const check of checks) expect(check.font).not.toMatch(/Wingdings/u);
    const j = painted(realm, 'J')[0]!;
    expect(realm.measures.some((entry) => entry.text === 'J' && entry.font === j.font)).toBe(true);
    expect(checks[0]!.x).toBeGreaterThan(j.x);
  });

  // Issue #2592: a number painted as runs is checked against its clip as
  // drawNonWrapRichText lays it out. `-J` is 26.25 px at 15 px and 17.5 px
  // at the 10 px super/subscript size; the digit is 7.5 px and 5 px.
  const numberRuns = (opts: { numFmt: string; colWidth: number; xf?: Partial<CellXf>; vertAlign?: 'superscript';
    merged?: boolean; anchorOffscreen?: boolean; icon?: boolean }) => {
    const realm = symbolRealm({ wingdings: ch => 'J'.includes(ch) });
    const { worksheet, styles } = sheet([{ font: { ...font('Wingdings'), vertAlign: opts.vertAlign },
      value: { type: 'number', number: -7 }, numFmt: opts.numFmt, xf: opts.xf }], opts.colWidth);
    // Tall enough for two lines: a hidden line of the number is a cut of its own.
    if (opts.numFmt.includes('\n')) { worksheet.rows[0].height = 30; worksheet.rowHeights = { 1: 30 }; }
    if (opts.merged) worksheet.mergeCells = [{ top: 1, left: 1, bottom: 1, right: 3 }];
    if (opts.icon) {
      worksheet.conditionalFormats = [{ sqref: [{ top: 0, left: 0, bottom: 10, right: 10 }], rules: [{
        type: 'iconSet', iconSet: '3Arrows', reverse: false, priority: 1,
        cfvos: [{ kind: 'percent', value: '0' }, { kind: 'percent', value: '33' }, { kind: 'percent', value: '67' }],
      }] }] as unknown as Worksheet['conditionalFormats'];
    }
    renderViewport(realm.ctx, worksheet, styles, opts.anchorOffscreen
      ? { row: 1, col: 2, rows: 1, cols: 2 } : { row: 1, col: 1, rows: 1, cols: 3 }, { dpr: 1 });
    return realm.fills.filter((fill) => !/^[A-C1]$/u.test(fill.text));
  };

  it.each([false, true])('checks each hard-break line of a number painted as runs (anchor offscreen: %s)', anchorOffscreen => {
    const merged = { numFmt: '"J\n"0', merged: true, anchorOffscreen };
    // 30 px: both lines fit the 27 px before the right anchor.
    expect(numberRuns({ ...merged, colWidth: 1.25 }).map((fill) => fill.text)).toContain('J');
    // 24 px: the first line fits only at the reduced size, as it is painted.
    const reduced = numberRuns({ ...merged, colWidth: 1, vertAlign: 'superscript' });
    expect(reduced.find((fill) => fill.text === 'J')?.font).toMatch(/^10px "Wingdings"/u);
    expect(numberRuns({ ...merged, colWidth: 1 }).map((fill) => fill.text)).not.toContain('J');
  });

  it.each([false, true])('measures a line without a second face at the size its runs are painted in (anchor offscreen: %s)', anchorOffscreen => {
    // `-0007` is one face on its own: 25 px at the reduced size, 37.5 px at
    // full size, before a right anchor 29 px into the 32 px merge.
    const merged = { numFmt: '0000"\nJ"', merged: true, anchorOffscreen, colWidth: 4 / 3 };
    expect(numberRuns({ ...merged, vertAlign: 'superscript' }).find((fill) => fill.text === 'J')?.font)
      .toMatch(/^10px "Wingdings"/u);
    expect(numberRuns(merged).map((fill) => fill.text)).not.toContain('J');
  });

  it('fits a distributed number painted as runs after its conditional icon', () => {
    const cell = { numFmt: '"J"0', xf: { alignH: 'distributed' } as Partial<CellXf> };
    // The runs take 33.75 px. They start at the 3 px inset, or past a 15 px icon.
    expect(numberRuns({ ...cell, colWidth: 5 }).map((fill) => fill.text)).toContain('J');
    expect(numberRuns({ ...cell, colWidth: 7, icon: true }).find((fill) => fill.text === 'J')?.x).toBe(83);
    expect(numberRuns({ ...cell, colWidth: 6, icon: true }).map((fill) => fill.text)).not.toContain('J');
  });

  it('paints rotated and stacked rich runs in their own faces', () => {
    const run = (value: string, name: string) => ({ text: value,
      font: { bold: false, italic: false, underline: false, strike: false, name } });
    for (const textRotation of [45, 255]) {
      const realm = symbolRealm();
      render(realm, [
        { font: font('Calibri'), xf: { textRotation },
          value: { type: 'text', text: 'xl', runs: [run('x', 'Calibri'), run('l', 'Wingdings')] } },
        { font: font('Symbol'), xf: { textRotation },
          value: { type: 'text', text: 'ab', runs: [run('a', 'Calibri'), run('b', 'Symbol')] } },
      ]);
      expect(painted(realm, '⚫')[0]?.font, `rotation ${textRotation}`).not.toMatch(/Wingdings/u);
      expect(painted(realm, 'x')[0]?.font).toMatch(/"Calibri"/u);
      expect(painted(realm, 'a')[0]?.font).toMatch(/"Calibri"/u);
      expect(painted(realm, 'β')).toHaveLength(1);
      expect(painted(realm, 'α')).toEqual([]);
    }
  });

  it('sizes stacked and filled rich symbol runs by their own fonts', () => {
    const big = { text: 'l', font: { bold: false, italic: false, underline: false, strike: false, name: 'Wingdings', size: 40 } };
    const small = { text: 'x', font: { bold: false, italic: false, underline: false, strike: false, name: 'Calibri' } };
    const realm = symbolRealm();
    const cells = [
      { font: font('Calibri'), xf: { textRotation: 255 }, value: { type: 'text', text: 'xl', runs: [small, big] } as CellValue },
      { font: font('Calibri'), xf: { alignH: 'fill' }, value: { type: 'text', text: 'xl', runs: [small, big] } as CellValue },
    ];
    const { worksheet, styles } = sheet(cells, 30);
    applyAutoRowHeights(realm.ctx, worksheet, styles);
    renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: 2, cols: 1 }, { dpr: 1 });
    // Stacked: an 11 pt slot then a 40 pt slot (1.1 em each), plus insets.
    const stacked = [painted(realm, 'x')[0]!, painted(realm, '⚫')[0]!];
    expect(stacked[1].y - stacked[0].y).toBeLessThan(20);
    expect(derivedAutoRowHeights(worksheet).get(1)).toBeGreaterThan(40 * 1.1);
    // Fill repeats the runs, each copy in its own font.
    expect(painted(realm, '⚫').length).toBeGreaterThan(2);
  });

  it('keeps a combining mark with its converted base', () => {
    const realm = symbolRealm();
    render(realm, [{ font: font('Symbol'), value: text('a\u0301b') }]);
    expect(painted(realm, 'α\u0301β')).toHaveLength(1);
  });

  it('centres a value in two faces across its centerContinuous range', () => {
    const realm = symbolRealm();
    const { worksheet, styles } = sheet([{ font: font('Symbol'), value: text('a1'), xf: { alignH: 'centerContinuous' } }], 10);
    worksheet.rows[0]!.cells.push(
      { row: 1, col: 2, styleIndex: 0, value: { type: 'empty' } } as never,
      { row: 1, col: 3, styleIndex: 0, value: { type: 'empty' } } as never,
    );
    renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: 1, cols: 4 }, { dpr: 1 });
    const alpha = painted(realm, 'α')[0]!;
    const one = painted(realm, '1').find((fill) => fill.font.startsWith('15px'))!;
    // Centred across A:C (header 50 px, three equal columns), not at A's
    // left inset; the retained digit follows the converted alpha.
    const left = 50 + 3;
    expect(alpha.x).toBeGreaterThan(left + 50);
    expect(one.x).toBeGreaterThan(alpha.x);
  });

  it('places a phonetic span by authored code points, an authored VS15 included', () => {
    const realm = symbolRealm();
    const { worksheet, styles } = sheet([{ font: font('Symbol'),
      value: { type: 'text', text: 'a\uFE0E1', phoneticRuns: [{ sb: 2, eb: 3, text: '1' }] } as CellValue }]);
    worksheet.rows[0]!.height = 40;
    (worksheet.rows[0]!.cells[0] as { showPhonetic?: boolean }).showPhonetic = true;
    renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: 1, cols: 1 }, { dpr: 1 });
    const ones = painted(realm, '1').filter((fill) => fill.font.startsWith('15px')).sort((a, b) => a.y - b.y);
    const [reading, digit] = ones;
    expect(painted(realm, 'α\uFE0E')).toHaveLength(1);
    expect(reading!.x).toBeCloseTo(digit!.x, 5);
  });

  it('converts number-format output and the invalid-value hash fill in the cell face', () => {
    const realm = symbolRealm();
    render(realm, [
      { font: font('Symbol'), value: { type: 'number', number: 7 }, numFmt: '"a"0' },
      { font: font('Wingdings'), value: { type: 'number', number: -1 }, numFmt: 'yyyy' },
    ]);
    // α converts; the digit, which Symbol does not remap, keeps the face.
    expect(painted(realm, 'α')[0]?.font).not.toMatch(/Symbol/u);
    expect(painted(realm, '7')[0]?.font).toMatch(/"Symbol"/u);
    expect(painted(realm, '7')[0]!.x).toBeGreaterThan(painted(realm, 'α')[0]!.x);
    // Wingdings '#' is the scissors, which takes the text colour here.
    expect(painted(realm, '✁✁').length).toBeGreaterThan(0);
    expect(realm.fills.some((fill) => fill.text.includes('#'))).toBe(false);
  });

  it('paints each rich run in its own painted form and face', () => {
    const realm = symbolRealm();
    render(realm, [{ font: font('Calibri'), value: { type: 'text', text: 'Done ü', runs: [
      { text: 'Done ', font: { bold: false, italic: false, underline: false, strike: false, name: 'Calibri' } },
      { text: 'ü', font: { bold: false, italic: false, underline: false, strike: false, name: 'Wingdings' } },
    ] } }]);
    expect(painted(realm, 'Done ')[0]?.font).toMatch(/"Calibri"/u);
    const check = painted(realm, '✓')[0];
    expect(check?.font).not.toMatch(/Wingdings/u);
    // The check mark follows the run before it on the same line.
    expect(check!.x).toBeGreaterThan(painted(realm, 'Done ')[0]!.x);
  });

  it('wraps and auto-fits a wrapped cell by the widths of its painted form', () => {
    // Each converted smiley carries VS15: twice the authored code points, so
    // a width measured on the authored letters would need fewer lines.
    const realm = symbolRealm();
    const cells = [{ font: font('Wingdings'), value: text('JJJJ JJJJ JJJJ JJJJ'), xf: { wrapText: true } }];
    const { worksheet, styles } = sheet(cells, 8);
    applyAutoRowHeights(realm.ctx, worksheet, styles);
    const height = derivedAutoRowHeights(worksheet).get(1);
    renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: 1, cols: 1 }, { dpr: 1 });
    // The cell's lines (headers paint at 11 px).
    const lines = realm.fills.filter((fill) => fill.font.startsWith('15px'));
    expect(painted(realm, '☺').length).toBeGreaterThan(1);
    expect(lines.every((line) => !/J/u.test(line.text))).toBe(true);
    // The automatic height (points) holds exactly the painted lines: 18 px
    // line boxes plus the top and bottom insets.
    expect(height).toBeCloseTo((lines.length * 18 + 4) * 0.75, 5);
  });

  it('overflows an unwrapped value by its painted width', () => {
    const realm = symbolRealm();
    render(realm, [{ font: font('Wingdings'), value: text('JJJJJJJJJJJJ') }], 4);
    const fill = painted(realm, '☺')[0]!;
    const measured = realm.measures.filter((entry) => entry.text === fill.text && entry.font === fill.font);
    expect(measured.length).toBeGreaterThan(0);
  });

  it('keeps one oracle across renders while the realm is unchanged', () => {
    const realm = symbolRealm(WINGDINGS);
    const cells = [{ font: font('Wingdings'), value: text('ü') }];
    const { worksheet, styles } = sheet(cells);
    const symbolFaces = createSymbolFaceOracleCache();
    const probes = () => realm.measures.length;
    renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: 1, cols: 1 }, { dpr: 1, symbolFaces });
    const first = probes();
    renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: 1, cols: 1 }, { dpr: 1, symbolFaces });
    const second = probes() - first;
    const fresh = symbolRealm(WINGDINGS);
    renderViewport(fresh.ctx, worksheet, styles, { row: 1, col: 1, rows: 1, cols: 1 }, { dpr: 1 });
    // The painting context measures only the cell text on the second render;
    // a render without the cache judges on the painting context itself.
    expect(second).toBeLessThan(fresh.measures.length);
    expect(painted(realm, 'ü')).toHaveLength(2);
    // A disposed cache (its workbook destroyed) keeps no oracle: a later
    // render through it judges afresh on its own painting context.
    symbolFaces.dispose();
    const before = probes();
    renderViewport(realm.ctx, worksheet, styles, { row: 1, col: 1, rows: 1, cols: 1 }, { dpr: 1, symbolFaces });
    expect(probes() - before).toBeGreaterThan(second);
  });

  it('keeps a code in its authored face when its conversion is refused', () => {
    // A Unicode-encoded face named Wingdings draws Latin J but not the
    // symbol form; the smiley conversion paints only in colour here.
    const realm = symbolRealm({ wingdings: (ch: string) => ch === 'J' }, undefined, (value) => value.includes('☺'));
    render(realm, [{ font: font('Wingdings'), value: text('Jü') }]);
    expect(painted(realm, 'J')[0]?.font).toMatch(/^15px "Wingdings"/u);
    expect(painted(realm, '✓')[0]?.font).not.toMatch(/Wingdings/u);
  });
});

describe('XLSX symbol-font shape and slicer text', () => {
  it('paints a:sym codes in the symbol face and converts them where it is missing', () => {
    const body: ShapeText = {
      anchor: 't', wrap: 'square', autoFit: 'none',
      paragraphs: [{ align: 'l', runs: [
        { type: 'text', text: 'Item ', bold: false, italic: false, size: 11, fontFace: 'Calibri' },
        { type: 'text', text: 'x', bold: false, italic: false, size: 11, fontFace: 'Calibri', fontFaceSym: 'Wingdings' },
        { type: 'text', text: 'ab', bold: false, italic: false, size: 11, fontFace: 'Symbol' },
      ] }],
    } as ShapeText;
    const missing = symbolRealm();
    drawShapeText(missing.ctx, body, 400, 100, 1);
    expect(painted(missing, '✓')[0]?.font).not.toMatch(/Wingdings/u);
    expect(painted(missing, 'x')[0]?.font).toMatch(/"Calibri"/u);
    expect(painted(missing, 'αβ')).toHaveLength(1);
    expect(missing.fills.some((fill) => /[-]/u.test(fill.text))).toBe(false);

    const accent = symbolRealm();
    drawShapeText(accent.ctx, { ...body, paragraphs: [{ align: 'l', runs: [
      { type: 'text', text: '\uF061\u0301', bold: false, italic: false, size: 11, fontFace: 'Calibri', fontFaceSym: 'Symbol' },
    ] }] } as ShapeText, 400, 100, 1);
    expect(painted(accent, 'α\u0301')).toHaveLength(1);

    const installed = symbolRealm(WINGDINGS);
    drawShapeText(installed.ctx, body, 400, 100, 1);
    expect(painted(installed, '')[0]?.font).toMatch(/"Wingdings"/u);
  });

  it('clips a slicer label by its painted width', () => {
    const realm = symbolRealm();
    const style = { fontFamily: 'Wingdings', fontSize: 11 };
    drawSlicerFrame(realm.ctx, 'JJJJJJJJJJJJJJJJJJJJ', [{ name: 'ü', selected: true }], 0, 0, 120, 120, 1,
      { header: style, selectedItemWithData: style } as never);
    const caption = painted(realm, '☺')[0]!;
    expect(caption.text.endsWith('…')).toBe(true);
    expect(caption.font).not.toMatch(/Wingdings/u);
    expect(painted(realm, '✓')).toHaveLength(1);
  });

  it('converts unstyled slicer text that inherits a symbol-encoded workbook default face', () => {
    // No slicer face: the label paints in the workbook default font (here
    // Wingdings), so its codes convert where that face is missing.
    const realm = symbolRealm();
    bindXlsxCanvasFonts(realm.ctx, { rows: [], defaultFontFamily: 'Wingdings' } as never, undefined, {
      substitutions: new Map(), regularAliases: new Map(), families: new Map(),
    });
    drawSlicerFrame(realm.ctx, 'J', [{ name: 'J', selected: true }], 0, 0, 200, 150, 1, undefined);
    expect(painted(realm, '☺').length).toBeGreaterThan(0);
    expect(realm.fills.some((fill) => fill.text === 'J')).toBe(false);
    // The converted header glyphs keep the header's own size and weight
    // (600 12px), the converted item glyphs the item's (11px).
    expect(painted(realm, '☺')[0]?.font).toMatch(/^600 12px /u);
    expect(painted(realm, '✓')).toHaveLength(0);
  });
});
