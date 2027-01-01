import { afterEach, describe, expect, it, vi } from 'vitest';
import { formatLocalizedExcelShortDate } from '@silurus/ooxml-core';
import { OFFICE_FONT_SUBSTITUTIONS } from '@silurus/ooxml-core/internal/font-sources';
import { XlsxFontDemand } from './font-source-load.js';
import { bindCellFontLanguage } from './internal/cell-font-language.js';
import type { CellFont, ParsedWorkbook, Row, Worksheet } from './types.js';

const font = (name: string | null, extra: Partial<CellFont> = {}): CellFont =>
  ({ name, bold: false, italic: false, underline: false, strike: false, size: 11, color: null, ...extra });

function workbook(overrides: Partial<{ fonts: CellFont[]; sharedStrings: ParsedWorkbook['sharedStrings']; numFmts: { numFmtId: number; formatCode: string }[]; cellXfs: object[] }> = {}): ParsedWorkbook {
  return {
    styles: {
      fonts: overrides.fonts ?? [font('Calibri')],
      fills: [], borders: [],
      cellXfs: overrides.cellXfs ?? [{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }],
      numFmts: overrides.numFmts ?? [],
      dxfs: [],
    },
    sharedStrings: overrides.sharedStrings ?? [],
    workbook: { sheets: [] },
  } as unknown as ParsedWorkbook;
}

const textRow = (text: string, styleIndex = 0): Row =>
  ({ index: 1, height: null, cells: [{ col: 1, row: 1, styleIndex, value: { type: 'text', text } }] }) as unknown as Row;

const sheet = (rows: Row[], extra: Partial<Worksheet> = {}) =>
  ({ rows, charts: [], images: [], shapeGroups: [], ...extra }) as unknown as Worksheet;

const scalarsOf = (text: string) => [...text].map((ch) => ch.codePointAt(0) as number);

describe('XLSX font-source demand', () => {
  it('demands every style and rich-run font, the base of a regular full name, and no face for an unnamed font', () => {
    const demand = new XlsxFontDemand(workbook({
      fonts: [font('Lato Regular'), font(null, { bold: true }), font('Cambria', { italic: true })],
      sharedStrings: [{ text: 'ab', runs: [{ text: 'ab', font: { name: 'Roboto', bold: true, italic: false } }] }] as never,
    }), 'jp', OFFICE_FONT_SUBSTITUTIONS).take();
    expect(demand?.families).toEqual(['Lato Regular', 'Lato', 'Cambria', 'Roboto']);
    expect(demand?.fallbackFamilies).toEqual([]);
  });

  it('demands printable ASCII, workbook text and number-format literals, and the formatter name tables', () => {
    const demand = new XlsxFontDemand(workbook({
      numFmts: [{ numFmtId: 164, formatCode: '"€"#,##0.00' }, { numFmtId: 165, formatCode: 'dddd mmmm' }],
      cellXfs: [{ numFmtId: 164, fontId: 0 }, { numFmtId: 165, fontId: 0 }, { numFmtId: 31, fontId: 0 }],
      sharedStrings: [{ text: 'Straße' }] as never,
    }), 'jp', []).take();
    const scalars = new Set(demand?.scalars as number[]);
    for (const cp of [...scalarsOf(' ~09AZaz…ß€年月日'), ...scalarsOf('Wednesday September')]) {
      expect(scalars.has(cp), `U+${cp.toString(16)}`).toBe(true);
    }
    // Built-in 31 (yyyy"年"m"月"d"日") is in use; Japanese weekdays are not.
    expect(scalars.has('曜'.codePointAt(0) as number)).toBe(false);
  });

  it('demands the host locale separators that numbers paint (#2346)', () => {
    vi.stubGlobal('navigator', { language: 'fr-FR' });
    try {
      const demand = new XlsxFontDemand(workbook(), 'jp', []).take();
      expect(new Set(demand?.scalars as number[]).has(0x202f)).toBe(true);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('adds script fallbacks for the text the workbook paints', () => {
    const demand = new XlsxFontDemand(workbook({ sharedStrings: [{ text: '漢字' }] as never }), 'sc', []).take();
    expect(demand?.fallbackFamilies).toEqual(['Noto Sans SC', 'Noto Serif SC']);
  });

  it('emits per-sheet deltas with only new families and scalars, and none when nothing is new', () => {
    const demand = new XlsxFontDemand(workbook(), 'jp', []);
    demand.take();
    expect(demand.take()).toBeNull();
    demand.rows([textRow('ABC')]);
    expect(demand.take()).toBeNull();
    demand.rows([textRow('Ωmega')]);
    const delta = demand.take();
    expect(delta?.families).toEqual([]);
    expect(delta?.scalars).toEqual(scalarsOf('Ω'));
    expect(delta?.fallbackFamilies).toEqual(['Noto Sans', 'Noto Serif']);
    const ws = sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'preset', name: 'rect' }, text: {
      paragraphs: [{ runs: [{ type: 'text', text: 'Шрифт', fontFace: 'Nunito', bold: true, italic: false, size: 11 }] }],
    } }] }] as never });
    demand.worksheetParts(ws);
    const shapeDelta = demand.take();
    expect(shapeDelta?.families).toEqual(['Nunito']);
    expect(shapeDelta?.fallbackFamilies).toEqual([]);
    expect(shapeDelta?.scalars).toEqual(scalarsOf('Шрифт').filter((cp, i, all) => all.indexOf(cp) === i));
    demand.worksheetParts(ws);
    expect(demand.take()).toBeNull();
  });

  it('demands the region of the charset of a shape face, and the first text face for a marker without its own', () => {
    const shapes = (paragraph: object, vert?: string) => sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'preset', name: 'rect' }, text: {
      paragraphs: [paragraph], vert,
    } }] }] as never });
    const text = (value: string, fontFace: string, fontCharset?: number) =>
      ({ type: 'text', text: value, fontFace, bold: false, italic: false, size: 11, ...(fontCharset === undefined ? {} : { fontCharset }) });
    const demanded = (paragraph: object, vert?: string, region: 'jp' | 'sc' = 'jp') => {
      const demand = new XlsxFontDemand(workbook(), region, []);
      demand.take();
      demand.worksheetParts(shapes(paragraph, vert));
      return demand.take();
    };
    expect(demanded({ runs: [text('\u76f4', 'SimSun', -122)] })?.fallbackFamilies).toEqual(['Noto Sans SC', 'Noto Serif SC']);
    // Only the Korean face holds Hangul.
    expect(demanded({ runs: [text('\uc548 \u65e5', 'MS PGothic', -128)] })?.fallbackFamilies)
      .toEqual(['Noto Sans JP', 'Noto Serif JP', 'Noto Sans KR', 'Noto Serif KR']);
    // Stacked text paints Han with `a:ea`, to which the charset does not
    // belong: the region of the document decides.
    const stacked = { runs: [{ ...text('\u76f4', 'MS PGothic', -128), fontFaceEa: 'SimSun' }] };
    expect(demanded(stacked, undefined, 'sc')?.fallbackFamilies).toEqual(['Noto Sans JP', 'Noto Serif JP']);
    expect(demanded(stacked, 'wordArtVert', 'sc')?.fallbackFamilies)
      .toEqual(['Noto Sans JP', 'Noto Serif JP', 'Noto Sans SC', 'Noto Serif SC']);
    // U+F06C of Wingdings paints as U+25CF where the face is absent.
    const marker = { type: 'char', char: '\uF06C' };
    expect(demanded({ bullet: marker, runs: [text('a', 'Wingdings')] })?.scalars).toContain(0x25cf);
  });

  it('demands for printable-ASCII text in a style font exactly what the same text demands as a rich run', () => {
    // A rich run names its face, so it is always collected; plain shared and
    // cell text in a style font must add the same scalars (none beyond the
    // sentinel text), a symbol-encoded style font's conversions included.
    const texts = ['Total', '100%', "<=>~ 'a'", ''];
    for (const fonts of [[font('Calibri')], [font('Calibri'), font('Wingdings')]]) {
      const cellXfs = fonts.map((_, fontId) => ({ numFmtId: 0, fontId, fillId: 0, borderId: 0 }));
      const cells = (rich: boolean): Row[] => fonts.flatMap((face, styleIndex) => texts.map((text) => ({
        index: 1, height: null, cells: [{
          col: 1, row: 1, styleIndex,
          value: { type: 'text', text, ...(rich ? { runs: [{ text, font: { name: face.name } }] } : {}) },
        }],
      }) as unknown as Row));
      const collected = (rich: boolean) => {
        const demand = new XlsxFontDemand(workbook({
          fonts, cellXfs,
          sharedStrings: texts.map((text) => (rich ? { text, runs: [{ text, font: { name: 'Calibri' } }] } : { text })) as never,
        }), 'jp', OFFICE_FONT_SUBSTITUTIONS);
        const first = demand.take();
        demand.rows(cells(rich), sheet([]));
        return [first, demand.take()];
      };
      expect(collected(false)).toEqual(collected(true));
      expect(collected(false)[1]).toBeNull();
    }
  });

  it('scans only rows a growing worksheet added since the last delta', () => {
    const demand = new XlsxFontDemand(workbook(), 'jp', []);
    demand.take();
    const ws = sheet([textRow('α')]);
    demand.newRowsOf(ws);
    expect(demand.take()?.scalars).toEqual(scalarsOf('α'));
    ws.rows.push(textRow('β'));
    demand.newRowsOf(ws);
    expect(demand.take()?.scalars).toEqual(scalarsOf('β'));
  });

  it('proves a script-scoped substitute only from text painted in that family', () => {
    const demand = new XlsxFontDemand(workbook({
      fonts: [font('Calibri'), font('Sakkal Majalla')],
      cellXfs: [{ numFmtId: 0, fontId: 0 }, { numFmtId: 0, fontId: 1 }],
    }), 'jp', OFFICE_FONT_SUBSTITUTIONS);
    expect(demand.take()?.substituteScripts?.['sakkal majalla']).toEqual([]);
    // Arabic text in a Calibri cell proves nothing for Sakkal Majalla.
    demand.rows([textRow('مرحبا', 0)]);
    expect(demand.take()?.substituteScripts?.['sakkal majalla']).toBeUndefined();
    demand.rows([textRow('مرحبا', 1)]);
    const widened = demand.take();
    expect(widened?.families).toEqual(['Sakkal Majalla']);
    expect(widened?.substituteScripts?.['sakkal majalla']).toEqual(['arabic']);
  });

  it("declines to 'all' for paint the model text does not spell", () => {
    const cases: Array<[string, (demand: XlsxFontDemand) => void, ParsedWorkbook?]> = [
      ['region-map chart', (d) => d.worksheetParts(sheet([], { charts: [{ chart: { chartType: 'regionMap', themeMinorFontLatin: 'Aptos' } }] } as never))],
      ['unknown shape text direction', (d) => d.worksheetParts(sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'preset', name: 'rect' },
        text: { vert: 'diagonal', paragraphs: [] } }] }] } as never))],
    ];
    for (const [label, add, wb] of cases) {
      const demand = new XlsxFontDemand(wb ?? workbook(), 'jp', []);
      const first = demand.take();
      add(demand);
      const scalars = wb ? first?.scalars : demand.take()?.scalars;
      expect(scalars, label).toBe('all');
    }
  });

  it('needs no load-time demand for metafile pictures and fills or equations', () => {
    // A metafile demands its text records' scalars when it plays (core
    // bindMetafileFontDemand); an equation paints a converted raster or nothing.
    const cases: Array<[string, (demand: XlsxFontDemand) => void]> = [
      ['metafile chart fill', (d) => d.worksheetParts(sheet([], { charts: [{ chart: { chartType: 'bar',
        series: [{ fill: { fillType: 'image', imagePath: 'xl/media/image1.emf', mimeType: 'image/x-emf' } }] } }] } as never))],
      ['equation', (d) => d.worksheetParts(sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'preset', name: 'rect' },
        text: { paragraphs: [{ runs: [{ type: 'math', nodes: [], display: false }] }] } }] }] } as never))],
      ['metafile picture', (d) => d.worksheetParts(sheet([], { images: [{ imagePath: 'xl/media/image1.emf', mimeType: 'image/x-emf' }] } as never))],
      ['metafile shape fill', (d) => d.worksheetParts(sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'image', imagePath: 'xl/media/image2.wmf', mimeType: 'image/x-wmf' } }] }] } as never))],
    ];
    for (const [label, add] of cases) {
      const demand = new XlsxFontDemand(workbook(), 'jp', []);
      demand.take();
      add(demand);
      expect(demand.take()?.scalars ?? [], label).not.toBe('all');
    }
  });

  it('demands chart labels, vertical forms and mirrored partners instead of every subset', () => {
    const scalarsOf = (add: (demand: XlsxFontDemand) => void, wb?: ParsedWorkbook) => {
      const demand = new XlsxFontDemand(wb ?? workbook(), 'jp', []);
      const first = demand.take();
      add(demand);
      const scalars = wb ? first?.scalars : demand.take()?.scalars;
      expect(scalars).not.toBe('all');
      return new Set(scalars as number[]);
    };
    // Chart text: authored strings and the painter's synthesized literals.
    const chart = scalarsOf((d) => d.worksheetParts(sheet([], { charts: [{ chart: { chartType: 'bar', title: '売上', series: [{ name: 'Δ' }] } }] } as never)));
    for (const ch of '売上Δ≤²') expect(chart.has(ch.codePointAt(0)!), ch).toBe(true);
    // Vertical presentation forms: stacked cells and vertical shape text.
    const stacked = scalarsOf(() => undefined, workbook({ cellXfs: [{ numFmtId: 0, fontId: 0, textRotation: 255 }] }));
    expect(stacked.has(0xfe11)).toBe(true);
    for (const vert of ['eaVert', 'mongolianVert', 'wordArtVert', 'vert270']) {
      const shape = scalarsOf((d) => d.worksheetParts(sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'preset', name: 'rect' },
        text: { vert, paragraphs: [{ rtl: true, runs: [{ type: 'text', text: 'あ«', fontFace: 'Meiryo', bold: false, italic: false, size: 11 }] }] } }] }] } as never)));
      expect(shape.has(0xbb), vert).toBe(true);
      expect(shape.has(0xfe11), vert).toBe(vert !== 'vert270');
    }
    // RTL reading order: no longer every subset (mirrored partners are core's).
    scalarsOf(() => undefined, workbook({ cellXfs: [{ numFmtId: 0, fontId: 0, readingOrder: 2 }] }));
  });

  it('demands chart faces and theme Japanese cell faces with the sheet', () => {
    const demand = new XlsxFontDemand(workbook(), 'jp', []);
    demand.take();
    demand.worksheetParts(sheet([], { charts: [{ chart: { title: { fontFace: '+mj-lt' }, themeMajorFontLatin: 'Aptos Display' } }] } as never));
    expect(demand.take()?.families).toEqual(['Aptos Display']);
  });

  it('demands the East Asian face stacked WordArt text paints CJK characters with', () => {
    const demand = new XlsxFontDemand(workbook(), 'jp', []);
    demand.take();
    demand.worksheetParts(sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'preset', name: 'rect' }, text: {
      vert: 'wordArtVert',
      paragraphs: [{ runs: [{ type: 'text', text: '縦書き', fontFace: 'Latin Face', fontFaceEa: 'EA Face', bold: false, italic: false, size: 11 }] }],
    } }] }] as never }));
    expect(demand.take()?.families).toEqual(['Latin Face', 'EA Face']);
  });

  it('preloads the CJK faces a later style font\'s own charset paints with', () => {
    // Font 0 records SHIFTJIS (128), so the workbook Han hint is JP; font 1
    // records GB2312 (134), whose stack leads with the SC chain for its text.
    const demand = new XlsxFontDemand(workbook({
      fonts: [font('Example JP', { charset: 128 }), font('Example SC', { charset: 134 })],
      cellXfs: [{ numFmtId: 0, fontId: 0 }, { numFmtId: 0, fontId: 1 }],
    }), 'jp', []);
    demand.take();
    demand.rows([textRow('漢', 1)]);
    // The style font's route alone, with no generic JP demand ahead of it.
    expect(demand.take()?.fallbackFamilies).toEqual(['Noto Sans SC', 'Noto Serif SC']);
  });

  it('routes unstyled slicer item CJK through the workbook default font\'s charset', () => {
    // Font 0 records GB2312 (134): an item state without a face paints with
    // it (renderer slicerFont), whose stack leads with the SC chain.
    const demand = new XlsxFontDemand(workbook({ fonts: [font('Example SC', { charset: 134 })] }), 'jp', []);
    demand.take();
    demand.worksheetParts(sheet([], { slicers: [{ caption: 'Latin', items: [{ name: '漢あ', selected: true }] }] } as never));
    expect(demand.take()?.fallbackFamilies).toEqual(expect.arrayContaining(['Noto Sans SC']));
  });

  it('charges slicer text without its own face to the theme face the default font paints with', () => {
    // In a Japanese session a default font with a scheme paints in the theme's
    // Japanese face, whose records are not those of the authored name.
    const labels = (japanese: boolean) => {
      const demand = new XlsxFontDemand(workbook({ fonts: [font('Example SC', { charset: 134, scheme: 'minor' })] }), 'jp', []);
      demand.take();
      const parts = sheet([], {
        themeJapaneseMinorFont: 'Example JP',
        slicers: [{ caption: '漢', items: [{ name: 'x', selected: true }] }],
      } as never);
      bindCellFontLanguage(parts, japanese);
      demand.worksheetParts(parts);
      return demand.take()?.fallbackFamilies;
    };
    expect(labels(true)).toEqual(['Noto Sans JP', 'Noto Serif JP']);
    expect(labels(false)).toEqual(['Noto Sans SC', 'Noto Serif SC']);
  });

  it('feeds number-format output into script evidence as well as scalars', () => {
    // Built-in 31 paints yyyy"年"m"月"d"日" in a numeric-only workbook.
    const demand = new XlsxFontDemand(workbook({ cellXfs: [{ numFmtId: 31, fontId: 0 }] }), 'jp', []).take();
    expect(demand?.fallbackFamilies).toEqual(['Noto Sans JP', 'Noto Serif JP']);
  });

  describe('built-in 14 under the host locale', () => {
    afterEach(() => vi.unstubAllGlobals());

    it("demands 'all' for a calendar whose output the formatter cannot enumerate", () => {
      vi.stubGlobal('navigator', { language: 'zh-TW-u-ca-roc' });
      // Serial 1 paints a Republic-of-China era prefix (民國前…).
      expect(formatLocalizedExcelShortDate(1)).toContain('前');
      const demand = new XlsxFontDemand(workbook({ cellXfs: [{ numFmtId: 14, fontId: 0 }] }), 'jp', []).take();
      expect(demand?.scalars).toBe('all');
    });

    it('stays finite for a Gregorian, ASCII-digit locale and covers its separators', () => {
      vi.stubGlobal('navigator', { language: 'de-DE' });
      const demand = new XlsxFontDemand(workbook({ cellXfs: [{ numFmtId: 14, fontId: 0 }] }), 'jp', []).take();
      expect(demand?.scalars).not.toBe('all');
      const scalars = new Set(demand?.scalars as number[]);
      for (const ch of formatLocalizedExcelShortDate(45_000)) expect(scalars.has(ch.codePointAt(0) as number), ch).toBe(true);
    });
  });

  it('proves the scripts of a locale/calendar date output it cannot enumerate', () => {
    vi.stubGlobal('navigator', { language: 'zh-TW-u-ca-roc' });
    try {
      // Numeric-only workbook: built-in 14 paints 民國…, the only CJK text.
      const demand = new XlsxFontDemand(workbook({ cellXfs: [{ numFmtId: 14, fontId: 0 }] }), 'tc', []).take();
      expect(demand?.scalars).toBe('all');
      expect(demand?.fallbackFamilies).toEqual(['Noto Sans TC', 'Noto Serif TC']);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  describe('every painted text source feeds scalar demand and its family\'s script evidence', () => {
    const SCOPED = 'Sakkal Majalla';
    const shapeWith = (text: string) => sheet([], { shapeGroups: [{ shapes: [{ geom: { type: 'preset', name: 'rect' }, text: {
      paragraphs: [{ runs: [{ type: 'text', text, fontFace: SCOPED, bold: false, italic: false, size: 11 }] }],
    } }] }] as never });
    const slicerWith = (caption: string, item: string) => sheet([], { slicers: [{
      caption, items: [{ name: item, selected: true }],
      style: { header: { fontFamily: SCOPED }, selectedItemWithData: { fontFamily: SCOPED }, unselectedItemWithData: { fontFamily: SCOPED } },
    }] } as never);
    const scopedWorkbook = (extra: Parameters<typeof workbook>[0] = {}) => workbook({
      fonts: [font('Calibri'), font(SCOPED)],
      cellXfs: [{ numFmtId: 0, fontId: 0 }, { numFmtId: 0, fontId: 1 }],
      ...extra,
    });
    // [source, demand built from a text painted in the scoped family]
    const SOURCES: Array<[string, (text: string) => XlsxFontDemand]> = [
      ['cell text', (text) => { const d = new XlsxFontDemand(scopedWorkbook(), 'jp', OFFICE_FONT_SUBSTITUTIONS); d.rows([textRow(text, 1)]); return d; }],
      ['rich run', (text) => { const d = new XlsxFontDemand(scopedWorkbook(), 'jp', OFFICE_FONT_SUBSTITUTIONS);
        d.rows([{ index: 1, height: null, cells: [{ col: 1, row: 1, styleIndex: 0, value: { type: 'text', text,
          runs: [{ text, font: { name: SCOPED, bold: false, italic: false, underline: false, strike: false } }] } }] } as never]); return d; }],
      ['shared string run', (text) => new XlsxFontDemand(scopedWorkbook({ sharedStrings: [{ text,
        runs: [{ text, font: { name: SCOPED, bold: false, italic: false } }] }] as never }), 'jp', OFFICE_FONT_SUBSTITUTIONS)],
      ['shape text', (text) => { const d = new XlsxFontDemand(scopedWorkbook(), 'jp', OFFICE_FONT_SUBSTITUTIONS); d.worksheetParts(shapeWith(text)); return d; }],
      ['slicer caption', (text) => { const d = new XlsxFontDemand(scopedWorkbook(), 'jp', OFFICE_FONT_SUBSTITUTIONS); d.worksheetParts(slicerWith(text, 'x')); return d; }],
      ['slicer item', (text) => { const d = new XlsxFontDemand(scopedWorkbook(), 'jp', OFFICE_FONT_SUBSTITUTIONS); d.worksheetParts(slicerWith('x', text)); return d; }],
      ['number format literal', (text) => new XlsxFontDemand(scopedWorkbook({
        numFmts: [{ numFmtId: 164, formatCode: `0" ${text}"` }],
        cellXfs: [{ numFmtId: 0, fontId: 0 }, { numFmtId: 164, fontId: 1 }],
      }), 'jp', OFFICE_FONT_SUBSTITUTIONS)],
    ];
    const collect = (demand: XlsxFontDemand) => {
      const deltas = [demand.take(), demand.take()].filter(Boolean);
      return {
        scalars: deltas.some((d) => d!.scalars === 'all') ? 'all' as const : new Set(deltas.flatMap((d) => d!.scalars as number[])),
        scripts: deltas.flatMap((d) => d!.substituteScripts?.['sakkal majalla'] ?? []),
      };
    };
    for (const [source, build] of SOURCES) {
      it(source, () => {
        const greek = collect(build('Ωμεγα'));
        expect(greek.scalars, source).not.toBe('all');
        for (const ch of 'Ωμεγα') expect((greek.scalars as Set<number>).has(ch.codePointAt(0) as number), `${source} ${ch}`).toBe(true);
        expect(greek.scripts, source).toEqual([]);
        expect(collect(build('مرحبا')).scripts, source).toContain('arabic');
      });
    }
    it('chart text: its scalars are demanded and it paints only unscoped substitutes', () => {
      const demand = new XlsxFontDemand(scopedWorkbook(), 'jp', OFFICE_FONT_SUBSTITUTIONS);
      demand.take();
      demand.worksheetParts(sheet([], { charts: [{ chart: { title: 'مرحبا', titleFontFace: SCOPED } }] } as never));
      const delta = demand.take();
      expect(delta?.scalars).toEqual(expect.arrayContaining([...'مرحبا'].map((ch) => ch.codePointAt(0))));
      expect(delta?.substituteScripts?.['sakkal majalla'] ?? []).toEqual([]);
    });
  });
});
