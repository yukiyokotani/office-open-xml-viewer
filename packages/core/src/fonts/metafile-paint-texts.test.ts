import { describe, expect, it, vi } from 'vitest';
import { metafileDemandScalars, metafilePaintTexts, visitMetafilePaintTexts } from '../internal/metafile-font-demand.js';
import { emfTextFixture, metafilePaintedTexts, wmfFixture, wmfRecords as r } from '../testing/metafile-paint.js';

const bytes = (...values: number[]) => new Uint8Array(values);
const ascii = (text: string) => new TextEncoder().encode(text);

/** Painted scalars the demand misses, as U+XXXX. */
function missing(metafile: Uint8Array): string[] {
  const demand = metafileDemandScalars(metafile);
  if (demand === 'all') throw new Error('unexpected all demand');
  const demanded = new Set(demand);
  const painted = new Set(metafilePaintedTexts(metafile).flatMap((text) => [...text].map((ch) => ch.codePointAt(0)!)));
  return [...painted].filter((cp) => !demanded.has(cp)).map((cp) => `U+${cp.toString(16).toUpperCase().padStart(4, '0')}`);
}

const scalarsOf = (metafile: Uint8Array) => {
  const demand = metafileDemandScalars(metafile);
  return demand === 'all' ? demand : new Set(demand);
};

describe('metafile text demand covers what the players measure and paint', () => {
  it('WMF text in single-byte, double-byte and symbol character sets (MS-WMF 2.3.3.5)', () => {
    const wmf = wmfFixture([
      r.setWindowExt(1000, 1000),
      r.createFont('Arial'), // 0
      r.createFont('MS Mincho', { charset: 128 }), // 1: Shift-JIS
      r.createFont('Symbol', { charset: 2 }), // 2: published repertoire
      r.createFont('Wingdings', { charset: 2 }), // 3: no repertoire: host decides
      r.createFont('Arial', { charset: 161, weight: 600 }), // 4: Greek
      r.selectObject(0), r.textOut(bytes(0x43, 0x80, 0xe9, 0x20)),
      r.selectObject(1), r.extTextOut(bytes(0x93, 0xfa, 0x96, 0x7b, 0x41)),
      r.selectObject(2), r.textOut(bytes(0x61, 0x62, 0xb6)),
      r.selectObject(3), r.extTextOut(bytes(0x4a, 0xe0), 0x0004),
      r.selectObject(4), r.textOut(bytes(0xe1, 0xe2)),
    ]);
    expect(metafilePaintedTexts(wmf).join('')).toContain('日本');
    expect(missing(wmf)).toEqual([]);
    const demanded = scalarsOf(wmf) as Set<number>;
    for (const ch of 'C€é 日本Aαβ∂αβ') expect(demanded.has(ch.codePointAt(0)!), ch).toBe(true);
    // Wingdings keeps its font codes when the host has it.
    expect(demanded.has(0xf04a)).toBe(true);
  });

  it('WMF DEFAULT_CHARSET text: published symbol faces and printable ASCII (#2622)', () => {
    const wmf = wmfFixture([
      r.setWindowExt(1000, 1000),
      r.createFont('Symbol', { charset: 1 }), // 0: published symbol encoding
      r.createFont('Arial', { charset: 1 }), // 1: no symbol encoding: printable ASCII only
      r.selectObject(0), r.extTextOut(bytes(0x3d, 0x2b, 0x61)),
      r.selectObject(1), r.textOut(bytes(0x41, 0xe9)), r.textOut(bytes(0x5a)),
    ]);
    expect(missing(wmf)).toEqual([]);
    const demanded = scalarsOf(wmf) as Set<number>;
    for (const ch of '=+α\uf03d\uf061Z') expect(demanded.has(ch.codePointAt(0)!), ch).toBe(true);
    for (const ch of 'é\uf0e9') expect(demanded.has(ch.codePointAt(0)!), ch).toBe(false);
    // A META_TEXTOUT with a negative (signed) StringLength resolves no
    // DEFAULT_CHARSET text, in demand as in playback.
    const negative = wmfFixture([
      r.setWindowExt(1000, 1000), r.createFont('Arial', { charset: 1 }), r.selectObject(0),
      r.textOut(new Uint8Array(0x8000).fill(0x5a)),
    ]);
    expect(missing(negative)).toEqual([]);
    expect((scalarsOf(negative) as Set<number>).has(0x5a)).toBe(false);
  });

  it('follows the selected font through the object table and saved DC levels', () => {
    const wmf = wmfFixture([
      r.setWindowExt(1000, 1000),
      r.createPen(), // 0
      r.createFont('Arial'), // 1
      r.createFont('MS Gothic', { charset: 128 }), // 2
      r.selectObject(1),
      r.saveDc(),
      r.selectObject(2), r.textOut(bytes(0x82, 0xa0)), // あ
      r.restoreDc(-1),
      r.textOut(bytes(0x82, 0xa0)), // ANSI ‚ and a non-breaking space
      r.deleteObject(1), // the selected font: no font, nothing paints
      r.textOut(bytes(0x88, 0x9f)),
      r.deleteObject(0),
      r.createFont('MS Gothic', { charset: 128 }), // takes slot 0
      r.selectObject(0), r.textOut(bytes(0x88, 0x9f)), // 亜
    ]);
    expect(metafilePaintedTexts(wmf)).toEqual(expect.arrayContaining(['あ', '\u201a\u00a0', '亜']));
    expect(missing(wmf)).toEqual([]);
    const demanded = scalarsOf(wmf) as Set<number>;
    for (const ch of 'あ‚\u00a0亜') expect(demanded.has(ch.codePointAt(0)!), ch).toBe(true);
    // The bytes painted with no font selected are not decoded at all.
    expect(demanded.has(0x02c6)).toBe(false);
  });

  it('a glyph-index string, a vertical face and an unselected text paint nothing', () => {
    const wmf = wmfFixture([
      r.setWindowExt(1000, 1000),
      r.textOut(ascii('ÿ')),
      r.createFont('@MS Mincho', { charset: 128 }), r.selectObject(0), r.textOut(bytes(0x93, 0xfa)),
      r.createFont('Arial'), r.selectObject(1), r.extTextOut(bytes(0x10, 0x11), 0x0010),
    ]);
    expect(metafilePaintedTexts(wmf).filter((text) => /[^\x20-\x7e]/u.test(text))).toEqual([]);
    expect(metafilePaintTexts(wmf)).toEqual([]);
  });

  it('EMF EXTTEXTOUTW strings, with the symbol repertoire conversion (MS-EMF 2.3.5.8)', () => {
    const plain = emfTextFixture('Arial', ['Größe 漢字', 'x→y']);
    expect(metafilePaintedTexts(plain)).toEqual(expect.arrayContaining(['Größe 漢字', 'x→y']));
    expect(missing(plain)).toEqual([]);
    const symbol = emfTextFixture('Symbol', ['\uf061\uf0b6'], { charset: 2 });
    expect(metafilePaintedTexts(symbol)).toContain('α∂');
    expect(missing(symbol)).toEqual([]);
  });

  it('keeps MT Extra conversion in playback for both EMF and WMF', () => {
    const emf = emfTextFixture('MT Extra', ['\uf04c'], { charset: 2 });
    const wmf = wmfFixture([
      r.setWindowExt(1000, 1000), r.createFont('MT Extra', { charset: 2 }),
      r.selectObject(0), r.textOut(bytes(0x4c)),
    ]);
    for (const picture of [emf, wmf]) {
      expect(metafilePaintedTexts(picture)).toContain('⋯');
      const demand = scalarsOf(picture);
      expect(demand).toContain(0xf04c);
      expect(demand).not.toContain(0x22ef);
    }
  });

  it('stops reading EMF records at the first declined string', () => {
    const readsUntilStop = (trailing: number) => {
      const emf = emfTextFixture('Arial', ['first', ...Array(trailing).fill('later')]);
      const reads = vi.spyOn(DataView.prototype, 'getUint32');
      const visited: string[] = [];
      try {
        visitMetafilePaintTexts(emf, (text) => { visited.push(text); return false; });
        return { visited, reads: reads.mock.calls.length };
      } finally {
        reads.mockRestore();
      }
    };
    const first = readsUntilStop(0);
    expect(first.visited).toEqual(['first']);
    expect(readsUntilStop(100)).toEqual(first);
  });

  it('both the font-coded text and the substitute text of a symbol face without a published encoding', () => {
    const wmf = wmfFixture([
      r.setWindowExt(1000, 1000),
      r.createFont('Private Symbols', { charset: 2, pitchAndFamily: 0x12 }), // 0: Symbol
      r.createFont('Private Symbols', { charset: 2 }), // 1: Wingdings
      r.selectObject(0), r.textOut(bytes(0x30, 0x62)),
      r.selectObject(1), r.textOut(bytes(0x30, 0x20, 0x62)),
    ]);
    expect(missing(wmf)).toEqual([]);
    const demanded = scalarsOf(wmf) as Set<number>;
    for (const ch of '\uf030\uf0620β\u{1f5c0} ♌') expect(demanded.has(ch.codePointAt(0)!), ch).toBe(true);
  });

  it('excludes sentinel-only text from ANSI EMF font demand', () => {
    const demand = scalarsOf(emfTextFixture('Arial', ['\uf001'], { charset: 0 }));
    expect(demand).toContain(0xf001);
    expect(demand).not.toContain(0x0041);
  });

  it('streams record by record and stops when the visitor does', () => {
    // A large picture of repeated symbol-charset text: each record's texts
    // are visited as it is walked, never accumulated.
    const records = Array.from({ length: 5000 }, () => r.textOut(bytes(0x61, 0x62, 0xb6, 0xe0)));
    const wmf = wmfFixture([r.setWindowExt(1000, 1000), r.createFont('Wingdings', { charset: 2 }), r.selectObject(0), ...records]);
    let visits = 0;
    visitMetafilePaintTexts(wmf, () => { visits++; return visits < 3; });
    expect(visits).toBe(3);
    const demand = metafileDemandScalars(wmf);
    expect(demand).not.toBe('all');
    expect((demand as readonly number[]).length).toBeLessThan(64);
    // A declined text ends the walk: the rest of the picture is not decoded.
    const lone = emfTextFixture('Arial', ['\ud800', ...Array.from({ length: 100 }, (_, index) => `text ${index}`)]);
    visits = 0;
    visitMetafilePaintTexts(lone, () => { visits++; return false; });
    expect(visits).toBe(1);
    expect(metafileDemandScalars(lone)).toBe('all');
  });

  it('bytes no player plays demand nothing beyond the measurement sentinels', () => {
    expect(metafilePaintTexts(ascii('\x1f\x8b gzip wmz'))).toEqual([]);
    expect(metafilePaintTexts(new Uint8Array(0))).toEqual([]);
  });
});
