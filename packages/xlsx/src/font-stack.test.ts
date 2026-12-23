import { describe, it, expect } from 'vitest';
import { cssTailFor, fontStackFor } from './renderer.js';
import { xlsxWorksheetShapeLineFamilies } from './font-requests.js';
import type { Worksheet } from './types.js';

/** The generic keyword of a CSS family list (script fallbacks follow it). */
const keyword = (stack: string) => stack.split(', ').find((part) => /^(sans-serif|serif|monospace)$/u.test(part));

/** Substitutions a font source loaded (LoadedFontSources.substitutions). */
const LOADED = new Map<string, { family: string; script?: 'arabic' }>([
  ['calibri', { family: 'Carlito' }],
  ['cambria', { family: 'Caladea' }],
  ['franklin gothic book', { family: 'Libre Franklin' }],
  ['sakkal majalla', { family: 'Noto Naskh Arabic', script: 'arabic' }],
  ['noto sans cjk jp', { family: 'Noto Sans JP' }],
]);

/** SpreadsheetML `<font>` data (§18.8.18 family, §18.4.1 charset). */
const ROMAN = { family: 1 } as const;
const SWISS = { family: 2 } as const;
const MODERN = { family: 3 } as const;
const JIS = { charset: 128 } as const;
const HANGUL = { charset: 129 } as const;
const GB2312 = { charset: 134 } as const;
const BIG5 = { charset: 136 } as const;

describe('XLSX shape-line face probes', () => {
  it('collects each sole shape-run face once, only after its worksheet is pulled', () => {
    const worksheet = { rows: [], shapeGroups: [{ shapes: [{ text: { paragraphs: [{ runs: [
      { type: 'text', text: 'z', fontFace: 'Calibri', bold: false, italic: true },
      { type: 'text', text: 'w', fontFace: 'calibri ', bold: true, italic: false },
      { type: 'text', text: 'v', fontFace: 'Arial', fontFaceEa: 'Meiryo', bold: false, italic: false },
      { type: 'text', text: 'u', bold: false, italic: false },
    ] }] } }] }] } as unknown as Worksheet;
    // A run routing East Asian text to another face, and a run naming no
    // face, own no line box of their own (shape-office-line.ts).
    expect(xlsxWorksheetShapeLineFamilies(worksheet)).toEqual(['Calibri']);
  });
});

describe('fontStackFor — default Latin chain (regression)', () => {
  it('uses a loaded same-family regular face after its authored full name', () => {
    expect(fontStackFor('Lato Regular', undefined, '', LOADED, 'Lato').startsWith('"Lato Regular", "Lato", "Arial", sans-serif, "Noto Sans"')).toBe(true);
    expect(fontStackFor('Lato Regular').startsWith('"Lato Regular", "Arial", sans-serif, "Noto Sans"')).toBe(true);
  });

  it('gives an unnamed cell font the sans class and substitutes nothing by default', () => {
    const stack = fontStackFor(null);
    expect(stack.startsWith('"Arial", sans-serif, "Noto Sans"')).toBe(true);
    expect(stack).not.toContain('"Carlito"');
    expect(stack).not.toContain('"Caladea"');
    // Only script-appropriate fallbacks precede the generic.
    expect(stack).not.toContain('"Noto Naskh Arabic"');
    expect(stack).not.toContain('"Noto Sans Arabic"');
    expect(stack).toContain('"Noto Sans Hebrew"');
    expect(stack).toContain('"Noto Sans Thai"');
    expect(stack).toContain('"Noto Sans Devanagari"');
    expect(keyword(stack)).toBe('sans-serif');
  });

  it('keeps the digit stack on the Latin face of the class while promoting script coverage', () => {
    for (const text of ['', '12/31/2026']) {
      expect(fontStackFor('Absent', undefined, text)).toMatch(/^"Absent", "Arial", sans-serif, /);
    }
    for (const text of ['Ω', 'Ж']) {
      expect(fontStackFor('Absent', undefined, text)).toMatch(/^"Absent", "Noto Sans", "Arial", sans-serif/);
    }
  });

  it('leads with a named Latin face, then its generic fallback', () => {
    const stack = fontStackFor('Arial');
    expect(stack.startsWith('"Arial", sans-serif, "Noto Sans"')).toBe(true);
    expect(keyword(stack)).toBe('sans-serif');
    expect(stack).not.toContain('"Carlito"');
    expect(stack).not.toContain('"Caladea"');
  });

  it('keeps same-class generics by default and inserts only loaded substitutes', () => {
    expect(fontStackFor('Calibri').startsWith('"Calibri", "Arial", sans-serif, "Noto Sans"')).toBe(true);
    expect(fontStackFor('Calibri')).not.toContain('"Carlito"');
    const cambria = (subs?: typeof LOADED) =>
      fontStackFor('Cambria', undefined, 'text', subs, undefined, ROMAN);
    expect(cambria().startsWith('"Cambria", "Times New Roman", serif, "Noto Serif"')).toBe(true);
    expect(cambria()).not.toContain('"Caladea"');
    expect(fontStackFor('Calibri', undefined, 'text', LOADED))
      .toBe(`"Calibri", "Carlito", ${cssTailFor(null)}`);
    expect(cambria(LOADED)).toBe(`"Cambria", "Caladea", ${cssTailFor('x', undefined, undefined, '', ROMAN)}`);
    expect(fontStackFor(null, undefined, 'text', LOADED)).not.toContain('"Carlito"');
    // Every authored family takes its own loaded substitute, keyed per family.
    expect(fontStackFor('Franklin Gothic Book', undefined, 'text', LOADED))
      .toBe(`"Franklin Gothic Book", "Libre Franklin", ${cssTailFor(null)}`);
    expect(fontStackFor('Calibri Light', undefined, 'text', LOADED)).not.toContain('"Carlito"');
    expect(fontStackFor('Cambria Math', undefined, 'text', LOADED)).not.toContain('"Caladea"');
    expect(fontStackFor('Arial', undefined, 'text', LOADED)).not.toContain('"Carlito"');
  });

  it('inserts a script-scoped substitute only for text of its script', () => {
    expect(fontStackFor('Sakkal Majalla', undefined, 'Latin', LOADED)).not.toContain('"Noto Naskh Arabic", Arial');
    expect(fontStackFor('Sakkal Majalla', undefined, 'مرحبا', LOADED)
      .startsWith('"Sakkal Majalla", "Noto Naskh Arabic", ')).toBe(true);
  });

  it('adds Arabic support only for Arabic text without importing a serif face into a sans tail', () => {
    expect(fontStackFor('Arial', undefined, 'Latin')).not.toContain('Noto Sans Arabic');
    const sans = fontStackFor('Arial', undefined, 'العربية');
    expect(sans).toContain('"Noto Sans Arabic"');
    expect(sans).not.toContain('"Noto Naskh Arabic"');
    const serif = fontStackFor('Cambria', undefined, 'العربية', undefined, undefined, ROMAN);
    expect(serif).toContain('"Noto Naskh Arabic"');
    expect(keyword(serif)).toBe('serif');
    // Arabic text reaches the Arabic Notos before the keyword; Latin text in
    // the same face keeps every script fallback after it, so a host's Arabic
    // face never draws or sizes Latin text (docx-034 regression).
    expect(serif.indexOf('"Noto Naskh Arabic"')).toBeLessThan(serif.indexOf(', serif'));
    const latin = fontStackFor('Cambria', 'jp', 'Latin', undefined, undefined, ROMAN);
    expect(latin.startsWith('"Cambria", "Times New Roman", serif')).toBe(true);
    const han = fontStackFor('Cambria', 'jp', 'A一', undefined, undefined, ROMAN);
    expect(han.indexOf('"Noto Serif JP"')).toBeLessThan(han.indexOf(', serif'));
    for (const text of ['Aあ', 'A한']) {
      const kana = fontStackFor('Cambria', 'jp', text, undefined, undefined, ROMAN);
      expect(kana.indexOf('"Noto Serif JP"'), text).toBeLessThan(kana.indexOf(', serif'));
    }
  });
});

describe('fontStackFor — the Latin face ahead of the generic', () => {
  it('joins every non-CJK face and stays out of a face recorded as East Asian', () => {
    for (const face of ['Calibri', 'Aptos Narrow', 'Face Nobody Knows']) {
      expect(fontStackFor(face, 'jp', 'Total 702.6', undefined, undefined, SWISS)).toMatch(/", "Arial", sans-serif, /);
      expect(fontStackFor(face, 'jp', 'Total', undefined, undefined, { family: 2, ...JIS })).not.toContain('"Arial"');
    }
    expect(fontStackFor('明朝', 'jp', 'Total', undefined, undefined, { family: 1, ...JIS })).not.toContain('"Times New Roman"');
  });

  it('draws the Latin part of a mixed cell ahead of the CJK chain', () => {
    expect(fontStackFor('Calibri', 'jp', 'Total 合計')).toMatch(/^"Calibri", "Arial", "Noto Sans JP", .*, sans-serif, /);
  });
});

describe('fontStackFor — CJK language-specific Noto ordering', () => {
  it('orders the CJK chain from the recorded charset and leads with a loaded distribution name', () => {
    const jis = (subs?: typeof LOADED) =>
      fontStackFor(' Noto Sans CJK JP ', undefined, '', subs, undefined, JIS);
    expect(jis().startsWith('"Noto Sans CJK JP", "Noto Sans JP", ')).toBe(true);
    expect(jis(LOADED)).toBe(jis());
    expect(jis().match(/"Noto Sans JP"/g)).toHaveLength(1);
    // A loaded naming substitution follows the authored face even without data.
    expect(fontStackFor(' Noto Sans CJK JP ', undefined, '', LOADED)
      .startsWith('"Noto Sans CJK JP", "Noto Sans JP", ')).toBe(true);
    // No data: the face name chooses no CJK chain.
    expect(fontStackFor('Noto Sans CJK JP')).not.toContain('"Noto Sans JP"');

    const serif = cssTailFor('Noto Serif CJK KR', undefined, undefined, '', { ...HANGUL, ...ROMAN });
    expect(serif.startsWith('"Noto Serif KR"')).toBe(true);
    expect(keyword(serif)).toBe('serif');
  });

  it('Korean sans (Malgun Gothic) → Noto Sans KR leads the tail', () => {
    const tail = cssTailFor('Malgun Gothic', undefined, undefined, '', HANGUL);
    expect(tail.startsWith('"Noto Sans KR"')).toBe(true);
    expect(tail.indexOf('Noto Sans KR')).toBeLessThan(tail.indexOf('Noto Sans JP'));
    expect(keyword(tail)).toBe('sans-serif');
  });

  it('Simplified Chinese serif (SimSun) → Noto Serif SC leads', () => {
    const tail = cssTailFor('SimSun', undefined, undefined, '', { ...GB2312, ...ROMAN });
    expect(tail.startsWith('"Noto Serif SC"')).toBe(true);
    expect(keyword(tail)).toBe('serif');
  });

  it('Simplified Chinese sans (Microsoft YaHei) → Noto Sans SC leads', () => {
    expect(cssTailFor('Microsoft YaHei', undefined, undefined, '', GB2312).startsWith('"Noto Sans SC"')).toBe(true);
  });

  it('Traditional Chinese (PMingLiU serif, JhengHei sans)', () => {
    expect(cssTailFor('PMingLiU', undefined, undefined, '', { ...BIG5, ...ROMAN }).startsWith('"Noto Serif TC"')).toBe(true);
    expect(cssTailFor('Microsoft JhengHei', undefined, undefined, '', BIG5).startsWith('"Noto Sans TC"')).toBe(true);
  });

  it('a JIS-charset face leads with Noto Sans JP', () => {
    // Japanese workbooks record MS PGothic as family 3 (Modern) with charset
    // 128; the CJK chain keeps its sans form for it.
    const tail = cssTailFor('Meiryo', undefined, undefined, '', { ...JIS, ...MODERN });
    expect(tail.startsWith('"Noto Sans JP"')).toBe(true);
    expect(keyword(tail)).toBe('sans-serif');
    // Latin glyphs fall back by generic class, not to an unrelated Office face.
    expect(tail).not.toContain('Arial');
    expect(tail).not.toContain('"Carlito"');
    expect(tail).not.toContain('"Caladea"');
  });

  it('non-CJK sans named face uses a generic sans chain', () => {
    expect(keyword(cssTailFor('Arial'))).toBe('sans-serif');
    expect(cssTailFor('Arial')).not.toContain('"Carlito"');
  });
});

describe('cssTailFor / fontStackFor — Latin serif & mono (bug fix)', () => {
  it('a Roman-family face the host lacks degrades to a serif, not sans', () => {
    const tail = cssTailFor('Century', undefined, undefined, '', ROMAN);
    expect(keyword(tail)).toBe('serif');
    // The name alone classifies nothing.
    expect(keyword(cssTailFor('Century'))).toBe('sans-serif');
    expect(tail).not.toContain('"Caladea"');
    // Pure Latin serif — no CJK Noto face should lead the chain.
    expect(tail).not.toMatch(/Noto Serif (?:JP|SC|TC|KR)/u);
  });

  it('fontStackFor leads with the named serif face then a generic serif tail', () => {
    const stack = fontStackFor('Century', undefined, '', undefined, undefined, ROMAN);
    expect(stack).toBe(`"Century", ${cssTailFor('Century', undefined, undefined, '', ROMAN)}`);
    expect(stack.startsWith('"Century", "Times New Roman", serif, "Noto Serif"')).toBe(true);
  });

  it('a Swiss family ends in sans-serif', () => {
    expect(keyword(cssTailFor('Times New Roman', undefined, undefined, '', SWISS))).toBe('sans-serif');
  });

  it('a Modern-family face the host lacks degrades to monospace (ST_FontFamily §17.18.30)', () => {
    expect(cssTailFor('Consolas', undefined, undefined, '', MODERN)).toBe('"Courier New", monospace');
    expect(keyword(cssTailFor('Consolas'))).toBe('sans-serif');
  });

  it('adds the text\'s script fallbacks before a bare monospace keyword without malformed lists', () => {
    const stack = fontStackFor('Consolas', 'sc', '漢', undefined, undefined, MODERN);
    expect(stack).toBe('"Consolas", "Courier New", "Noto Sans SC", "Noto Sans TC", "Noto Sans JP", "Noto Sans KR", monospace');
    const arabic = fontStackFor('Consolas', undefined, 'مرحبا', undefined, undefined, MODERN);
    expect(arabic).toMatch(/^"Consolas", "Noto Sans Arabic".*, monospace$/u);
    expect(fontStackFor('Consolas', 'sc', 'x', undefined, undefined, MODERN)).toBe('"Consolas", "Courier New", monospace');
    for (const value of [stack, arabic]) {
      expect(value).not.toMatch(/,\s*,|^,|,$/u);
      expect(value.split(', ').filter((token) => !token.startsWith('"'))).toEqual(['monospace']);
    }
  });

  it('regression: a Latin sans face / unnamed cell still ends in sans-serif', () => {
    expect(keyword(cssTailFor('Arial'))).toBe('sans-serif');
    expect(keyword(fontStackFor(null))).toBe('sans-serif');
    // Faces without data share one tail, whatever their names say.
    expect(cssTailFor('Century Gothic')).toBe(cssTailFor('Verdana'));
  });

  it('regression: CJK serif/sans ordering follows the recorded family', () => {
    const roman = cssTailFor('SimSun', undefined, undefined, '', { ...GB2312, ...ROMAN });
    expect(roman.startsWith('"Noto Serif SC"')).toBe(true);
    expect(keyword(roman)).toBe('serif');
    const swiss = cssTailFor('Microsoft YaHei', undefined, undefined, '', { ...GB2312, ...SWISS });
    expect(swiss.startsWith('"Noto Sans SC"')).toBe(true);
    expect(keyword(swiss)).toBe('sans-serif');
  });
});


it('uses per-workbook fallback only for Han while preserving authored regions', () => {
  for (const family of [null, 'Calibri', 'Arial']) {
    const sc = fontStackFor(family, 'sc', '漢');
    expect(sc).not.toContain('"Carlito"');
    if (family !== 'Arial') {
      const optedIn = fontStackFor(family, 'sc', '漢', LOADED);
      expect(optedIn.indexOf('"Carlito"')).toBeLessThan(optedIn.indexOf('"Noto Sans SC"'));
    }
    expect(sc.indexOf('"Noto Sans SC"')).toBeLessThan(sc.indexOf('"Noto Sans JP"'));
    const tc = fontStackFor(family, 'tc', '漢');
    expect(tc.indexOf('"Noto Sans TC"')).toBeLessThan(tc.indexOf('"Noto Sans SC"'));
    expect(fontStackFor(family, 'sc', '→')).not.toContain('Noto Sans SC');
  }
  const jp = fontStackFor('Meiryo', 'sc', '→', undefined, undefined, JIS);
  expect(jp.indexOf('"Noto Sans JP"')).toBeGreaterThan(-1);
  expect(jp.indexOf('"Noto Sans JP"')).toBeLessThan(jp.indexOf('"Noto Sans SC"'));
});
