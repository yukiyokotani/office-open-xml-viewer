import { describe, it, expect } from 'vitest';
import { fontClassesWithPitches, normalizeFontFamily, normalizeFontFamilyUncached } from './line-layout.js';

describe('normalizeFontFamily — modern family respects w:pitch (§17.8.3.14)', () => {
  it('keeps a variable-pitch modern face off monospace', () => {
    const chain = normalizeFontFamilyUncached(
      'Face A',
      { 'Face A': 'modern' },
      { 'Face A': 'variable' },
    );

    expect(chain).not.toContain('monospace');
    expect(chain.startsWith('"Face A", ')).toBe(true);
    expect(chain).toContain(', sans-serif');
  });

  it('maps a fixed-pitch face to the monospace generic, its Latin face first', () => {
    const chain = normalizeFontFamilyUncached(
      'MonoFace',
      { MonoFace: 'modern' },
      { MonoFace: 'fixed' },
    );

    expect(chain).toMatch(/^"MonoFace", "Courier New", monospace(,|$)/u);
  });

  it('uses fixed pitch when its fontTable spelling differs from the run and class', () => {
    const chain = normalizeFontFamilyUncached(
      'fixedface',
      { FixedFace: 'modern' },
      { FIXEDFACE: 'fixed' },
    );
    expect(chain).toMatch(/^"fixedface", "Courier New", monospace(,|$)/u);
  });

  it('keeps the charset CJK chain ahead of monospace for fixed East Asian faces', () => {
    const chain = normalizeFontFamilyUncached(
      'Fixed CJK Face',
      { 'Fixed CJK Face': 'modern' },
      { 'Fixed CJK Face': 'fixed' },
      undefined,
      { 'Fixed CJK Face': '80' },
    );

    // East-Asia-hinted ambiguous glyphs such as U+25A1 must retain a
    // full-width CJK glyph when the authored face is unavailable.
    expect(chain.startsWith('"Fixed CJK Face", "Noto Sans JP"')).toBe(true);
    expect(chain.endsWith('monospace')).toBe(true);
  });

  it('reads an omitted pitch as default, so modern stays monospace (§17.18.30)', () => {
    expect(normalizeFontFamilyUncached('Face A', { 'Face A': 'modern' })).toMatch(/^"Face A", "Courier New", monospace(,|$)/u);
    // Only an explicit variable pitch overrides the modern family.
    expect(normalizeFontFamilyUncached('Face A', { 'Face A': 'modern' }, { 'Face A': 'variable' }))
      .not.toContain('monospace');
  });

  it('classifies from §17.8.3.13 PANOSE when the family is auto', () => {
    const serif = normalizeFontFamilyUncached('Face P', { 'Face P': 'auto' }, {}, undefined, {},
      { 'Face P': '02020603050405020304' });
    expect(serif).toMatch(/, serif(,|$)/);
    const mono = normalizeFontFamilyUncached('Face M', {}, {}, undefined, {},
      { 'Face M': '02070309020205020404' });
    expect(mono).toMatch(/^"Face M", "Courier New", monospace(,|$)/u);
  });
});

describe('normalizeFontFamily — Arabic charset faces (§17.8.3.2 0xB2)', () => {
  it('leads with the Arabic fallbacks, Naskh first only for a roman face', () => {
    const swiss = normalizeFontFamilyUncached('Arabic Face', { 'Arabic Face': 'swiss' }, {}, undefined,
      { 'Arabic Face': 'B2' });
    const roman = normalizeFontFamilyUncached('Arabic Face', { 'Arabic Face': 'roman' }, {}, undefined,
      { 'Arabic Face': 'B2' });
    const auto = normalizeFontFamilyUncached('Arabic Face', { 'Arabic Face': 'auto' }, {}, undefined,
      { 'Arabic Face': 'B2' });
    expect(swiss.startsWith('"Arabic Face", "Noto Sans Arabic", "Noto Naskh Arabic"')).toBe(true);
    expect(swiss).toContain(', sans-serif');
    expect(roman.startsWith('"Arabic Face", "Noto Naskh Arabic", "Noto Sans Arabic"')).toBe(true);
    expect(roman).toMatch(/, serif(,|$)/);
    expect(auto.startsWith('"Arabic Face", "Noto Sans Arabic"')).toBe(true);
    // The Arabic fallbacks precede any CJK face so Latin/digits stay with them.
    expect(auto.indexOf('Noto Sans Arabic')).toBeLessThan(auto.indexOf('Noto Sans JP'));
  });

  it('routes a face by its font data alone, never by an Arabic-looking name', () => {
    // Identical absent metadata routes identically, whatever the name.
    for (const name of ['Traditional Arabic', 'Sakkal Majalla', 'Arabic Looking Name']) {
      expect(normalizeFontFamilyUncached(name, {}))
        .toBe(normalizeFontFamilyUncached('Any Face', {}).replace('"Any Face"', `"${name}"`));
      expect(normalizeFontFamilyUncached(name, { [name]: 'roman' }))
        .toBe(normalizeFontFamilyUncached('Any Face', { 'Any Face': 'roman' }).replace('"Any Face"', `"${name}"`));
    }
  });

  it('uses the explicit fontTable class when its family casing differs from the run', () => {
    expect(normalizeFontFamilyUncached('face b', { 'Face B': 'roman' }))
      .toBe(normalizeFontFamilyUncached('face b', { 'face b': 'roman' }));
  });

  it('declines conflicting case variants instead of choosing a document-order class', () => {
    const ambiguous = normalizeFontFamilyUncached('face b', {
      'Face B': 'roman',
      'FACE B': 'swiss',
    });
    expect(ambiguous).toBe(normalizeFontFamilyUncached('face b', {}));
  });
});

describe('normalizeFontFamily — one rule for every face', () => {
  it('gives every unclassified face the same tail: Latin Notos before the CJK chain', () => {
    const tail = normalizeFontFamily('Face C').slice('"Face C"'.length);
    for (const face of ['Verdana', 'Meiryo', 'Yu Gothic', 'Segoe UI', 'IPAexGothic', 'MS Mincho', 'SimSun']) {
      expect(normalizeFontFamily(face), face).toBe(`"${face}"${tail}`);
    }
    const chain = normalizeFontFamily('Face C');
    expect(chain.indexOf('"Noto Sans"')).toBeLessThan(chain.indexOf('"Noto Sans JP"'));
    expect(chain).toContain('"Noto Naskh Arabic"');
    expect(chain).toContain('"Noto Sans Hebrew"');
    expect(chain).toContain('"Noto Sans Thai"');
    expect(chain).toContain('"Noto Sans Devanagari"');
    expect(chain).toContain(', sans-serif');
    // One Latin face stands for the generic, the same for every authored face;
    // a font that is that face is not named twice.
    expect(chain).toContain('"Noto Sans", "Arial", sans-serif');
    expect(normalizeFontFamily('Arial')).toBe(`"Arial"${tail.replace('"Arial", ', '')}`);
    for (const platform of ['Helvetica', 'Liberation', 'Hiragino', '"Meiryo', 'Yu Mincho', 'Times New Roman', 'Courier']) {
      expect(chain).not.toContain(platform);
    }
  });

  it('leads a roman face with Latin serif Notos; the serif CJK chain follows', () => {
    const chain = normalizeFontFamily('Face D', { 'Face D': 'roman' });
    expect(chain.startsWith('"Face D", "Noto Serif"')).toBe(true);
    expect(chain.indexOf('"Noto Serif"')).toBeLessThan(chain.indexOf('"Noto Serif JP"'));
    expect(chain).toContain('"Noto Serif Hebrew"');
    expect(chain).toMatch(/, serif(,|$)/);
  });

  // docx-034 regression: with the authored face and the Latin Noto absent, the
  // first available family draws the run's Latin text and sizes its line box.
  // A script fallback the host happens to have (here an Arabic, Hebrew or CJK
  // Noto) placed before the generic became that family, so Cambria/Century
  // rows were drawn and line-spaced by Noto Sans Arabic. Script fallbacks must
  // follow the generic unless the face is of that script.
  it('puts only the class\'s Latin faces, never another script\'s fallback, before the generic', () => {
    const leading = (chain: string) => {
      const parts = chain.split(', ');
      const at = parts.findIndex(part => /^(sans-serif|serif|monospace)$/.test(part));
      expect(at, chain).toBeGreaterThan(0);
      return parts.slice(1, at).map(part => part.replace(/^"|"$/g, ''));
    };
    const cases: [string, Record<string, string>, Record<string, string>, Record<string, string>, string[]][] = [
      ['swiss', { F: 'swiss' }, {}, {}, ['Noto Sans', 'Arial']],
      ['roman', { F: 'roman' }, {}, {}, ['Noto Serif', 'Times New Roman']],
      ['unclassified', {}, {}, {}, ['Noto Sans', 'Arial']],
      ['fixed', { F: 'modern' }, { F: 'fixed' }, {}, ['Courier New']],
      ['JIS roman', { F: 'roman' }, {}, { F: '80' }, ['Noto Serif JP', 'Noto Serif SC', 'Noto Serif TC', 'Noto Serif KR']],
      ['Hangul swiss', { F: 'swiss' }, {}, { F: '81' }, ['Noto Sans KR', 'Noto Sans JP', 'Noto Sans SC', 'Noto Sans TC']],
      ['JIS fixed', { F: 'modern' }, { F: 'fixed' }, { F: '80' }, ['Noto Sans JP', 'Noto Sans SC', 'Noto Sans TC', 'Noto Sans KR']],
    ];
    for (const [label, classes, pitches, charsets, expected] of cases) {
      for (const fallback of [undefined, 'jp', 'sc'] as const) {
        const chain = normalizeFontFamilyUncached('F', classes, pitches, fallback, charsets);
        expect(leading(chain), `${label} / ${fallback}`).toEqual(expected);
      }
    }
    // An Arabic face is of the Arabic script: its Arabic Notos lead.
    const arabic = normalizeFontFamilyUncached('F', { F: 'roman' }, {}, undefined, { F: 'B2' });
    expect(leading(arabic)).toEqual(['Noto Naskh Arabic', 'Noto Sans Arabic', 'Noto Serif', 'Times New Roman']);
  });
});

describe('normalizeFontFamily — CJK language from the fontTable charset', () => {
  const charsetChain = (charset: string, cls: string) => {
    const classes = { 'CJK Face': cls };
    return normalizeFontFamily('CJK Face', fontClassesWithPitches(classes, undefined, { 'CJK Face': charset }));
  };

  it('puts the charset language first: Hangul → KR, GB2312 → SC, Big5 → TC, JIS → JP', () => {
    expect(charsetChain('81', 'swiss').startsWith('"CJK Face", "Noto Sans KR"')).toBe(true);
    expect(charsetChain('86', 'roman').startsWith('"CJK Face", "Noto Serif SC"')).toBe(true);
    expect(charsetChain('88', 'swiss').startsWith('"CJK Face", "Noto Sans TC"')).toBe(true);
    expect(charsetChain('80', 'roman').startsWith('"CJK Face", "Noto Serif JP"')).toBe(true);
  });

  it('does not let a charset-less face borrow a CJK language from its name', () => {
    expect(normalizeFontFamilyUncached('Malgun Gothic', {}, {}, 'jp').indexOf('Noto Sans JP'))
      .toBeLessThan(normalizeFontFamilyUncached('Malgun Gothic', {}, {}, 'jp').indexOf('Noto Sans KR'));
  });
});

// B6: normalizeFontFamily is memoized per-document (keyed on the
// fontFamilyClasses object identity). These pin that memoization is transparent
// — identical inputs give identical results, and two different fontFamilyClasses
// objects never share a cache entry (so the fontTable §17.8.3.10 classification,
// which lives in fontFamilyClasses, still switches the chain).
describe('normalizeFontFamily — per-document memoization is transparent', () => {
  it('returns the identical string on repeated calls with the same classes object', () => {
    const classes = { Arial: 'roman' };
    const a = normalizeFontFamily('Arial', classes);
    const b = normalizeFontFamily('Arial', classes);
    expect(b).toBe(a);
    // roman ⇒ serif tail, so the cached result is the serif chain.
    expect(a).toContain('"Arial"');
    expect(a).toContain('serif');
  });

  it('does not mix results across different fontFamilyClasses objects', () => {
    const asSwiss = normalizeFontFamily('Calibri', { Calibri: 'swiss' });
    const asRoman = normalizeFontFamily('Calibri', { Calibri: 'roman' });
    expect(asSwiss).not.toBe(asRoman);
    expect(asSwiss).toContain(', sans-serif');
    expect(asSwiss).not.toContain('Noto Serif');
    expect(asRoman).toContain('Noto Serif');
    expect(normalizeFontFamily('Calibri', { Calibri: 'swiss' })).not.toBe(asRoman);
  });

  it('handles a null family through the cache without colliding with a real "null" family', () => {
    const classes = {};
    const nullChain = normalizeFontFamily(null, classes);
    expect(normalizeFontFamily(null, classes)).toBe(nullChain);
    const namedNull = normalizeFontFamily('null', classes);
    expect(namedNull).toContain('"null"');
    expect(namedNull).not.toBe(nullChain);
  });
});


describe('document-scoped ambiguous CJK fallback', () => {
  it('keeps Latin Notos ahead of the fallback language chain', () => {
    const sc = normalizeFontFamilyUncached('Arial', {}, {}, 'sc');
    expect(sc.indexOf('"Arial"')).toBeLessThan(sc.indexOf('"Noto Sans SC"'));
    expect(sc.indexOf('"Noto Sans SC"')).toBeLessThan(sc.indexOf('"Noto Sans JP"'));
    // An authored JIS-charset face keeps JP ahead of the SC fallback.
    const jp = normalizeFontFamilyUncached('JP Face', {}, {}, 'sc', { 'JP Face': '80' });
    expect(jp.indexOf('"Noto Sans JP"')).toBeLessThan(jp.indexOf('"Noto Sans SC"'));
  });

  it('builds regional routes without mutating shared source facts', () => {
    const facts = { Arial: 'swiss' };
    expect(normalizeFontFamilyUncached('Arial', facts, {}, 'sc'))
      .toContain('"Noto Sans SC", "Noto Sans TC"');
    expect(normalizeFontFamilyUncached('Arial', facts, {}, 'tc'))
      .toContain('"Noto Sans TC", "Noto Sans SC"');
    expect(facts).toEqual({ Arial: 'swiss' });
  });
});

describe('normalizeFontFamily — w:altName names (§17.8.3.1)', () => {
  it('lists the alternate names after the authored family, in authored order, before every fallback', () => {
    const chain = normalizeFontFamilyUncached(
      'Primary Face', { 'Primary Face': 'roman' }, {}, undefined, {}, {},
      { 'primary face': ['Second Name', 'Third Name'] },
    );

    expect(chain.startsWith('"Primary Face", "Second Name", "Third Name", ')).toBe(true);
    expect(chain).toContain(', serif');
  });

  it('adds nothing to a family without alternates, or to an alternate itself', () => {
    const altNames = { 'Primary Face': ['Second Name'] };
    const plain = normalizeFontFamilyUncached('Other Face', {}, {}, undefined, {}, {});

    expect(normalizeFontFamilyUncached('Other Face', {}, {}, undefined, {}, {}, altNames)).toBe(plain);
    expect(normalizeFontFamilyUncached('Second Name', {}, {}, undefined, {}, {}, altNames))
      .not.toContain('Primary Face');
  });

});

it('tries UI symbols before unrelated scripts while preserving a CJK face’s own coverage', () => {
  const latin = normalizeFontFamilyUncached('Body', { Body: 'swiss' });
  expect(latin).toMatch(/sans-serif, system-ui, .*"Noto Sans JP"/u);
  const cjk = normalizeFontFamilyUncached('Body', { Body: 'swiss' }, {}, undefined, { Body: '80' });
  expect(cjk).toMatch(/"Noto Sans JP".*sans-serif, system-ui/u);
});

it('uses the normalized theme PANOSE when choosing the generic for a mixed-case family', async () => {
  const { classifyDocxFontGeneric } = await import('./layout/text.js');
  const table = { 'Book Face': '02020600000000000000' };
  expect(classifyDocxFontGeneric('BOOK FACE', {}, {}, table)).toBe('serif');
  expect(classifyDocxFontGeneric('Book Face', {}, {}, { ...table, 'BOOK FACE': '020B0600000000000000' })).toBe('sans-serif');
  expect(classifyDocxFontGeneric('Body Face', {}, {}, { 'body face': '02020600000000000000' })).toBe('serif');
});
