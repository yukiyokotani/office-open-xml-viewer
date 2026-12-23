import { describe, expect, it } from 'vitest';
import { DEFAULT_KINSOKU_RULES } from '@silurus/ooxml-core';
import { layoutLines, type LayoutLine, type LayoutSeg, type LayoutTextSeg } from './line-layout.js';

// ─────────────────────────────────────────────────────────────────────────────
// Trailing IDEOGRAPHIC SPACE (U+3000) line-end allowance. A vertical one-glyph
// column authored as "char + U+3000" pairs (a common Japanese form-label idiom:
// "申　請　事　項…" in a one-glyph-wide cell) must produce ONE VISIBLE GLYPH PER
// LINE: Word lets the trailing fullwidth space hang past the line end (JLReq
// line-end ideographic-space handling; UAX #14 treats the break opportunity
// after it) instead of wrapping it, so the next line starts at the next visible
// character. Charging the trailing U+3000's advance doubled the label pitch
// (alternating glyph/space lines) in the split-form document class.
// ECMA-376 §17.3.1.16 enables kinsoku but does not govern this; the allowance
// (WORD_IDEOGRAPHIC_SPACE_LINE_END) is scoped to TRAILING U+3000 only — leading/interior fullwidth
// spaces keep their width (authors indent with them), and ASCII space handling
// is untouched.
// ─────────────────────────────────────────────────────────────────────────────

function makeLinearCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const fontSize = (): number => Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText: (text: string) => {
      const size = fontSize();
      return {
        width: [...text].length * size * 0.5,
        fontBoundingBoxAscent: size * 0.8,
        fontBoundingBoxDescent: size * 0.2,
        actualBoundingBoxAscent: size * 0.8,
        actualBoundingBoxDescent: size * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

function textSeg(text: string): LayoutTextSeg {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'T', vertAlign: null, measuredWidth: 0,
  } as unknown as LayoutTextSeg;
}

function lay(segs: LayoutSeg[], width: number, wordWrap = true): LayoutLine[] {
  return layoutLines(
    makeLinearCtx(), segs, width, 0, 1, [], undefined, {}, 0,
    DEFAULT_KINSOKU_RULES, undefined, 36, width, false,
    undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined,
    undefined, undefined, undefined, undefined, wordWrap,
  );
}

const lineTexts = (lines: LayoutLine[]): string[] =>
  lines.map((l) => l.segments.filter((s): s is LayoutTextSeg => 'text' in s).map((s) => s.text).join(''));

describe('trailing U+3000 line-end allowance', () => {
  it('lays a char+U+3000 label out one visible glyph per line (the trailing space hangs)', () => {
    // Glyph = 5pt at the stub metric; width 6pt fits ONE glyph but not glyph+space.
    const lines = lay([textSeg('申　請　事　項　及　び　理　由')], 6);
    const texts = lineTexts(lines);
    // 8 lines, each starting with its visible glyph; the trailing space rides
    // its glyph's line instead of wrapping onto its own.
    expect(texts).toHaveLength(8);
    expect(texts.map((t) => [...t][0])).toEqual(['申', '請', '事', '項', '及', 'び', '理', '由']);
    // No line consists of the fullwidth space alone.
    expect(texts.some((t) => [...t].every((c) => c === '　'))).toBe(false);
  });

  it.each([15, 15 - 1e-12, 15.5, 12])('hangs U+3000 from a further run on a line that is full (band %d)', (band) => {
    // Three 5pt glyphs: the room left is zero, round-off or half a point, or
    // the third glyph starts the line the spaces end.
    const [first, second] = band === 12 ? ['国の', '字'] : ['国の字', ''];
    expect(lineTexts(lay([textSeg('国の字'), textSeg('　多発')], band)))
      .toEqual(band === 12 ? [first, `${second}　`, '多発'] : ['国の字　', '多発']);
    expect(lineTexts(lay([textSeg('国の字'), textSeg('　　多発')], band)).slice(0, 2))
      .toEqual(band === 12 ? [first, `${second}　　`] : ['国の字　　', '多発']);
  });

  it('hangs the trailing U+3000 even when the glyph alone overflows the band (force-fit)', () => {
    // The real form label's cell content band is NARROWER than one glyph
    // (21pt cell minus default margins ≈ 10pt < a 12pt glyph): every glyph is
    // force-fitted alone. The following fullwidth space must ride the SAME
    // line (hanging) — otherwise it force-fits onto its own line and doubles
    // the pitch. Width 4 < glyph 5 at the stub metric.
    const lines = lay([textSeg('申　請　事')], 4);
    const texts = lineTexts(lines);
    expect(texts.map((t) => [...t][0])).toEqual(['申', '請', '事']);
    expect(texts.some((t) => [...t].every((c) => c === '　'))).toBe(false);
  });

  it('keeps interior U+3000 width-bearing (two glyphs + space fit together)', () => {
    const lines = lay([textSeg('申　請')], 16); // 5+5+5=15 <= 16 — one line
    expect(lineTexts(lines)).toEqual(['申　請']);
  });

  it('keeps leading U+3000 width-bearing (authored fullwidth indent)', () => {
    const lines = lay([textSeg('　申')], 16); // 5+5 <= 16 — one line, space kept
    expect(lineTexts(lines)).toEqual(['　申']);
  });

  it.each([1, 2, 3, 9])('hangs %d U+3000 at the paragraph end, in one run or several', (count) => {
    // 見出し is 15pt; the band takes the text and not a single space.
    const spaces = '　'.repeat(count);
    for (const segs of [
      [textSeg(`見出し${spaces}`)],
      [textSeg('見出し'), textSeg(spaces)],
      [{ ...textSeg('見出し'), sourceRunIndex: 0 }, { ...textSeg(spaces), sourceRunIndex: 0, joinPrev: true as const }],
      [textSeg('見出し'), ...[...spaces].map((space) => textSeg(space))],
    ]) expect(lineTexts(lay(segs, 16))).toEqual([`見出し${spaces}`]);
    expect(lineTexts(lay([textSeg(`　　${spaces}`)], 16))).toEqual([`　　${spaces}`]);
  });

  it('does not split paragraph-final spaces out of atomic OOXML text cells', () => {
    const fitText = {
      ...textSeg('見出し　　'),
      fitTextRegionIndex: 0,
      fitTextRegionStart: true,
      fitTextRegionEnd: true,
      fitTextVal: 300,
    };
    const tateChuYoko = {
      ...textSeg('12　　'),
      tateChuYoko: true,
    };
    const ruby = {
      ...textSeg('見出し　　'),
      ruby: { text: 'みだし', fontSizePt: 5 },
    };

    const fitTextSegments = lay([fitText], 4).flatMap((line) => line.segments)
      .filter((segment): segment is LayoutTextSeg => 'text' in segment);
    expect(fitTextSegments).toHaveLength(1);
    expect(fitTextSegments[0]?.text).toBe('見出し　　');
    expect(fitTextSegments[0]?.fitTextRegionIndex).toBe(0);

    const tateChuYokoSegments = lay([tateChuYoko], 20).flatMap((line) => line.segments)
      .filter((segment): segment is LayoutTextSeg => 'text' in segment);
    expect(tateChuYokoSegments).toHaveLength(1);
    expect(tateChuYokoSegments[0]?.text).toBe('12　　');
    expect(tateChuYokoSegments[0]?.tateChuYoko).toBe(true);

    const rubySegments = lay([ruby], 20).flatMap((line) => line.segments)
      .filter((segment): segment is LayoutTextSeg => 'text' in segment);
    expect(rubySegments.filter((segment) => segment.ruby !== undefined)).toHaveLength(1);
    expect(rubySegments.map((segment) => segment.text).join('')).toBe('見出し　　');
  });

  it('hangs U+3000 after Latin text as after East Asian text', () => {
    const latin = { ...textSeg('A'), sourceRunIndex: 0 };
    expect(lineTexts(lay([latin, { ...textSeg('　　'), sourceRunIndex: 0, joinPrev: true }], 6))).toEqual(['A　　']);
    expect(lineTexts(lay([latin, textSeg('　')], 5))).toEqual(['A　']);
    const mixed = { ...textSeg('漢A'), sourceRunIndex: 1 };
    expect(lineTexts(lay([mixed, { ...textSeg('　'), sourceRunIndex: 1, joinPrev: true }], 10))).toEqual(['漢A　']);
  });

  it('charges U+3000 as a cell where w:wordWrap is off (§17.3.1.45)', () => {
    const off = (segs: LayoutSeg[], width: number): string[] => lineTexts(lay(segs, width, false));
    const joined = { ...textSeg('　　'), sourceRunIndex: 0, joinPrev: true as const };
    // One space on a full line, several, and spaces with room for one of them.
    expect(off([textSeg('見出し　')], 15)).toEqual(['見出し', '　']);
    expect(off([textSeg('見出し　　　　　')], 15)).toEqual(['見出し', '　　　', '　　']);
    expect(off([textSeg('見出し　　')], 20)).toEqual(['見出し　', '　']);
    // The same from a run of its own, joined or not.
    expect(off([textSeg('見出し'), textSeg('　　')], 15)).toEqual(['見出し', '　　']);
    expect(off([{ ...textSeg('見出し'), sourceRunIndex: 0 }, joined], 15)).toEqual(['見出し', '　　']);
    // Inside a paragraph, and after a character that is forced onto its line.
    expect(off([textSeg('国の字　多発')], 15)).toEqual(['国の字', '　多発']);
    expect(off([textSeg('申　請')], 4)).toEqual(['申', '　', '請']);
  });

  it('does not change ASCII trailing-space behavior', () => {
    const lines = lay([textSeg('ab '), textSeg('cd')], 12); // 'ab ' fit-width 10 (trailing collapse), cd next
    const texts = lineTexts(lines);
    expect(texts[0].startsWith('ab')).toBe(true);
  });
});
