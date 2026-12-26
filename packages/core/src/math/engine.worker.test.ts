import { describe, expect, it } from 'vitest';
import { mathMLToSvg } from './engine.js';
import { mathToMathML } from './mathml.js';

describe('MathJax engine outside Window', () => {
  it('typesets through LiteDOM when document is unavailable', async () => {
    expect(typeof document).toBe('undefined');

    const output = await mathMLToSvg(
      '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi><mo>+</mo><mn>1</mn></math>',
    );

    expect(output.svg).toContain('<svg');
    expect(output.widthEm).toBeGreaterThan(0);
    expect(output.ascentEm).toBeGreaterThan(0);
  });

  it('keeps representative equations inside the worker Canvas SVG vocabulary', async () => {
    const equations = [
      '<math xmlns="http://www.w3.org/1998/Math/MathML"><mfrac><mi>a</mi><mi>b</mi></mfrac></math>',
      '<math xmlns="http://www.w3.org/1998/Math/MathML"><msqrt><mrow><msup><mi>x</mi><mn>2</mn></msup><mo>+</mo><mn>1</mn></mrow></msqrt></math>',
      '<math xmlns="http://www.w3.org/1998/Math/MathML"><mfenced><mtable><mtr><mtd><mi>a</mi></mtd><mtd><mi>b</mi></mtd></mtr><mtr><mtd><mi>c</mi></mtd><mtd><mi>d</mi></mtd></mtr></mtable></mfenced></math>',
      '<math xmlns="http://www.w3.org/1998/Math/MathML"><mover><mi>x</mi><mo>¯</mo></mover><mo>=</mo><munderover><mo>∑</mo><mn>1</mn><mi>n</mi></munderover><msub><mi>x</mi><mi>i</mi></msub></math>',
    ];
    const names = new Set<string>();
    for (const equation of equations) {
      const output = await mathMLToSvg(equation);
      for (const match of output.svg.matchAll(/<\/?([A-Za-z][\w:-]*)/g)) {
        names.add(match[1].toLowerCase());
      }
    }

    expect([...names].sort()).toEqual(['g', 'path', 'rect', 'svg']);
  });

  it('renders accented Latin glyphs as STIX2 paths in every OMML math style', async () => {
    for (const variant of ['normal', 'italic', 'bold', 'bold-italic']) {
      const output = await mathMLToSvg(
        `<math xmlns="http://www.w3.org/1998/Math/MathML"><mi mathvariant="${variant}">á</mi></math>`,
      );
      expect(output.svg).toMatch(/<path[^>]*data-c="E1"/);
      expect(output.svg).not.toContain('<text');
    }
  });

  it('pads no box above or below an accent, a bar or a limit', async () => {
    const extents = async (body: string) =>
      mathMLToSvg(`<math xmlns="http://www.w3.org/1998/Math/MathML" display="block">${body}</math>`);
    const sum = await extents('<munderover><mo largeop="true">∑</mo><mn>1</mn><mn>1</mn></munderover>');
    // The ink of the lower limit ends the box: 1 has no descender.
    const bottom = Math.min(...[...sum.svg.matchAll(/translate\([-\d.]+,([-\d.]+)\)/g)].map((m) => Number(m[1])));
    expect(sum.descentEm).toBeCloseTo(-bottom / 1000, 2);

    const under = await extents('<munder accentunder="true"><mi>x</mi><mo stretchy="true">―</mo></munder>');
    expect(under.descentEm).toBeLessThan(0.3);
    const arrow = await extents('<mover accent="true"><mi>a</mi><mo stretchy="true">\u20D7</mo></mover>');
    expect(arrow.widthEm).toBeLessThan(0.6);
  });

  it('keeps array rows a line apart without a strut around the array', async () => {
    const extents = async (rows: string[]) => mathMLToSvg(mathToMathML([{
      kind: 'array', align: 'center',
      rows: rows.map((text) => [[{ kind: 'run', text, style: 'italic' }]]),
    }], true));
    const [one, three] = [await extents(['1']), await extents(['1', '1', '1'])];
    const height = (e: { ascentEm: number; descentEm: number }) => e.ascentEm + e.descentEm;
    expect(height(one)).toBeLessThan(0.7);
    expect(height(three) - height(one)).toBeCloseTo(2 * 1.2, 1);
  });

  it('leaves the limit distance of the font between a brace and its label', async () => {
    const label = [{ kind: 'run' as const, text: 'z', style: 'italic' as const }];
    const brace = (pos: 'top' | 'bot') => ({
      kind: 'groupChr' as const, char: pos === 'top' ? '\u23DE' : '\u23DF', pos,
      base: [{ kind: 'run' as const, text: 'x+y', style: 'italic' as const }],
    });
    const under = brace('bot');
    const over = brace('top');
    // The parser's group for control characters of another size changes nothing.
    const [u, uz, o, oz] = await Promise.all([
      [under], [{ kind: 'limit' as const, base: [{ kind: 'group' as const, items: [under] }], lower: label }],
      [over], [{ kind: 'limit' as const, base: [over], upper: label }],
    ].map((nodes) => mathMLToSvg(mathToMathML(nodes, true))));
    // LowerLimitBaselineDropMin; a z has almost nothing below its baseline.
    expect(uz.descentEm - u.descentEm).toBeCloseTo(0.67, 1);
    // UpperLimitBaselineRiseMin and the .33em of a script-size z.
    expect(oz.ascentEm - o.ascentEm).toBeCloseTo(0.3 + 0.33, 1);
  });

  it('sets a fraction in a line of text by the shifts of the math font', async () => {
    const shifts = async (attributes: string) => {
      const { svg } = await mathMLToSvg(
        `<math xmlns="http://www.w3.org/1998/Math/MathML"><mstyle displaystyle="false"><mfrac${attributes}>`
          + '<mi>a</mi><mi>b</mi></mfrac></mstyle></math>',
      );
      return [...svg.matchAll(/translate\([-\d.]+,([-\d.]+)\)/g)].map((m) => Number(m[1]));
    };
    expect(await shifts('')).toEqual([585, -585]);
    // Without a bar: those of a stack.
    expect(await shifts(' linethickness="0"')).toEqual([470, -385]);
  });

  it('draws the bar of a fraction as wide as its widest part', async () => {
    const width = async (body: string) => {
      const { svg, widthEm } = await mathMLToSvg(
        `<math xmlns="http://www.w3.org/1998/Math/MathML" display="block">${body}</math>`,
      );
      const bars = [...svg.matchAll(/<rect[^>]*?\swidth="([-\d.]+)"/g)].map((m) => Number(m[1]) / 1000);
      return { widthEm, bar: Math.max(0, ...bars) };
    };
    const [part, fraction] = [await width('<mi>m</mi>'), await width('<mfrac><mi>m</mi><mi>i</mi></mfrac>')];
    expect(fraction.widthEm).toBeCloseTo(part.widthEm, 3);
    expect(fraction.bar).toBeCloseTo(part.widthEm, 3);
    // Around a fraction the bar stands out on both sides.
    const nested = await width('<mfrac><mrow><mfrac><mi>m</mi><mi>i</mi></mfrac></mrow><mi>i</mi></mfrac>');
    const script = await width('<mstyle displaystyle="false"><mfrac><mi>m</mi><mi>i</mi></mfrac></mstyle>');
    expect(nested.bar).toBeCloseTo(script.widthEm + 0.2, 2);
    expect(nested.widthEm).toBeCloseTo(nested.bar, 3);
  });

  it('uses a synchronous fallback for an excluded range on repeated conversion', async () => {
    const equation = '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>Ж</mi></math>';
    for (let attempt = 0; attempt < 2; attempt++) {
      const output = await mathMLToSvg(equation);
      expect(output.svg).toContain('>Ж</text>');
    }
  });
});
