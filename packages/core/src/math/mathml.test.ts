import { describe, it, expect } from 'vitest';
import { mathToMathML } from './mathml';
import type { MathNode } from '../types/math';

function scriptedRun(
  text: string,
  style: Extract<MathNode, { kind: 'run' }>['style'],
  script: 'double-struck' | 'fraktur' | 'monospace' | 'roman' | 'sans-serif' | 'script',
): MathNode {
  return { kind: 'run', text, style, __script: script } as MathNode;
}

describe('mathToMathML', () => {
  it('wraps in a math element with display mode', () => {
    const ml = mathToMathML([{ kind: 'run', text: 'x', style: 'italic' }], true);
    expect(ml).toContain('<math');
    expect(ml).toContain('display="block"');
    expect(ml).toContain('<mi>x</mi>');
  });

  it('tokenizes runs into mi/mn/mo by class', () => {
    const ml = mathToMathML([{ kind: 'run', text: 'a+12=b', style: 'italic' }], false);
    expect(ml).toContain('<mi>a</mi>');
    expect(ml).toContain('<mo>+</mo>');
    expect(ml).toContain('<mn>12</mn>');
    expect(ml).toContain('<mo>=</mo>');
    expect(ml).toContain('<mi>b</mi>');
  });

  it('marks roman style as mathvariant=normal', () => {
    const ml = mathToMathML([{ kind: 'run', text: 'd', style: 'roman' }], false);
    expect(ml).toContain('mathvariant="normal"');
  });

  it('maps OMML script, fraktur, and double-struck runs to distinct MathML variants', () => {
    const ml = mathToMathML(
      [
        scriptedRun('A', 'roman', 'script'),
        scriptedRun('B', 'roman', 'fraktur'),
        scriptedRun('C', 'roman', 'double-struck'),
      ],
      false,
    );
    expect(ml).toContain('<mi mathvariant="script">A</mi>');
    expect(ml).toContain('<mi mathvariant="fraktur">B</mi>');
    expect(ml).toContain('<mi mathvariant="double-struck">C</mi>');
  });

  it('combines OMML script families with bold and italic style where MathML supports it', () => {
    const ml = mathToMathML(
      [
        scriptedRun('S', 'bold', 'script'),
        scriptedRun('F', 'boldItalic', 'fraktur'),
        scriptedRun('I', 'italic', 'sans-serif'),
        scriptedRun('B', 'boldItalic', 'sans-serif'),
      ],
      false,
    );
    expect(ml).toContain('mathvariant="bold-script"');
    expect(ml).toContain('mathvariant="bold-fraktur"');
    expect(ml).toContain('mathvariant="sans-serif-italic"');
    expect(ml).toContain('mathvariant="sans-serif-bold-italic"');
  });

  it('emits mfrac / msup / msqrt / msubsup', () => {
    const nodes: MathNode[] = [
      {
        kind: 'fraction',
        num: [{ kind: 'run', text: '1', style: 'italic' }],
        den: [
          {
            kind: 'radical',
            radicand: [
              { kind: 'sup', base: [{ kind: 'run', text: 'x', style: 'italic' }], sup: [{ kind: 'run', text: '2', style: 'italic' }] },
            ],
          },
        ],
      },
    ];
    const ml = mathToMathML(nodes, true);
    expect(ml).toContain('<mfrac>');
    expect(ml).toContain('<msqrt>');
    expect(ml).toContain('<msup>');
  });

  it('builds n-ary limits with munderover', () => {
    const ml = mathToMathML(
      [
        {
          kind: 'nary',
          op: '∑',
          sub: [{ kind: 'run', text: 'i', style: 'italic' }],
          sup: [{ kind: 'run', text: 'n', style: 'italic' }],
          body: [{ kind: 'run', text: 'i', style: 'italic' }],
        },
      ],
      true,
    );
    expect(ml).toContain('<munderover>');
    expect(ml).toContain('∑');
  });

  it('emits munder for a lower limit (lim)', () => {
    const ml = mathToMathML(
      [
        {
          kind: 'limit',
          base: [{ kind: 'run', text: 'lim', style: 'roman' }],
          lower: [{ kind: 'run', text: 'n→∞', style: 'italic' }],
        },
      ],
      true,
    );
    expect(ml).toContain('<munder>');
  });

  it('emits an mtable for an eqArr with alternating alignment', () => {
    const ml = mathToMathML(
      [
        {
          kind: 'array',
          align: 'eq',
          rows: [
            [[{ kind: 'run', text: 'x', style: 'italic' }], [{ kind: 'run', text: '=1+2+3', style: 'italic' }]],
            [[], [{ kind: 'run', text: '=6', style: 'italic' }]],
          ],
        },
      ],
      true,
    );
    expect(ml).toContain('<mtable');
    expect(ml).toContain('columnalign="right left"');
    expect(ml).toContain('<mtr>');
  });

  it('emits mover accent for an accented base', () => {
    const ml = mathToMathML(
      [{ kind: 'accent', char: '^', base: [{ kind: 'run', text: 'x', style: 'italic' }] }],
      false,
    );
    expect(ml).toContain('accent="true"');
  });

  it('sets a bar at the gap of a rule and an accent with its own glyph', () => {
    const base: MathNode[] = [{ kind: 'run', text: 'x', style: 'italic' }];
    const bar = (pos: 'top' | 'bot') => mathToMathML([{ kind: 'bar', pos, base }], true);
    expect(bar('bot')).toContain('<munder accentunder="true">');
    expect(bar('top')).toContain('<mover accent="true">');
    // The arrow and the hat widen with a long base only in the accent glyphs.
    for (const char of ['\u20D7', '\u0302', '\u0307']) {
      expect(mathToMathML([{ kind: 'accent', char, base }], true))
        .toContain(`<mover accent="true"><mrow><mi>x</mi></mrow><mo stretchy="true">${char}</mo></mover>`);
    }
  });

  it('escapes XML metacharacters', () => {
    const ml = mathToMathML([{ kind: 'run', text: 'a<b', style: 'italic' }], false);
    expect(ml).toContain('&lt;');
    expect(ml).not.toContain('<mo><</mo>');
  });

  // ── §22.1.2.81 phant — the visualization bug: a hidden base must be wrapped ──
  it('wraps a hidden (show=false) phantom in mphantom so its base is invisible', () => {
    const ml = mathToMathML(
      [{ kind: 'phant', show: false, zeroDesc: true, base: [{ kind: 'run', text: 'y', style: 'italic' }] }],
      false,
    );
    // The base is enclosed in <mphantom> (invisible, occupies space) — it must NOT
    // leak as a visible <mi>y</mi> outside a phantom.
    expect(ml).toContain('<mphantom>');
    expect(ml).toContain('<mphantom><mi>y</mi></mphantom>');
    // zeroDesc → mpadded depth="0".
    expect(ml).toContain('depth="0"');
  });

  it('renders a shown (show=true) phantom base normally (spacing-only phant)', () => {
    const ml = mathToMathML(
      [{ kind: 'phant', show: true, base: [{ kind: 'run', text: 'x', style: 'italic' }] }],
      false,
    );
    expect(ml).not.toContain('<mphantom>');
    expect(ml).toContain('<mi>x</mi>');
  });

  // ── §22.1.2.99 sPre — pre-sub-superscript via mmultiscripts + mprescripts ────
  it('emits mmultiscripts with mprescripts for sPre', () => {
    const ml = mathToMathML(
      [
        {
          kind: 'sPre',
          sub: [{ kind: 'run', text: '1', style: 'italic' }],
          sup: [{ kind: 'run', text: '2', style: 'italic' }],
          base: [{ kind: 'run', text: 'A', style: 'italic' }],
        },
      ],
      false,
    );
    expect(ml).toContain('<mmultiscripts>');
    expect(ml).toContain('<mprescripts/>');
    // base precedes the prescripts marker; prescripts follow it (sub then sup).
    expect(ml.indexOf('<mi>A</mi>')).toBeLessThan(ml.indexOf('<mprescripts/>'));
    expect(ml.indexOf('<mprescripts/>')).toBeLessThan(ml.indexOf('<mn>1</mn>'));
  });

  // ── §22.1.2.13 box — logical grouping, no border (mrow) ─────────────────────
  it('renders box as a plain mrow (no border/enclosure)', () => {
    const ml = mathToMathML(
      [{ kind: 'box', base: [{ kind: 'run', text: '=', style: 'roman' }] }],
      false,
    );
    expect(ml).not.toContain('menclose');
    expect(ml).toContain('<mo>=</mo>');
  });

  // ── §22.1.2.11 borderBox — menclose with notation from hide*/strike* ─────────
  it('renders a default borderBox as menclose notation="box"', () => {
    const ml = mathToMathML(
      [{ kind: 'borderBox', base: [{ kind: 'run', text: 'abc', style: 'italic' }] }],
      false,
    );
    expect(ml).toContain('<menclose notation="box">');
  });

  it('builds borderBox notation from surviving edges + strikes', () => {
    // §22.1.2 example: left + bottom edges only (hideTop + hideRight) plus a
    // top-left→bottom-right diagonal strike.
    const ml = mathToMathML(
      [
        {
          kind: 'borderBox',
          hideTop: true,
          hideRight: true,
          strikeTlbr: true,
          base: [{ kind: 'run', text: 'x', style: 'italic' }],
        },
      ],
      false,
    );
    const m = /notation="([^"]*)"/.exec(ml);
    expect(m, 'menclose notation present').not.toBeNull();
    const tokens = (m![1] ?? '').split(' ');
    expect(tokens).toContain('bottom');
    expect(tokens).toContain('left');
    expect(tokens).not.toContain('top');
    expect(tokens).not.toContain('right');
    expect(tokens).not.toContain('box');
    expect(tokens).toContain('downdiagonalstrike');
  });

  // Private parser wire (`__…`), so the literals are typed as plain nodes.
  const wire = (node: object) => mathToMathML([node as MathNode], true);
  const italic = (text: string, extra: object = {}) => ({ kind: 'run', text, style: 'italic', ...extra });

  it('maps an ASCII hyphen in math to an operator and keeps it in normal text', () => {
    expect(wire(italic('a-b'))).toContain('<mi>a</mi><mo>-</mo><mi>b</mi>');
    expect(wire({ kind: 'run', text: 'real-x = 1', style: 'roman', __nor: true }))
      .toContain('<mtext mathvariant="normal">real-x\u00A0=\u00A01</mtext>');
  });

  it('keeps the spaces of a math run', () => {
    expect(wire(italic('if x'))).toContain('<mi>f</mi><mtext>\u00A0</mtext><mi>x</mi>');
  });

  it('gives binary operators and relations an operator token, and symbols none', () => {
    for (const ch of '∪∩∧∨⇔≡:∴⊕⟹⪯−→') expect(wire(italic(ch)), ch).toContain('</mo>');
    for (const ch of '∀∂∇∞∅∠⊤⋯') expect(wire(italic(ch)), ch).toContain(`<mi>${ch}</mi>`);
    // A vertical arrow or bar in a row must not grow with its neighbours.
    for (const ch of '⇕∣∥') expect(wire(italic(ch)), ch).toContain('<mo stretchy="false">');
  });

  it('spaces a colon like punctuation, as Office does', () => {
    expect(wire(italic('f:X'))).toContain('<mo data-mjx-texclass="PUNCT">:</mo>');
  });

  it('sets a skewed fraction beside its bar', () => {
    expect(wire({ kind: 'fraction', num: [italic('a')], den: [italic('b')], __skewed: true }))
      .toContain('<mfrac bevelled="true">');
  });

  it('uses the authored separator and growth of a delimiter', () => {
    const items = [[italic('a')], [italic('b')]];
    const d = (extra: object) => wire({ kind: 'delimiter', begChar: '(', endChar: ')', items, ...extra });
    expect(d({ __sep: '|' })).toContain('<mo separator="true" stretchy="true">|</mo>');
    expect(d({ __sep: '' })).not.toContain('separator');
    expect(d({ __sep: '|', __fixed: true })).not.toContain('stretchy="true"');
  });

  it('stretches a group arrow along its base', () => {
    expect(wire({ kind: 'groupChr', char: '→', pos: 'top', base: [italic('x+y')] }))
      .toContain('<mo stretchy="true">→</mo></mover>');
  });

  it('separates a function name from its argument like an operator', () => {
    expect(wire({ kind: 'func', name: [italic('f')], arg: [italic('x')] }))
      .toContain('<mrow data-mjx-texclass="OP"><mi>f</mi></mrow><mo>&#x2061;</mo>');
  });

  it('states the size and colour of single runs and controls', () => {
    const ml = wire({
      kind: 'group', __size: 0.75, __color: 'currentColor',
      items: [italic('x', { __size: 1, __color: '#00ff00' }), italic('1', { __color: 'FF0000' })],
    });
    expect(ml).toContain('<mstyle mathsize="0.75em" mathcolor="currentColor">');
    expect(ml).toContain('<mi mathsize="1em" mathcolor="#00ff00">x</mi>');
    expect(ml).toContain('<mn mathcolor="#FF0000">1</mn>');
  });
});
