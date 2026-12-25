import type { MathNode, MathStyle } from '../types/math';
import { ownValue } from '../internal/own-key';

// Convert the shared OMML AST to MathML for MathJax. MathJax owns the typesetting
// (spacing, italic/upright, stretchy glyphs), so this layer only maps structure.

const ESC: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' };
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ESC[c]);

type MathScriptVariant = 'double-struck' | 'fraktur' | 'monospace' | 'roman' | 'sans-serif' | 'script';
/** Size as a ratio to the equation's, colour as hex or `currentColor`; present
 *  only when the runs and control characters of one equation differ. */
type MathLook = Readonly<{ __size?: number; __color?: string }>;
// Issue #1037 keeps the published MathNode declaration byte-for-byte compatible.
// The parser therefore carries ECMA-376 m:scr and the other `__` fields as an internal wire until that API
// parity gate is lifted; they are consumed only at the MathML resource boundary.
type InternalMathRun = Extract<MathNode, { kind: 'run' }>
  & Readonly<{ __script?: MathScriptVariant; __nor?: boolean }> & MathLook;
type InternalFraction = Extract<MathNode, { kind: 'fraction' }>
  & Readonly<{ __skewed?: boolean; __full?: boolean }>;
/** `__break`: a manual line break before the node (`m:brk`); its value is the
 *  1-based operator of the first line to align with, 0 for the line's start. */
type InternalBreak = Readonly<{ __break?: number }>;
type InternalBox = Extract<MathNode, { kind: 'box' }> & Readonly<{ __operator?: boolean }>;
type InternalArray = Extract<MathNode, { kind: 'array' }>
  & Readonly<{ __format?: Readonly<{ columns?: string; gap?: number; line?: number }> }>;
type InternalDelimiter = Extract<MathNode, { kind: 'delimiter' }>
  & Readonly<{ __sep?: string; __fixed?: boolean }>;

function lookAttributes({ __size, __color }: MathLook): string {
  const color = __color && /^[\da-f]{6}/i.test(__color) ? `#${__color}` : __color;
  return (__size === undefined ? '' : ` mathsize="${__size}em"`)
    + (color ? ` mathcolor="${esc(color)}"` : '');
}

function variant(style: MathStyle, script: MathScriptVariant = 'roman'): string | null {
  if (script === 'double-struck' || script === 'monospace') return script;
  if (script === 'fraktur') return style === 'bold' || style === 'boldItalic' ? 'bold-fraktur' : 'fraktur';
  if (script === 'script') return style === 'bold' || style === 'boldItalic' ? 'bold-script' : 'script';
  if (script === 'sans-serif') {
    switch (style) {
      case 'roman':
        return 'sans-serif';
      case 'italic':
        return 'sans-serif-italic';
      case 'bold':
        return 'bold-sans-serif';
      case 'boldItalic':
        return 'sans-serif-bold-italic';
    }
  }
  switch (style) {
    case 'roman':
      return 'normal';
    case 'bold':
      return 'bold';
    case 'boldItalic':
      return 'bold-italic';
    case 'italic':
      return null; // MathML default for <mi> single letters is italic
  }
}

// Brace-like group characters: MathJax sets them against the base. The others
// (arrows) are accents, which keeps their text size instead of script size.
const GROUP_BRACES = new Set([...'⏞⏟⎴⎵︷︸⏜⏝{}[]()¯_‾']);

// Characters that Unicode classes as binary operators, relations or
// punctuation (UTR #25, MathClass B, R and P). MathJax spaces a <mo> by its own
// operator dictionary; a character left out here becomes an <mi> and gets no
// spacing. The operator blocks contain ordinary symbols too (∀ ∂ ∞ ∠ ⊤ ⋯),
// large operators and integrals, which stay out.
const OPERATOR = new RegExp(
  '[-+*/=<>:,;±·×÷'
  + '\\u2190-\\u21FF\\u27F0-\\u27FF\\u2900-\\u297F' // arrows
  + '\\u2208-\\u220D\\u2212-\\u2219\\u221D\\u2223-\\u222A\\u2234-\\u22A3\\u22A5-\\u22BD'
  + '\\u22C4-\\u22ED\\u22F2-\\u22FF\\u2A1D-\\u2AFF]',
);
// Of these, the ones a row would stretch to the height of its tallest part.
const VERTICAL = /[\u2191\u2193\u2195\u21D1\u21D3\u21D5\u2223\u2225]/;
const OPEN = '([{⟨⌈⌊';
const CLOSE = ')]}⟩⌉⌋';

/** Tokenize a run's text into MathML token elements (mi/mn/mo) by character class. */
function runToMathML(node: InternalMathRun): string {
  const { text } = node;
  const mv = variant(node.style, node.__script);
  const look = lookAttributes(node);
  const mvAttr = (mv ? ` mathvariant="${mv}"` : '') + look;
  // MathML collapses spaces; Word keeps every space in m:t whatever xml:space
  // says ([MS-OI29500] §22.1.2.116).
  if (node.__nor) return `<mtext${mvAttr}>${esc(text.replaceAll(' ', '\u00A0'))}</mtext>`;
  let out = '';
  let numBuf = '';
  const flushNum = () => {
    if (numBuf) {
      out += `<mn${mvAttr}>${esc(numBuf)}</mn>`;
      numBuf = '';
    }
  };
  for (const ch of text) {
    if (ch === ' ') {
      flushNum();
      out += `<mtext${look}>\u00A0</mtext>`;
      continue;
    }
    if (ch >= '0' && ch <= '9') {
      numBuf += ch;
      continue;
    }
    flushNum();
    if (OPERATOR.test(ch)) {
      // Office sets a colon as punctuation: a space after it, none before it.
      const attrs = ch === ':' ? ' data-mjx-texclass="PUNCT"' : VERTICAL.test(ch) ? ' stretchy="false"' : '';
      out += `<mo${attrs}${look}>${esc(ch)}</mo>`;
    } else if (OPEN.includes(ch) || CLOSE.includes(ch)) {
      out += `<mo fence="true" stretchy="false"${look}>${esc(ch)}</mo>`;
    } else {
      out += `<mi${mvAttr}>${esc(ch)}</mi>`;
    }
  }
  flushNum();
  return out;
}

function seq(nodes: MathNode[]): string {
  return nodes.map(nodeToMathML).join('');
}

/** Wrap a node list in an mrow so it forms one argument. */
function row(nodes: MathNode[]): string {
  return `<mrow>${seq(nodes)}</mrow>`;
}

function nodeToMathML(node: MathNode): string {
  switch (node.kind) {
    case 'run':
      return runToMathML(node);
    case 'group': {
      const look = lookAttributes(node as MathLook);
      return look ? `<mstyle${look}>${seq(node.items)}</mstyle>` : row(node.items);
    }
    case 'fraction': {
      const { __skewed, __full } = node as InternalFraction;
      // Word keeps the glyphs of a nested display fraction at text size but
      // stacks them as tightly as in a line of text (docx-024 in its PDF).
      const part = (nodes: MathNode[]): string =>
        __full ? `<mstyle scriptlevel="0">${seq(nodes)}</mstyle>` : row(nodes);
      return `<mfrac${node.bar === false ? ' linethickness="0"' : ''}${__skewed ? ' bevelled="true"' : ''}>${part(node.num)}${part(node.den)}</mfrac>`;
    }
    case 'sup':
      return `<msup>${row(node.base)}${row(node.sup ?? [])}</msup>`;
    case 'sub':
      return `<msub>${row(node.base)}${row(node.sub ?? [])}</msub>`;
    case 'subSup':
      return `<msubsup>${row(node.base)}${row(node.sub ?? [])}${row(node.sup ?? [])}</msubsup>`;
    case 'nary':
      return naryToMathML(node);
    case 'delimiter':
      return delimiterToMathML(node);
    case 'radical':
      return node.index && node.index.length
        ? `<mroot>${row(node.radicand)}${row(node.index)}</mroot>`
        : `<msqrt>${seq(node.radicand)}</msqrt>`;
    case 'limit':
      return limitToMathML(node);
    case 'array':
      return arrayToMathML(node);
    case 'groupChr': {
      const b = row(node.base);
      const tag = node.pos === 'top' ? 'mover' : 'munder';
      const accent = node.pos === 'top' ? ' accent="true"' : ' accentunder="true"';
      return `<${tag}${GROUP_BRACES.has(node.char) ? '' : accent}>${b}<mo stretchy="true">${esc(node.char)}</mo></${tag}>`;
    }
    case 'bar': {
      // Tight stretchy overline/underline (like \overline). NOTE: accent="true" adds a
      // gap above the base in MathJax, so we omit it — the stretchy bar hugs the base.
      const b = row(node.base);
      const barOp = '<mo stretchy="true">&#x2015;</mo>';
      return node.pos === 'bot' ? `<munder>${b}${barOp}</munder>` : `<mover>${b}${barOp}</mover>`;
    }
    case 'accent':
      return accentToMathML(node);
    case 'func':
      // The name is an operator, so a thin space separates it from the argument.
      return `<mrow><mrow data-mjx-texclass="OP">${seq(node.name)}</mrow><mo>&#x2061;</mo>${row(node.arg)}</mrow>`;
    case 'phant':
      return phantToMathML(node);
    case 'sPre':
      // §22.1.2.99 pre-sub-superscript: base, then <mprescripts/>, then the
      // prescript pair (sub before sup). No postscripts.
      return `<mmultiscripts>${row(node.base)}<mprescripts/>${row(node.sub)}${row(node.sup)}</mmultiscripts>`;
    case 'box':
      // §22.1.2.13 box: a logical grouping with NO border — a transparent mrow.
      // An operator emulator is a binary operator ([MS-OI29500] §22.1.2.80).
      return (node as InternalBox).__operator
        ? `<mrow data-mjx-texclass="BIN">${seq(node.base)}</mrow>` : row(node.base);
    case 'borderBox':
      return borderBoxToMathML(node);
  }
}

/** §22.1.2.81 phant → MathML. `show=false` hides the base (`<mphantom>`, which
 *  renders invisibly but reserves space). A shown phant that zeroes a dimension
 *  suppresses that extent with `<mpadded>` (width/height/depth = 0). A plain
 *  shown phant with no zero* flags is just its base. */
function phantToMathML(node: Extract<MathNode, { kind: 'phant' }>): string {
  const inner = node.show ? seq(node.base) : `<mphantom>${seq(node.base)}</mphantom>`;
  // Map zeroWid/zeroAsc/zeroDesc to <mpadded> extent overrides. In MathML,
  // width = advance, height = ascent (above baseline), depth = descent (below).
  const attrs: string[] = [];
  if (node.zeroWid) attrs.push('width="0"');
  if (node.zeroAsc) attrs.push('height="0"');
  if (node.zeroDesc) attrs.push('depth="0"');
  return attrs.length ? `<mpadded ${attrs.join(' ')}>${inner}</mpadded>` : `<mrow>${inner}</mrow>`;
}

/** §22.1.2.11 borderBox → `<menclose>`. The hide* flags REMOVE edges from the
 *  default full box, so we build the notation from the edges that remain (plus
 *  any strikes). With no edges and no strikes, emit a plain mrow (no enclosure). */
function borderBoxToMathML(node: Extract<MathNode, { kind: 'borderBox' }>): string {
  const notation: string[] = [];
  // Full box unless every edge is hidden — otherwise list the surviving edges.
  const top = !node.hideTop;
  const bot = !node.hideBot;
  const left = !node.hideLeft;
  const right = !node.hideRight;
  if (top && bot && left && right) {
    notation.push('box');
  } else {
    if (top) notation.push('top');
    if (bot) notation.push('bottom');
    if (left) notation.push('left');
    if (right) notation.push('right');
  }
  if (node.strikeH) notation.push('horizontalstrike');
  if (node.strikeV) notation.push('verticalstrike');
  // strikeBLTR = bottom-left→top-right = updiagonalstrike;
  // strikeTLBR = top-left→bottom-right = downdiagonalstrike.
  if (node.strikeBltr) notation.push('updiagonalstrike');
  if (node.strikeTlbr) notation.push('downdiagonalstrike');
  const inner = seq(node.base);
  return notation.length
    ? `<menclose notation="${notation.join(' ')}">${inner}</menclose>`
    : `<mrow>${inner}</mrow>`;
}

// Map an OMML accent character to a MathJax-friendly accent. Combining marks (zero
// advance) float when used as <mo> content, so we translate to spacing equivalents.
const ACCENT_MAP: Record<string, string> = {
  '̀': '`', // grave
  '́': '´', // acute
  '̂': '^', // circumflex / hat
  '̃': '~', // tilde
  '̆': '˘', // breve
  '̇': '˙', // dot above
  '̈': '¨', // diaeresis
  '̌': 'ˇ', // caron
  '⃗': '→', // vector arrow
  '⃖': '←', // left arrow
};
// Overline / macron family → rendered as a tight stretchy bar (\overline), no accent gap.
const OVERLINE_CHARS = new Set(['̅', '̄', '¯', '‾', '̲', '̳']);

function accentToMathML(node: Extract<MathNode, { kind: 'accent' }>): string {
  const b = row(node.base);
  if (OVERLINE_CHARS.has(node.char)) {
    return `<mover>${b}<mo stretchy="true">&#x2015;</mo></mover>`;
  }
  const ch = ownValue(ACCENT_MAP, node.char) ?? node.char;
  const stretchy = ch === '→' || ch === '←' ? 'true' : 'false';
  return `<mover accent="true">${b}<mo stretchy="${stretchy}">${esc(ch)}</mo></mover>`;
}

function limitToMathML(node: Extract<MathNode, { kind: 'limit' }>): string {
  const base = row(node.base);
  const lower = node.lower && node.lower.length ? row(node.lower) : null;
  const upper = node.upper && node.upper.length ? row(node.upper) : null;
  if (lower && upper) return `<munderover>${base}${lower}${upper}</munderover>`;
  if (lower) return `<munder>${base}${lower}</munder>`;
  if (upper) return `<mover>${base}${upper}</mover>`;
  return base;
}

function arrayToMathML(node: InternalArray): string {
  const { columns, gap = 0.3, line } = node.__format ?? {};
  const cols = Math.max(1, ...node.rows.map((r) => r.length));
  const eq = node.align === 'eq';
  // An equation array aligns its rows at every odd `&`: cells alternate
  // right/left without a gap, and the empty <mi> opening a left cell gives a
  // relation there its usual space.
  const colalign = eq
    ? Array.from({ length: cols }, (_, i) => (i % 2 === 0 ? 'right' : 'left')).join(' ')
    : columns ?? node.align;
  const rows = node.rows
    .map((cells) => `<mtr>${cells.map((c, i) => `<mtd>${eq && i % 2 ? '<mi></mi>' : ''}${seq(c)}</mtd>`).join('')}</mtr>`)
    .join('');
  // m:baseJc: the row whose baseline continues the equation's (-1 the last).
  const align = line ? ` align="baseline ${line}"` : '';
  return `<mtable columnalign="${colalign}"${align} rowspacing="0.2em" columnspacing="${eq ? 0 : gap}em">${rows}</mtable>`;
}

// Integrals place limits beside the operator; sums/products/etc. place them above/below.
const INTEGRAL_OPS = new Set([...'∫∬∭∮∯∰∱∲∳⨌⨍⨎⨏⨐⨑⨒⨓⨔⨕⨖⨗']);

function naryToMathML(node: Extract<MathNode, { kind: 'nary' }>): string {
  const side =
    node.limLoc === 'subSup'
      ? true
      : node.limLoc === 'undOvr'
        ? false
        : INTEGRAL_OPS.has(node.op);
  const op = `<mo largeop="true">${esc(node.op)}</mo>`;
  const sub = node.sub ?? [];
  const sup = node.sup ?? [];
  let operator: string;
  if (side) {
    // limits to the right of the operator (integral style)
    if (sub.length && sup.length) operator = `<msubsup>${op}${row(sub)}${row(sup)}</msubsup>`;
    else if (sub.length) operator = `<msub>${op}${row(sub)}</msub>`;
    else if (sup.length) operator = `<msup>${op}${row(sup)}</msup>`;
    else operator = op;
  } else {
    // limits above/below (sum/product style)
    if (sub.length && sup.length) operator = `<munderover>${op}${row(sub)}${row(sup)}</munderover>`;
    else if (sub.length) operator = `<munder>${op}${row(sub)}</munder>`;
    else if (sup.length) operator = `<mover>${op}${row(sup)}</mover>`;
    else operator = op;
  }
  return `<mrow>${operator}${seq(node.body)}</mrow>`;
}

function delimiterToMathML(node: InternalDelimiter): string {
  // An EMPTY begChr/endChr ("") means "no delimiter on that side" (e.g. cases use
  // '{' on the left and nothing on the right). The parser already defaults an
  // *absent* dPr to '(' / ')', so an empty string here is intentional → emit an
  // invisible stretchy fence rather than falling back to a paren.
  const stretchy = !node.__fixed;
  const fence = (ch: string) => `<mo fence="true" stretchy="${stretchy}">${esc(ch)}</mo>`;
  const separator = node.__sep ?? ',';
  const inner = node.items.map((g) => row(g))
    .join(separator && `<mo separator="true" stretchy="${stretchy}">${esc(separator)}</mo>`);
  return `<mrow>${fence(node.begChar)}${inner}${fence(node.endChar)}</mrow>`;
}

/** The line break before a node. Word ignores one that does not stand before an
 *  operator ([MS-OI29500] §22.1.2.15). */
function breakBefore(node: MathNode): number | undefined {
  const operator = node.kind === 'run' ? OPERATOR.test(node.text[0] ?? '')
    : node.kind === 'box' && (node as InternalBox).__operator;
  return operator ? (node as InternalBreak).__break : undefined;
}

/** The part of a line before its nth operator, or nothing without one. */
function beforeOperator(line: MathNode[], n: number): MathNode[] {
  let count = 0;
  for (const [index, node] of line.entries()) {
    if (node.kind === 'box' && (node as InternalBox).__operator && ++count === n) return line.slice(0, index);
    if (node.kind !== 'run') continue;
    for (let i = 0; i < node.text.length; i++) {
      if (OPERATOR.test(node.text[i]) && ++count === n) {
        return [...line.slice(0, index), { ...node, text: node.text.slice(0, i) }];
      }
    }
  }
  return [];
}

/** A display equation with its manual line breaks, one table row per line. */
function linesToMathML(nodes: MathNode[]): string {
  const [only] = nodes;
  if (nodes.length === 1 && only.kind === 'group') {
    return `<mstyle${lookAttributes(only as MathLook)}>${linesToMathML(only.items)}</mstyle>`;
  }
  const starts = nodes.flatMap((node, i) => (i > 0 && breakBefore(node) !== undefined ? [i] : []));
  if (starts.length === 0) return seq(nodes);
  const first = nodes.slice(0, starts[0]);
  const lines = starts.map((start, i) => {
    const indent = beforeOperator(first, breakBefore(nodes[start])!);
    return (indent.length ? `<mphantom>${seq(indent)}</mphantom>` : '') + seq(nodes.slice(start, starts[i + 1]));
  });
  return `<mtable columnalign="left" displaystyle="true" rowspacing="0.2em">${[seq(first), ...lines]
    .map((line) => `<mtr><mtd>${line}</mtd></mtr>`).join('')}</mtable>`;
}

/** Full MathML document string for a formula. `display` selects block vs inline. */
export function mathToMathML(nodes: MathNode[], display: boolean): string {
  const mode = display ? 'block' : 'inline';
  return `<math xmlns="http://www.w3.org/1998/Math/MathML" display="${mode}">${display ? linesToMathML(nodes) : seq(nodes)}</math>`;
}
