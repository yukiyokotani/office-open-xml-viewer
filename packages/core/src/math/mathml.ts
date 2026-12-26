import type { MathNode, MathStyle } from '../types/math';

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
/** `__break`: a manual line break before the run (`m:brk`); its value is the
 *  1-based operator of the first line to align with, 0 for the line's start.
 *  `__indent`: the indent of that line in em, instead. `__spacing`: the space
 *  after every character in em of the run (`a:rPr@spc`). */
type InternalMathRun = Extract<MathNode, { kind: 'run' }>
  & Readonly<{ __script?: MathScriptVariant; __nor?: boolean; __break?: number; __indent?: number; __spacing?: number }> & MathLook;
type InternalFraction = Extract<MathNode, { kind: 'fraction' }>
  & Readonly<{ __skewed?: boolean; __level?: number }>;
type InternalBox = Extract<MathNode, { kind: 'box' }> & Readonly<{ __operator?: boolean }>;
type InternalArray = Extract<MathNode, { kind: 'array' }>
  & Readonly<{ __format?: Readonly<{ columns?: string; gap?: number; line?: number; display?: boolean }> }>;
type InternalDelimiter = Extract<MathNode, { kind: 'delimiter' }>
  & Readonly<{ __sep?: string; __fixed?: boolean }>;

/** The run that stands for a line break (`w:br`). */
const LINE_BREAK = '\u2028';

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

const isDigit = (ch?: string): boolean => ch !== undefined && ch >= '0' && ch <= '9';

/** Tokenize a run's text into MathML token elements (mi/mn/mo) by character
 *  class. `before` and `after` are its neighbours in the same argument. */
function runToMathML(node: InternalMathRun, before?: MathNode, after?: MathNode): string {
  const { text } = node;
  const mv = variant(node.style, node.__script);
  const look = lookAttributes(node);
  const mvAttr = (mv ? ` mathvariant="${mv}"` : '') + look;
  if (text === LINE_BREAK) return '';
  // MathML collapses spaces; Word keeps every space in m:t whatever xml:space
  // says ([MS-OI29500] §22.1.2.116).
  if (node.__nor) return `<mtext${mv ? '' : ' mathvariant="italic"'}${mvAttr}>${esc(text.replaceAll(' ', '\u00A0'))}</mtext>`;
  const space = node.__spacing ? `<mspace width="${node.__spacing}em"${look}/>` : '';
  let out = '';
  let numBuf = '';
  const flushNum = () => {
    if (numBuf) {
      out += `<mn${mvAttr}>${esc(numBuf)}</mn>${space}`;
      numBuf = '';
    }
  };
  const chars = [...text];
  const textOf = (run?: MathNode): string => run?.kind === 'run' && !(run as InternalMathRun).__nor ? run.text : '';
  for (const [i, ch] of chars.entries()) {
    if (ch === ' ') {
      flushNum();
      out += `<mtext${look}>\u00A0</mtext>${space}`;
      continue;
    }
    // Office takes a comma between two digits for part of the number, and sets
    // no space after it: `[0,1]`, but `x, y`. The digits may stand in the
    // neighbouring runs.
    if (isDigit(ch) || (ch === ',' && isDigit(chars[i - 1] ?? textOf(before).at(-1)) && isDigit(chars[i + 1] ?? textOf(after)[0]))) {
      numBuf += ch;
      if (space) flushNum();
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
    out += space;
  }
  flushNum();
  return out;
}

// TeX's class of a fraction: a thin space separates it from a neighbour that is
// no operator. Office gives it to every type of fraction, to n-ary objects,
// functions, group characters and tall delimiters; radicals, bars, accents,
// border boxes, arrays and delimiters around a line of characters get no space
// (Windows PDFs of Word, PowerPoint and Excel).
const INNER = ' data-mjx-texclass="INNER"';

/** Whether delimiters around these nodes grow. */
const isTall = (nodes: MathNode[]): boolean => nodes.some((node) => {
  switch (node.kind) {
    case 'fraction': case 'array': case 'nary': case 'limit': case 'groupChr': return true;
    case 'group': return isTall(node.items);
    case 'delimiter': return node.items.some(isTall);
    case 'radical': return isTall(node.radicand);
    case 'func': return isTall([...node.name, ...node.arg]);
    case 'run': return false;
    case 'sPre': case 'sup': case 'sub': case 'subSup':
      return isTall([...node.base, ...(node.sub ?? []), ...(node.sup ?? [])]);
    case 'bar': case 'accent':
    case 'phant': case 'box': case 'borderBox': return isTall(node.base);
  }
});

function seq(nodes: MathNode[]): string {
  return nodes.map((node, i) =>
    node.kind === 'run' ? runToMathML(node, nodes[i - 1], nodes[i + 1]) : nodeToMathML(node)).join('');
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
      // A linear fraction, as the parser writes it.
      const [num, slash, den] = node.items;
      const linear = node.items.length === 3 && num.kind === 'group' && den.kind === 'group'
        && slash.kind === 'group' && slash.items[0]?.kind === 'run' && slash.items[0].text === '/';
      const inner = linear ? `<mrow${INNER}>${seq(node.items)}</mrow>` : '';
      return look ? `<mstyle${look}>${inner || seq(node.items)}</mstyle>` : inner || row(node.items);
    }
    case 'fraction': {
      const { __skewed, __level } = node as InternalFraction;
      // Word keeps the glyphs of a nested display fraction at text size but
      // stacks them as tightly as in a line of text (docx-024 in its PDF).
      const part = (nodes: MathNode[]): string =>
        __level === undefined ? row(nodes) : `<mstyle scriptlevel="${__level}">${seq(nodes)}</mstyle>`;
      return `<mfrac${INNER}${node.bar === false ? ' linethickness="0"' : ''}${__skewed ? ' bevelled="true"' : ''}>${part(node.num)}${part(node.den)}</mfrac>`;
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
      return `<mrow${INNER}><${tag}${GROUP_BRACES.has(node.char) ? '' : accent}>${b}<mo stretchy="true">${esc(node.char)}</mo></${tag}></mrow>`;
    }
    case 'bar': {
      // \overline and \underline: MathJax gives an accent bar the gap of a rule,
      // and one that is no accent the gap of a limit.
      const b = row(node.base);
      const barOp = '<mo stretchy="true">&#x2015;</mo>';
      return node.pos === 'bot' ? `<munder accentunder="true">${b}${barOp}</munder>` : `<mover accent="true">${b}${barOp}</mover>`;
    }
    case 'accent':
      return accentToMathML(node);
    case 'func':
      // The name is an operator, so a thin space separates it from the argument.
      return `<mrow${INNER}><mrow data-mjx-texclass="OP">${seq(node.name)}</mrow><mo>&#x2061;</mo>${row(node.arg)}</mrow>`;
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

// Overline / macron family → a stretchy bar (\overline).
const OVERLINE_CHARS = new Set(['̅', '̄', '¯', '‾', '̲', '̳']);

function accentToMathML(node: Extract<MathNode, { kind: 'accent' }>): string {
  // The combining character itself selects the font's accent glyph; its wider
  // variants cover a long base as in Office, and a dot stays a dot.
  // An overline is the font's own, lower than the rule of m:bar (PowerPoint's PDF:
  // .585 em above the baseline over an x, here .581 em).
  const ch = OVERLINE_CHARS.has(node.char) ? '‾' : node.char;
  return `<mover accent="true">${row(node.base)}<mo stretchy="true">${esc(ch)}</mo></mover>`;
}

function limitToMathML(node: Extract<MathNode, { kind: 'limit' }>): string {
  // MathJax takes 1.5 rules off the limit distance when the base is a stretched
  // brace, bar or accent and nothing else. Office keeps the distance of the font
  // (the label of a brace is .61em below it in Word, .6055em in Cambria Math), so
  // an empty space stands beside such a base.
  let inner = node.base;
  while (inner.length === 1 && inner[0].kind === 'group') inner = inner[0].items;
  const mark = inner.length === 1
    && (inner[0].kind === 'groupChr' || inner[0].kind === 'bar' || inner[0].kind === 'accent');
  const base = mark ? `<mrow><mspace/>${seq(node.base)}</mrow>` : row(node.base);
  const lower = node.lower && node.lower.length ? row(node.lower) : null;
  const upper = node.upper && node.upper.length ? row(node.upper) : null;
  const [open, close] = mark ? [`<mrow${INNER}>`, '</mrow>'] : ['', ''];
  if (lower && upper) return `${open}<munderover>${base}${lower}${upper}</munderover>${close}`;
  if (lower) return `${open}<munder>${base}${lower}</munder>${close}`;
  if (upper) return `${open}<mover>${base}${upper}</mover>${close}`;
  return base;
}

function arrayToMathML(node: InternalArray): string {
  const { columns, gap = 0.3, line, display } = node.__format ?? {};
  const cols = Math.max(1, ...node.rows.map((r) => r.length));
  const eq = node.align === 'eq';
  // An equation array aligns its rows at every odd `&`: cells alternate
  // right/left without a gap, and the empty <mi> opening a left cell gives a
  // relation there its usual space. Without an `&` the rows are centered (Windows
  // PDFs of Word, PowerPoint and Excel).
  const colalign = eq
    ? cols === 1 ? 'center' : Array.from({ length: cols }, (_, i) => (i % 2 === 0 ? 'right' : 'left')).join(' ')
    : columns ?? node.align;
  // Office sets the baselines of small rows one line apart and keeps a gap
  // between tall ones; above the first row and below the last it adds nothing.
  // MathJax would give every row at least a line (`smallmatrix` turns that
  // off), so a strut in the first cell states it for the inner sides only. The
  // gap is StackDisplayStyleGapMin of STIX Two Math; .7em + .2em + gap makes
  // the 1.2em line of MathJax. Evidence: Word PDFs with arrays of digits,
  // letters and relations, 14.0pt apart at 12pt, and with 9pt control
  // characters 11.0 to 13.6pt apart, 2.9pt between the ink of two rows.
  const last = node.rows.length - 1;
  const strut = (r: number): string => (last > 0
    ? `<mspace${r > 0 ? ' height="0.7em"' : ''}${r < last ? ' depth="0.2em"' : ''}/>` : '');
  const rows = node.rows
    .map((cells, r) => `<mtr>${cells.map((c, i) =>
      `<mtd>${eq && i % 2 ? '<mi></mi>' : ''}${seq(c)}${i === 0 ? strut(r) : ''}</mtd>`).join('')}</mtr>`)
    .join('');
  // m:baseJc: the row whose baseline continues the equation's (-1 the last).
  const align = (line ? ` align="baseline ${line}"` : '') + (display ? ' displaystyle="true"' : '');
  return `<mtable columnalign="${colalign}"${align} rowspacing="0.3em" columnspacing="${eq ? 0 : gap}em" data-mjx-smallmatrix="true">${rows}</mtable>`;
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
  return `<mrow${INNER}>${operator}${seq(node.body)}</mrow>`;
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
  // MathJax makes a row between two fences INNER unless something precedes them.
  const plain = node.items.some(isTall) && stretchy ? '' : '<mspace/>';
  return `<mrow>${plain}${fence(node.begChar)}${inner}${fence(node.endChar)}</mrow>`;
}

/** The line break before a node. A line break run always is one; Office ignores
 *  an m:brk that does not stand before an operator ([MS-OI29500] §22.1.2.15). */
function breakBefore(node: MathNode): number | undefined {
  if (node.kind === 'run' && node.text === LINE_BREAK) return 0;
  const operator = node.kind === 'run' ? OPERATOR.test(node.text[0] ?? '')
    : node.kind === 'box' && (node as InternalBox).__operator;
  return operator ? (node as InternalMathRun).__break : undefined;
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
    const { __indent } = nodes[start] as InternalMathRun;
    return (__indent ? `<mspace width="${__indent}em"/>` : indent.length ? `<mphantom>${seq(indent)}</mphantom>` : '')
      // Without a left operand the engine sets no space after a binary operator;
      // Word and PowerPoint keep it (Windows PDFs of both).
      + seq(nodes.slice(start, starts[i + 1])).replace(/^<mo(?=[^>]*>[-+\u2212\u00B1\u2213\u00D7\u22C5\u2217\u00F7])/, '<mo rspace="0.222em"');
  });
  return `<mtable columnalign="left" displaystyle="true" rowspacing="0.2em">${[seq(first), ...lines]
    .map((line) => `<mtr><mtd>${line}</mtd></mtr>`).join('')}</mtable>`;
}

/** Full MathML document string for a formula. `display` selects block vs inline. */
export function mathToMathML(nodes: MathNode[], display: boolean): string {
  const mode = display ? 'block' : 'inline';
  return `<math xmlns="http://www.w3.org/1998/Math/MathML" display="${mode}">${display ? linesToMathML(nodes) : seq(nodes)}</math>`;
}
