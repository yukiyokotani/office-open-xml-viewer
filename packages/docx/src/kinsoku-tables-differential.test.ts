import { describe, it, expect, vi } from 'vitest';
import { establishedParagraphContext } from './layout-context.js';
import { WORD_KINSOKU_TABLES, resolveWordKinsokuRules, type WordKinsokuLanguage } from '@silurus/ooxml-core';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, DocSettings, SectionProps } from './types';

// WORD_KINSOKU_TABLES never runs a line past the band by more than one
// mark, nor cuts a Latin word, where the established table (the JIS X 4051
// set that decided every break before the Word tables, with no rule across
// spaces) keeps the same text inside it: a decision of the tables either
// fits, or the paragraph is laid out with the established rules. Seeded
// paragraphs mix Latin words, spaces, tabs, glue characters, authored
// noBreakHyphens, ruby cells, CJK text and the members of all four tables,
// in random run splits, at several band widths, with kinsoku on and off,
// list labels, indents and document grids.

let established = false;
vi.mock('@silurus/ooxml-core', async (importOriginal) => {
  const core = await importOriginal<typeof import('@silurus/ooxml-core')>();
  // Shared per toggle, as the Word defaults are: a document without a custom
  // table keeps reading as one.
  const on = core.resolveKinsokuRules();
  const off = core.resolveKinsokuRules({ kinsoku: false });
  return {
    ...core,
    resolveWordKinsokuRules: (settings: Parameters<typeof core.resolveWordKinsokuRules>[0]) => established
      ? (settings.kinsoku === false ? off : on) : core.resolveWordKinsokuRules(settings),
  };
});

// WORD_KINSOKU_TABLES library policy: a paragraph the tables would overflow
// or cut a Latin word in is laid out with the established rules
// (paragraph-measure.ts, layout-context.ts establishedParagraphContext).
// Counted here to check that the guard stays quiet on ordinary text.
vi.mock('./layout-context.js', { spy: true });
const fallbackCount = () => vi.mocked(establishedParagraphContext).mock.calls.length;

/** Stub glyph advance: every character 0.5 em (10 pt at 20 pt). With
 * kerning, a U+0020 next to a Latin letter or ’ pairs at -0.05 em (the
 * pairs WORD_KERNED_SPACE_PAIRS acquires). */
function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText: (s: string) => {
      const p = px();
      const characters = [...s];
      let pairs = 0;
      if (ctx.fontKerning === 'normal') {
        for (let at = 1; at < characters.length; at += 1) {
          if (/^(?:[a-z’] | [a-z])$/u.test(characters[at - 1]! + characters[at]!)) pairs += 1;
        }
      }
      return {
        width: characters.length * p * 0.5 - pairs * p * 0.05,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

/** mulberry32: a small deterministic generator. */
function random(seed: number): () => number {
  let state = seed;
  return () => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const MARKS = [...new Set(Object.values(WORD_KINSOKU_TABLES).flatMap((table) => [...table.start, ...table.end])
  .concat([...'ーゃ#/'])) ];
const WORDS = ['ab', 'xxxx', 'aaaaaa', 'word', 'x'.repeat(15)];
const IDEOGRAPHS = [...'漢字かなカナ中文한글'];
const LANGUAGES = ['ja-JP', 'zh-CN', 'zh-TW', 'ko-KR', undefined];
const BANDS = [120, 160, 200, 230];
const GRIDS = ['lines', 'linesAndChars', 'snapToChars'] as const;
/** An authored `<w:noBreakHyphen/>` in the generated text: laid out as `-`
 * with its protected range (noBreakRanges). */
const NO_BREAK_HYPHEN = '\u2011';
/** WORD_GLUE_CHARACTER_NO_BREAK glue (NBSP, WORD JOINER) and noBreakHyphen. */
const GLUE = ['\u00a0', '\u2060', NO_BREAK_HYPHEN];

interface Case {
  readonly runs: readonly string[];
  /** Source offsets of the runs that carry a ruby annotation (§17.3.3.25). */
  readonly rubyAt: ReadonlySet<number>;
  /** The ruby annotation's text ('ア' by default). */
  readonly rubyText?: string;
  /** The ruby annotation's size in points (6 by default). */
  readonly rubyPt?: number;
  /** Font sizes (half-points) of runs by the source offset of their start;
   * 20 elsewhere. */
  readonly sizeAt?: ReadonlyMap<number, number>;
  /** §17.3.2.19 kern on every run: U+0020 pairs with the Latin letters and
   * ’ beside it (makeCtx). */
  readonly kerning?: boolean;
  readonly settings: DocSettings;
  readonly kinsokuOff: boolean;
  readonly runLanguage: boolean;
  readonly justified: boolean;
  /** §17.3.1.21 overflowPunct: a closing mark may hang past the band. */
  readonly overflowPunct: boolean;
  readonly band: number;
  /** §17.6.5 docGrid of the section. */
  readonly grid?: Readonly<{ type: 'lines' | 'linesAndChars' | 'snapToChars'; charSpace: number }>;
  /** A §17.9 list label before the text. */
  readonly label: boolean;
  readonly indentLeft: number;
  readonly indentFirst: number;
}

function generate(next: () => number): Case {
  const pick = <T,>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
  const band = pick(BANDS);
  let text = '';
  // A quarter of the cases end a near-full line of one script with a glued
  // group led by a mark: the boundaries before and inside the group are
  // the protected and forbidden ones a retraction must look past.
  const shape = next();
  if (shape < 0.25) {
    const ideograph = pick(IDEOGRAPHS);
    text = (next() < 0.5 ? ideograph : 'x').repeat(band / 10 - Math.floor(next() * 5))
      + (next() < 0.3 ? '\t' : pick(GLUE)) + (next() < 0.5 ? ideograph : pick(MARKS)) + pick(MARKS) + (next() < 0.5 ? pick(MARKS) : '');
  } else if (shape < 0.4) {
    // A short word, spaces up to the band's end, then marks glued on: a cut
    // inside the marks must not leave a forced head after the spaces.
    text = pick(WORDS).slice(0, 2) + ' '.repeat(band / 10 - 4 + Math.floor(next() * 6))
      + pick(MARKS) + pick(MARKS) + pick(GLUE) + pick(IDEOGRAPHS);
  } else if (shape < 0.55) {
    // Latin words and spaces, then marks at the band's end: a retraction
    // for the marks keeps the words whole.
    for (let width = 0; width < band / 10 - 4 - Math.floor(next() * 4);) {
      const word = pick(['ab', 'abc', 'hello', 'word']);
      text += `${word} `;
      width += word.length + 1;
    }
    text += pick(MARKS) + pick(MARKS) + (next() < 0.5 ? pick(MARKS) : '');
  }
  for (let count = text ? Math.floor(next() * 4) : 8 + Math.floor(next() * 14); count > 0; count -= 1) {
    const kind = next();
    if (kind < 0.22) text += pick(WORDS);
    else if (kind < 0.4) text += ' ';
    else if (kind < 0.44) text += '\t';
    // A protected seam right after a tab is left out: no retraction crosses
    // a tab, so such a unit runs past the band with the established table
    // too, wherever the line breaks before it.
    else if (kind < 0.5) text += text.endsWith('\t') ? pick(WORDS) : pick(GLUE);
    else if (kind < 0.66) text += pick(IDEOGRAPHS).repeat(1 + Math.floor(next() * (next() < 0.2 ? 20 : 6)));
    else text += pick(MARKS);
  }
  const runs: string[] = [];
  const rubyAt = new Set<number>();
  for (let rest = text; rest.length > 0;) {
    const cut = next() < 0.4 ? rest.length : next() < 0.3 ? 1 : 1 + Math.floor(next() * rest.length);
    const run = rest.slice(0, cut);
    // Short runs of visible text become ruby cells now and then.
    if (run.length <= 2 && !/[\s\u2060\u2011]/u.test(run) && next() < 0.3) rubyAt.add(text.length - rest.length);
    runs.push(run);
    rest = rest.slice(cut);
  }
  const language = pick(LANGUAGES);
  return {
    runs,
    rubyAt,
    settings: { ...(language ? { eastAsiaLanguage: language } : {}), ...(next() < 0.3 ? { compatibilityMode: 14 } : {}) },
    kinsokuOff: next() < 0.3,
    runLanguage: next() < 0.5,
    justified: next() < 0.2,
    overflowPunct: next() < 0.3,
    band,
    ...(next() < 0.3 ? { grid: { type: pick(GRIDS), charSpace: pick([0, -4096, 8192]) } } : {}),
    label: next() < 0.2,
    indentLeft: next() < 0.3 ? 15 : 0,
    indentFirst: pick([0, 0, 0, 20, -10]),
  };
}

function noBreakRanges(text: string): { noBreakRanges?: { start: number; end: number }[] } {
  const ranges: { start: number; end: number }[] = [];
  for (let at = text.indexOf(NO_BREAK_HYPHEN); at >= 0; at = text.indexOf(NO_BREAK_HYPHEN, at + 1)) {
    ranges.push({ start: at, end: at + 1 });
  }
  return ranges.length > 0 ? { noBreakRanges: ranges } : {};
}

/** How far each line's ink runs past the band (trailing U+0020 hang). */
function overflows(testCase: Case, runs: readonly string[] = testCase.runs, start = 0): { text: string; over: number }[] {
  const starts = runs.map((_, index) => start + runs.slice(0, index).join('').length);
  const paragraph = {
    type: 'paragraph', alignment: testCase.justified ? 'both' : 'left',
    indentLeft: testCase.indentLeft + (testCase.indentFirst < 0 ? 10 : 0), indentRight: 0,
    indentFirst: testCase.indentFirst, spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
    numbering: testCase.label ? {
      numId: 3, level: 0, format: 'decimal', text: '12.', indentLeft: testCase.indentLeft + 20, tab: 20, suff: 'tab',
      jc: 'left', fontFamily: 'NotInMetrics', fontFamilyEastAsia: 'NotInMetrics',
    } : null,
    tabStops: [], defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', overflowPunct: testCase.overflowPunct,
    ...(testCase.kinsokuOff ? { kinsoku: false } : {}),
    runs: runs.map((authored, index) => ({
      type: 'text', text: authored.replaceAll(NO_BREAK_HYPHEN, '-'),
      ...noBreakRanges(authored),
      ...(testCase.rubyAt.has(starts[index]!) ? { ruby: { text: testCase.rubyText ?? 'ア', fontSizePt: testCase.rubyPt ?? 6 } } : {}),
      bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
      fontSize: testCase.sizeAt?.get(starts[index]!) ?? 20, ...(testCase.kerning ? { kerning: 2 } : {}), color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null, ...(testCase.runLanguage ? { langEastAsia: 'ja-jp' } : {}),
    })),
  } as unknown as DocParagraph;
  const section: SectionProps = {
    pageWidth: testCase.band + 40, pageHeight: 40000,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    ...(testCase.grid ? { docGridType: testCase.grid.type, docGridLinePitch: 24, docGridCharSpace: testCase.grid.charSpace } : {}),
  };
  const layout = layoutBodyModel([paragraph as BodyElement], section, makeCtx(), {}, { ...testCase.settings });
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) => node.kind === 'paragraph' ? [...node.lines] : []))
    .map((line) => {
      const placed = line.placements.filter((p): p is TextPlacement => p.kind === 'text' && p.role !== 'numbering-marker');
      let over = 0;
      for (const p of placed) {
        // Trailing spaces by their share of the advance (a character grid
        // widens every character's pitch alike).
        const hanging = /[ ]*$/u.exec(p.text)![0].length;
        const share = p.advancePt / [...p.text].length;
        if (hanging < p.text.length) over = Math.max(over, p.origin.xPt + p.advancePt - hanging * share - 20 - testCase.band);
      }
      // §17.3.1.21: one closing mark ending the line may hang past the band,
      // by its advance (its grid cell on a character grid).
      const last = [...placed.map((p) => p.text).join('').trimEnd()].at(-1);
      const lastPlaced = [...placed].reverse().find((p) => p.text.trimEnd().length > 0);
      if (testCase.overflowPunct && last !== undefined && MARKS.includes(last) && lastPlaced !== undefined) {
        over = Math.max(0, over - lastPlaced.advancePt / [...lastPlaced.text].length);
      }
      return { text: placed.map((p) => p.text).join(''), over };
    });
}

/** The Latin letter runs the line ends cut, by the source offset of each
 * run's start, with the text of the line that ends inside it. */
function latinCuts(testCase: Case, lines: readonly { text: string }[]): Map<number, string> {
  const source = testCase.runs.join('');
  const cuts = new Map<number, string>();
  let position = 0;
  lines.forEach((line, index) => {
    for (const character of line.text) {
      while (source[position] === '\t' && character !== '\t') position += 1;
      position += character.length;
    }
    if (index + 1 === lines.length || !/[a-z]/u.test(source[position - 1] ?? '') || !/[a-z]/u.test(source[position] ?? '')) return;
    let start = position - 1;
    while (start > 0 && /[a-z]/u.test(source[start - 1]!)) start -= 1;
    cuts.set(start, line.text);
  });
  return cuts;
}

/** The source between the U+0020 spaces or tabs around `offset` holds glue. */
function gluedWord(testCase: Case, offset: number): boolean {
  const source = testCase.runs.join('');
  let start = offset;
  while (start > 0 && !/[ \t]/u.test(source[start - 1]!)) start -= 1;
  let end = offset;
  while (end < source.length && !/[ \t]/u.test(source[end]!)) end += 1;
  return GLUE.some((glue) => source.slice(start, end).includes(glue));
}

/** The runs from the start of line `index` on (tabs are not text placements). */
function runsFrom(runs: readonly string[], lines: readonly { text: string }[], index: number): [string[], number] {
  const source = runs.join('');
  let position = 0;
  for (const line of lines.slice(0, index)) {
    for (const character of line.text) {
      while (source[position] === '\t' && character !== '\t') position += 1;
      position += character.length;
    }
  }
  const rest: string[] = [];
  let start = 0;
  for (const run of runs) {
    const end = start + run.length;
    if (end > position) rest.push(run.slice(Math.max(0, position - start)));
    start = end;
  }
  return [rest, position];
}

/** The paragraph's text from source offset `position` on, its runs
 * keeping their ruby and size, laid out in `testCase`'s paragraph, starts
 * with `head` on its first line, inside the band: the line a boundary at
 * `position` would start holds it. */
function startsLineWith(testCase: Case, position: number, head: string): boolean {
  const runs: string[] = [];
  const rubyAt = new Set<number>();
  const sizeAt = new Map<number, number>();
  let start = 0;
  let length = 0;
  for (const run of testCase.runs) {
    const end = start + run.length;
    if (end > position) {
      const size = testCase.sizeAt?.get(start);
      if (size !== undefined) sizeAt.set(length, size);
      if (start >= position && testCase.rubyAt.has(start)) rubyAt.add(length);
      runs.push(run.slice(Math.max(0, position - start)));
      length += runs.at(-1)!.length;
    }
    start = end;
  }
  // A retraction fits the moved text and the unit after it in a whole line
  // as they stand: without a justified line's interword compression and
  // without a mark hanging past the line's end.
  const [first] = overflows({ ...testCase, runs, rubyAt, sizeAt, justified: false, overflowPunct: false });
  return first !== undefined && first.text.startsWith(head) && first.over <= 0.01;
}

/** The source offsets inside a ruby run (not at its start): no line
 * breaks there, the cell is placed whole. */
function insideRuby(testCase: Case): Set<number> {
  const inside = new Set<number>();
  let start = 0;
  for (const run of testCase.runs) {
    if (testCase.rubyAt.has(start)) for (let at = start + 1; at < start + run.length; at += 1) inside.add(at);
    start += run.length;
  }
  return inside;
}

/** The U+0020 breaks a line ends at that the spaced table forbids although
 * an earlier boundary of the line was legal and the text from it, with the
 * first unit of the next line, fits a line: the cases are those the check
 * can read off the placed text (kinsoku on, the document's table, no
 * label, indent, tab, glue or noBreakHyphen). */
function forbiddenSpaceBreaks(testCase: Case, lines: readonly { text: string }[]): string[][] {
  const source = testCase.runs.join('');
  // A run language is read only where it names the document's table.
  if (testCase.kinsokuOff || (testCase.runLanguage && testCase.settings.eastAsiaLanguage !== 'ja-JP') || testCase.label || testCase.indentLeft !== 0
    || testCase.indentFirst !== 0 || /[\t\u00a0\u2060\u2011]/u.test(source)) return [];
  const ruby = insideRuby(testCase);
  // Ruby cells, other sizes and kerned pairs leave no fixed advance per
  // character: the text from a boundary on is laid out, as the line it
  // would start.
  const laidOut = testCase.grid !== undefined || testCase.rubyAt.size > 0 || (testCase.sizeAt?.size ?? 0) > 0
    || testCase.kerning === true;
  let lineStart = 0;
  const rules = resolveWordKinsokuRules({ eastAsiaLanguage: testCase.settings.eastAsiaLanguage });
  const start = rules.spacedLineStartForbidden!;
  const end = rules.spacedLineEndForbidden!;
  const cp = (character: string | undefined) => character?.codePointAt(0);
  const cjk = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
  const found: string[][] = [];
  lines.forEach((line, index) => {
    const following = lines[index + 1];
    const from = lineStart;
    lineStart += line.text.length;
    if (!following || !/ $/u.test(line.text) || following.text.startsWith(' ')) return;
    const characters = [...line.text];
    const ink = [...line.text.trimEnd()];
    if (ink.length === 0) return;
    if (!start.has(cp([...following.text][0])!) && !end.has(cp(ink.at(-1))!)) return;
    const unit = [...following.text.replace(/ .*$/su, '')].length;
    for (let at = ink.length - 1; at > 0; at -= 1) {
      const before = characters[at - 1]!;
      const after = characters[at]!;
      const position = from + characters.slice(0, at).join('').length;
      if (after === ' ' || ruby.has(position)) continue;
      let legal: boolean;
      if (before === ' ') {
        const base = [...line.text.slice(0, characters.slice(0, at).join('').length).trimEnd()].at(-1);
        legal = base !== undefined && !start.has(cp(after)!) && !end.has(cp(base)!);
      } else {
        legal = (cjk.test(before) || cjk.test(after))
          && !rules.lineStartForbidden.has(cp(after)!) && !rules.lineEndForbidden.has(cp(before)!);
      }
      // The line's spaces move with the text and no longer trail.
      const moved = characters.slice(at).join('');
      if (legal && (laidOut
        ? startsLineWith(testCase, position, moved + [...following.text].slice(0, unit).join(''))
        : (characters.length - at + unit) * 10 <= testCase.band)) {
        found.push([line.text, following.text]);
        return;
      }
    }
  });
  return found;
}

/** The line ends the document's table forbids, read off the placed text
 * and the table alone: between two characters (the base of the cluster that
 * ends the line and the lead of the next) the per-character sets,
 * across the U+0020 spaces that end a line the across-space sets. Ends at a
 * tab, or at spaces after one, are left out (no retraction crosses a tab),
 * as are paragraphs with kinsoku off, and the cut beside Hangul of a word
 * that has the line to itself (WORD_KOREAN_WORD_BREAKS). */
const GRAPHEMES = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

function tableViolations(testCase: Case, lines: readonly { text: string }[]): string[][] {
  if (testCase.kinsokuOff) return [];
  const custom = (testCase.settings as { kinsokuCustomTables?: Record<string, { lang: string; val: string }[]> }).kinsokuCustomTables;
  const rules = resolveWordKinsokuRules({
    eastAsiaLanguage: testCase.settings.eastAsiaLanguage,
    noLineBreaksBefore: custom?.noLineBreaksBefore, noLineBreaksAfter: custom?.noLineBreaksAfter,
  });
  const source = testCase.runs.join('');
  const cp = (character: string | undefined) => character?.codePointAt(0) ?? -1;
  const found: string[][] = [];
  for (let index = 0; index + 1 < lines.length; index += 1) {
    const [, position] = runsFrom(testCase.runs, lines, index + 1);
    let before = position - 1;
    while (before >= 0 && source[before] === ' ') before -= 1;
    if (source[before] === '\t' || source[position] === '\t') continue;
    const head = lines[index]!.text;
    if (!head.includes(' ') && /[가-힣]/u.test(source.slice(position - 1, position + 1))) continue;
    const lead = [...lines[index + 1]!.text][0];
    // The base of the cluster that ends the line: its combining marks and
    // variation selector are not what the table names.
    const ink = [...GRAPHEMES.segment(head.replace(/ +$/u, ''))].at(-1)?.segment;
    if (lead === undefined || ink === undefined) continue;
    const forbidden = head.endsWith(' ')
      ? rules.spacedLineStartForbidden!.has(cp(lead)) || rules.spacedLineEndForbidden!.has(cp(ink))
      : rules.lineStartForbidden.has(cp(lead)) || rules.lineEndForbidden.has(cp(ink));
    if (forbidden) found.push([head, lines[index + 1]!.text]);
  }
  return found;
}

describe('WORD_KINSOKU_TABLES against the established table', () => {
  it('runs no line past the band that the established table keeps inside it', () => {
    const next = random(2545);
    const failures: unknown[] = [];
    const cuts: unknown[] = [];
    // No line ends at a U+0020 break the spaced table forbids where an
    // earlier legal boundary could take the line's end down (the
    // retraction searches decide by edgesForbidBreak, kinsoku.ts).
    const spaceBreaks: unknown[] = [];
    let overflowing = 0;
    for (let index = 0; index < Number(process.env.KD_N ?? 2000); index += 1) {
      const testCase = generate(next);
      const laidBefore = fallbackCount();
      const lines = overflows(testCase);
      // A paragraph the guard lays out with the established rules has no
      // rule across spaces.
      if (fallbackCount() === laidBefore) {
        for (const pair of forbiddenSpaceBreaks(testCase, lines)) spaceBreaks.push({ index, testCase, pair });
        // Nor at any boundary the table forbids, legal alternative or not
        // (pass-operations.ts kinsokuTablesForbiddenEnd).
        for (const pair of tableViolations(testCase, lines)) spaceBreaks.push({ index, testCase, pair });
      }
      let whole: { text: string; over: number }[] | undefined;
      // No line ends inside a Latin word that the line could have broken
      // before at a space, unless the established table cuts that word too,
      // or has to cut a word after a space on a line of its own (kinsoku and
      // whole words conflict there), or glue (WORD_GLUE_CHARACTER_NO_BREAK)
      // makes the word's unit one that only an emergency boundary can break.
      const cut = latinCuts(testCase, lines);
      if ([...cut.values()].some((line) => /\S +\S/u.test(line))) {
        established = true;
        try {
          whole ??= overflows(testCase);
          const reference = latinCuts(testCase, whole);
          const referenceCutsAfterSpace = [...reference.values()].some((line) => /\S +\S/u.test(line));
          for (const [start, line] of cut) {
            if (/\S +\S/u.test(line) && !reference.has(start) && !referenceCutsAfterSpace && !gluedWord(testCase, start)) {
              cuts.push({ index, testCase, line });
            }
          }
        } finally {
          established = false;
        }
      }
      lines.forEach((line, lineIndex) => {
        if (line.over <= 0.01) return;
        overflowing += 1;
        // With the established table the same line overflows as far, laid
        // out in the whole paragraph or from this line on; or the tables
        // caused it.
        established = true;
        try {
          whole ??= overflows(testCase);
          const reference = whole.find((other) => other.text === line.text)
            ?? overflows(testCase, ...runsFrom(testCase.runs, lines, lineIndex))[0];
          if (!reference || reference.over < line.over - 0.01) {
            failures.push({ index, testCase, line, reference });
          }
        } finally {
          established = false;
        }
      });
    }
    expect(failures).toEqual([]);
    expect(cuts).toEqual([]);
    expect(spaceBreaks).toEqual([]);
    // The corpus does reach overflowing units (a check of the check).
    expect(overflowing).toBeGreaterThan(0);
  }, 120_000);

  it('ends no line at a U+0020 break the spaced table forbids when a legal boundary moves it', () => {
    // A mark at either edge of spaced words near the band's end: CJK text,
    // the mark, spaces, a short word, spaces, a closing mark, more text, or
    // CJK text, a Latin word, spaces and a closing mark, at every offset to
    // the band, in every table, with and without overflowPunct, in
    // compatibility modes 14 and 15, on character grids too (both kinds,
    // with narrowed and widened pitches), with ruby cells, mixed font
    // sizes and kerned U+0020 pairs; and the mark both tables forbid across the spaces on either
    // side of them, before a Latin word.
    const next = random(2546);
    const pick = <T,>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
    const found: unknown[] = [];
    let checked = 0;
    for (let index = 0; index < Number(process.env.KD_SPACE_N ?? 2000); index += 1) {
      const language = pick(LANGUAGES);
      const table = WORD_KINSOKU_TABLES[(language ?? 'ja-JP') as WordKinsokuLanguage];
      // Half the cases glue a Latin word to the CJK text before the spaces
      // (WORD_EAST_ASIAN_AUTO_SPACE puts a gap there, none at a line start).
      const autoSpace = next() < 0.5;
      const bothEdges = !autoSpace && next() < 0.6;
      // Marks on both edges are tried on short lines at every band in 5 pt
      // steps, where a grid's cells round the most, and 1 pt short of them,
      // where a kerned pair (-1 pt) decides the fit.
      const band = bothEdges ? 60 + 5 * Math.floor(next() * 13) - (next() < 0.3 ? 1 : 0) : pick(BANDS);
      const lead = pick(IDEOGRAPHS).repeat(Math.max(1, band / 10 - 6 + Math.floor(next() * 6)));
      const word = pick([pick(IDEOGRAPHS), 'ab', pick(IDEOGRAPHS).repeat(2)]);
      // With the gap, the Latin word, its spaces, the mark and the text after
      // it fill exactly a line once moved there: only a fit that leaves the
      // gap behind (none at a line start) admits the move.
      const spaces = 1 + Math.floor(next() * 2);
      const tail = 1 + Math.floor(next() * 3);
      // Marks on both edges follow CJK text or Latin words and a space;
      // the word after the spaces is led by a mark or not.
      const text = bothEdges
        ? `${next() < 0.5 ? pick(IDEOGRAPHS).repeat(1 + Math.floor(next() * 3)) : pick(['ab ', 'x a’ '])}${pick([...table.end])}${' '.repeat(spaces)}`
          + `${next() < 0.5 ? pick([...table.start]) : ''}${'xyzxyz'.slice(0, 2 * tail - Math.floor(next() * 2))}${next() < 0.5 ? ` ${word}` : ''}`
        : !autoSpace
        ? `${lead}${pick([...table.end])} ${word} ${pick([...table.start])}${next() < 0.5 ? ' ' : ''}${pick(IDEOGRAPHS)}`
        : `${pick(IDEOGRAPHS).repeat(1 + Math.floor(next() * (spaces + tail)))}${'a'.repeat(band / 10 - spaces - 1 - tail)}`
          + `${' '.repeat(spaces)}${pick([...table.start])}${'d'.repeat(tail)}`;
      const runs: string[] = [];
      for (let rest = text; rest.length > 0;) {
        const cut = next() < 0.6 ? rest.length : 1 + Math.floor(next() * rest.length);
        runs.push(rest.slice(0, cut));
        rest = rest.slice(cut);
      }
      // Most cases run each word after spaces apart, and some of those runs
      // carry ruby (a cell placed whole) or other font sizes: the moved text
      // and the unit after it are then no fixed number of characters.
      const rubyAt = new Set<number>();
      const sizeAt = new Map<number, number>();
      if (next() < 0.7) {
        runs.splice(0, runs.length, ...runs.flatMap((run) => run.split(/(?<= )(?=[^ ])/u)));
        const sized = next() < 0.5;
        let start = 0;
        for (const run of runs) {
          if (run.length <= 3 && !run.includes(' ') && next() < 0.6) rubyAt.add(start);
          if (sized) sizeAt.set(start, pick([16, 20, 24, 28]));
          start += run.length;
        }
      }
      const testCase: Case = {
        runs, rubyAt, sizeAt, rubyPt: pick([5, 6]), kerning: next() < 0.3, settings: { ...(language ? { eastAsiaLanguage: language } : {}),
          compatibilityMode: next() < 0.5 ? 14 : 15 },
        // The gap needs the run's East Asian language (ja-JP documents only,
        // so the table is the document's).
        // Justified lines refuse a unit their interword compression cannot
        // fit, and end the line before it on a path of their own.
        kinsokuOff: false, runLanguage: autoSpace && language === 'ja-JP', justified: next() < (bothEdges ? 0.4 : 0.2), overflowPunct: next() < 0.5, band,
        label: false, indentLeft: 0, indentFirst: 0,
        ...(next() < (bothEdges ? 0.8 : 0.4) ? { grid: { type: pick(['snapToChars', 'linesAndChars'] as const), charSpace: pick([-4096, 0, 4096, 8192]) } } : {}),
      };
      const before = fallbackCount();
      const lines = overflows(testCase);
      if (fallbackCount() > before) continue;
      checked += 1;
      for (const pair of forbiddenSpaceBreaks(testCase, lines)) found.push({ index, testCase, pair });
    }
    expect(found).toEqual([]);
    expect(checked).toBeGreaterThan(0);
  }, 120_000);

  it('leaves ordinary text to the tables: the fallback stays rare', () => {
    // Ordinary text: space-delimited Latin words of up to five letters with
    // the usual sentence marks, and Japanese, Chinese and Korean sentences
    // with theirs, in every table, band, grid and list setting the corpus
    // above uses; no token is wider than its line. A fallback there comes
    // from a closing mark both tables forbid at a line start kept past the
    // band with nothing before it that moves (only one final mark the
    // paragraph's hanging policy hangs is allowed past it), which the
    // established rules mostly lay out the same way: 74 paragraphs in 10,000
    // seeded ones (123 with overflowPunct on in all). The bound, one in
    // fifty, leaves room for that and fails if the guard starts firing on
    // ordinary breaks.
    const next = random(1211);
    const pick = <T,>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
    const latin = ['a', 'an', 'the', 'word', 'line', 'break', 'table', 'mark', 'font', 'text'];
    const cjk = ['日本語の文章', '中文句子', '한국어 문장', '漢字かな交じり', 'カタカナ'];
    let fell = 0;
    const total = Number(process.env.KD_ORDINARY_N ?? 1000);
    for (let index = 0; index < total; index += 1) {
      let text = '';
      for (let count = 6 + Math.floor(next() * 20); count > 0; count -= 1) {
        const kind = next();
        if (kind < 0.5) {
          const mark = next() < 0.15 ? pick([',', '.', ';', ':', '!', '?']) : '';
          text += `${text === '' || text.endsWith(' ') ? '' : ' '}${pick(latin)}${mark} `;
        } else if (kind < 0.85) text += pick(cjk) + (next() < 0.5 ? pick(['、', '。', '，', '！', '？']) : '');
        else text += pick(['「', '（', '“']) + pick(cjk) + pick(['」', '）', '”']) + (next() < 0.5 ? '。' : '');
      }
      const generated = generate(next);
      // A list label shortens the first line: at the narrowest band a
      // five-letter word would be wider than what is left of it.
      const base = generated.band < 160 ? { ...generated, label: false } : generated;
      const runs: string[] = [];
      for (let rest = text; rest.length > 0;) {
        const cut = next() < 0.6 ? rest.length : 1 + Math.floor(next() * rest.length);
        runs.push(rest.slice(0, cut));
        rest = rest.slice(cut);
      }
      const before = fallbackCount();
      overflows({ ...base, runs, rubyAt: new Set() });
      if (fallbackCount() > before) fell += 1;
    }
    expect(fell / total).toBeLessThanOrEqual(1 / 50);
  }, 120_000);

  it('cuts no word under the tables, wherever they shift a line start', () => {
    // The guard exempts no word cut (pass-operations.ts kinsokuTablesCutWord):
    // whether the established rules would cut a word too depends on where
    // their lines start, and the tables shift line starts (a ruby cell or a
    // mark moved down, a seam only they glue, a line-start mark's
    // compression, the placement widths of a character grid). So
    // - a paragraph the tables keep ends no line inside a word nor at a
    //   boundary the table forbids (an emergency split of a unit only the
    //   tables glue reads widths alone), and runs no line past the band
    //   further than the established rules do;
    // - any other paragraph is the established layout, line for line.
    // Seeded paragraphs put what shifts a line start (ruby cells narrower
    // and wider than their base, table members, decomposed letters, glue)
    // before words, or chains of table members and ideographs (some with a
    // combining mark or a variation selector after them), that fill a
    // line exactly, nearly, or more than once, at the end of a nearly full
    // line, in random runs, on character grids, justified, in both
    // compatibility modes and every table, down to bands of four cells.
    const next = random(23);
    const pick = <T,>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
    const letters = [...'abcxyzAB0129'];
    // The table members a word may hold as a letter or digit (ˇ, ˉ, …).
    const letterMembers = MARKS.filter((mark) => /^[\p{L}\p{N}]$/u.test(mark) && !/\p{Script=Han}|\p{Script=Hangul}|\p{Script=Hiragana}|\p{Script=Katakana}/u.test(mark));
    const word = (length: number): string => {
      let text = '';
      for (let left = length; left > 0; left -= 1) {
        const odd = next();
        text += odd < 0.05 ? pick(['ß', 'e\u0301']) : odd < 0.1 ? pick(letterMembers) : pick(letters);
      }
      return text;
    };
    const keptCuts: unknown[] = [];
    const forbiddenEnds: unknown[] = [];
    const wider: unknown[] = [];
    const differing: unknown[] = [];
    let kept = 0;
    let fell = 0;
    let referenceCuts = 0;
    for (let index = 0; index < Number(process.env.KD_CUT_N ?? 600); index += 1) {
      // The spied module records every call: long sweeps drop the records.
      vi.clearAllMocks();
      const drawn = generate(next);
      const shifted = next() < 0.6;
      const generated = shifted && next() < 0.3 ? { ...drawn, band: pick([40, 60, 80]) } : drawn;
      const cells = generated.band / 10;
      let text = '';
      // Runs cut at these offsets, whatever else is cut: the shifting item
      // is a run (a segment, a ruby cell) of its own.
      const seams = new Set<number>();
      const rubyAt = new Set<number>();
      if (shifted) {
        // A line filled to within three cells of its end, the shifting
        // items, then a word about as wide as a line.
        const fill = cells - Math.floor(next() * 4);
        text = next() < 0.6 ? pick(IDEOGRAPHS).repeat(fill)
          : `${word(Math.max(1, fill - 4))} ${pick(IDEOGRAPHS).repeat(3)}`;
        for (let count = 1 + Math.floor(next() * 3); count > 0; count -= 1) {
          seams.add(text.length);
          const kind = next();
          const item = kind < 0.35 ? pick(letters) : kind < 0.5 ? 'e\u0301' : kind < 0.7 ? pick(letterMembers)
            : kind < 0.9 ? pick(MARKS) : pick(GLUE);
          if (!/[\s\u00a0\u2060\u2011]/u.test(item) && next() < 0.6) rubyAt.add(text.length);
          text += item;
        }
        seams.add(text.length);
        const shape = next();
        // A third of the units are chains the tables glue: members of the
        // tables and ideographs, about a line wide.
        if (next() < 0.35) {
          for (let left = cells - 2 + Math.floor(next() * 6); left > 0; left -= 1) {
            text += next() < 0.7 ? pick(MARKS) : pick(IDEOGRAPHS);
            // Now and then a combining mark or a variation selector
            // extends the member: the table reads its base.
            if (next() < 0.2) text += pick(['\u20DD', '\uFE00', '\u3099']);
          }
        } else text += word(shape < 0.6 ? cells - 3 + Math.floor(next() * 5) : shape < 0.8 ? 2 + Math.floor(next() * 50) : 2 + Math.floor(next() * 6));
        if (next() < 0.5) text += ` ${word(2 + Math.floor(next() * cells))}${next() < 0.5 ? pick(MARKS) : ''}`;
      } else {
        for (let count = 2 + Math.floor(next() * 8); count > 0; count -= 1) {
          const kind = next();
          if (kind < 0.45) {
            const shape = next();
            text += word(shape < 0.4 ? 2 + Math.floor(next() * 50)
              : shape < 0.7 ? cells - Math.floor(next() * 4) : 2 + Math.floor(next() * 8));
          } else if (kind < 0.65) text += ' ';
          else if (kind < 0.85) text += pick(MARKS);
          else if (kind < 0.92) text += pick(GLUE);
          else text += pick(IDEOGRAPHS);
        }
      }
      const runs: string[] = [];
      for (let rest = text; rest.length > 0;) {
        const at = text.length - rest.length;
        let cut = next() < 0.4 ? rest.length : 1 + Math.floor(next() * Math.min(rest.length, 6));
        for (let inside = 1; inside < cut; inside += 1) if (seams.has(at + inside)) { cut = inside; break; }
        const run = rest.slice(0, cut);
        if (!shifted && run.length <= 2 && !/[\s\u00a0\u2060\u2011]/u.test(run) && next() < 0.3) rubyAt.add(at);
        runs.push(run);
        rest = rest.slice(cut);
      }
      // Now and then a custom table (§17.15.1.59) names a letter.
      const language = generated.settings.eastAsiaLanguage ?? 'ja-JP';
      const settings = next() < 0.2 ? { ...generated.settings, kinsokuCustomTables: {
        [pick(['noLineBreaksBefore', 'noLineBreaksAfter'] as const)]: [{ lang: language, val: pick(letters) + pick(letterMembers) }],
      } } : generated.settings;
      // The shifted shapes read best without a label or indent; a third of
      // the rest are the corpus above as generated.
      const testCase: Case = shifted
        ? { ...generated, settings, runs, rubyAt, rubyText: pick(['ア', 'アア', 'アアアア']), label: false, indentLeft: 0, indentFirst: 0,
          kinsokuOff: generated.kinsokuOff && next() < 0.3 }
        : next() < 0.3 ? generated : { ...generated, settings, runs, rubyAt };
      const before = fallbackCount();
      const lines = overflows(testCase);
      const fellBack = fallbackCount() > before;
      const source = testCase.runs.join('');
      // A letter or digit of a word, or a mark extending one, on both sides
      // of a line end: read off the source, apart from the guard's reading
      // of the line items.
      const wordCharacter = (character: string | undefined) => character !== undefined
        && /^[\p{L}\p{N}\p{M}]$/u.test(character) && !/[\u3000-\u30ff\uff00-\uffef]/u.test(character)
        && !/\p{Script=Han}|\p{Script=Hangul}|\p{Script=Hiragana}|\p{Script=Katakana}/u.test(character);
      const cutLines = (laid: readonly { text: string }[]): number[] => {
        const found: number[] = [];
        for (let lineIndex = 0; lineIndex + 1 < laid.length; lineIndex += 1) {
          const [rest, position] = runsFrom(testCase.runs, laid, lineIndex + 1);
          const end = [...source.slice(0, position).replace(/\p{M}+$/u, '')].at(-1);
          if (rest.length > 0 && wordCharacter(end) && !/\p{M}/u.test(end ?? '')
            && wordCharacter(source.slice(position, position + 1))) found.push(lineIndex);
        }
        return found;
      };
      // (Read under the tables, before the established rules are switched in.)
      const violations = fellBack ? [] : tableViolations(testCase, lines);
      established = true;
      let reference: { text: string; over: number }[];
      try {
        reference = overflows(testCase);
        if (fellBack) {
          fell += 1;
          if (JSON.stringify(lines) !== JSON.stringify(reference)) differing.push({ index, testCase, lines, reference });
          continue;
        }
        kept += 1;
        referenceCuts += cutLines(reference).length;
        for (const lineIndex of cutLines(lines)) keptCuts.push({ index, testCase, line: lines[lineIndex], reference });
        for (const pair of violations) forbiddenEnds.push({ index, testCase, pair, reference });
        lines.forEach((line, lineIndex) => {
          if (line.over <= 0.01) return;
          // The established rules run the same line as far past the band,
          // in the whole paragraph or laid out from this line on.
          const same = reference.find((other) => other.text === line.text)
            ?? overflows(testCase, ...runsFrom(testCase.runs, lines, lineIndex))[0];
          if (!same || same.over < line.over - 0.01) wider.push({ index, testCase, line, same });
        });
      } finally {
        established = false;
      }
    }
    expect(keptCuts).toEqual([]);
    expect(forbiddenEnds).toEqual([]);
    expect(wider).toEqual([]);
    expect(differing).toEqual([]);
    // The corpus reaches both outcomes, and paragraphs the tables keep
    // whose words the established rules cut (a check of the check).
    expect(kept).toBeGreaterThan(50);
    expect(fell).toBeGreaterThan(50);
    expect(referenceCuts).toBeGreaterThan(0);
  }, 120_000);

  it('moves a word down with a leader in a run of its own only where both fit a line', () => {
    // retractLeadingKinsoku moves the word before the spaces only when it
    // fits a whole line beside the unit the leader leads. Otherwise the
    // line could only break at the spaces, before a leader the table
    // forbids there: the paragraph takes the established layout, which
    // breaks at the spaces.
    const before = fallbackCount();
    const laid = (runs: string[]) => overflows({
      runs, rubyAt: new Set(), settings: { eastAsiaLanguage: 'ja-JP' },
      kinsokuOff: false, runLanguage: false, justified: false, overflowPunct: false, band: 200,
      label: false, indentLeft: 0, indentFirst: 0,
    }).map((line) => line.text);
    expect(laid(['xxxxx yyyyyyyyy ', ')zzzzzz'])).toEqual(['xxxxx ', 'yyyyyyyyy )zzzzzz']);
    expect(fallbackCount()).toBe(before);
    expect(laid(['xxxxx yyyyyyyyyyyyy ', ')zzzzzz'])).toEqual(['xxxxx yyyyyyyyyyyyy ', ')zzzzzz']);
    expect(fallbackCount()).toBeGreaterThan(before);
  });

  it('moves a line-end-forbidden end down before a unit justified compression refuses', () => {
    // The kerned pair in 'xyz ' makes the refused unit restart on a fresh
    // line; '＄' may not end a line, so it moves down with the unit, as
    // without the pair.
    const laid = (kerning: boolean) => overflows({
      runs: ['한한한＄ xyz ab'], rubyAt: new Set(), settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 },
      kinsokuOff: false, runLanguage: false, justified: true, overflowPunct: true, band: 65,
      label: false, indentLeft: 0, indentFirst: 0, kerning,
    }).map((line) => line.text);
    expect(laid(true)).toEqual(laid(false));
    expect(laid(true)).toEqual(['한한한', '＄ xyz ', 'ab']);
    // The unit keeps its pair with the space before it, which moves down
    // with the mark: '＄ xyzxyz' is 79 pt.
    const moved = overflows({
      runs: ['漢漢漢＄ xyzxyz'], rubyAt: new Set(), settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 },
      kinsokuOff: false, runLanguage: false, justified: true, overflowPunct: false, band: 79,
      label: false, indentLeft: 0, indentFirst: 0, kerning: true,
    }).map((line) => line.text);
    expect(moved).toEqual(['漢漢漢', '＄ xyzxyz']);
  });

  it('lays a paragraph the guard flags out exactly as the established rules do', () => {
    const plain: Case = {
      runs: [], rubyAt: new Set(), settings: { eastAsiaLanguage: 'ja-JP' }, kinsokuOff: false, runLanguage: false,
      justified: false, overflowPunct: false, band: 200, label: false, indentLeft: 0, indentFirst: 0,
    };
    const flagged: Case[] = [
      // Round-8 repros: a Latin word before spaces and marks on a Korean
      // character grid, and a mark pair after a space in mode 14.
      { ...plain, runs: ['abcdefghijklmnop   ›°》'], settings: { eastAsiaLanguage: 'ko-KR' }, overflowPunct: true,
        grid: { type: 'linesAndChars', charSpace: 0 } },
      { ...plain, runs: ['hello banana 。¢banana'], settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 14 }, band: 140 },
      // A table member in a run of its own after a number it would cut.
      { ...plain, runs: ['12345678901234567890', '%'] },
      // A member the table glues at a seam of a paragraph with kinsoku off.
      { ...plain, runs: ['12345678901234567890', '¢'], kinsokuOff: true },
      // The same with a list label, an indent and a justified line.
      { ...plain, runs: ['ab 1234567890123456', '%xx'], label: true, indentLeft: 15, justified: true },
    ];
    for (const testCase of flagged) {
      const before = fallbackCount();
      const tables = overflows(testCase).map((line) => line.text);
      expect(fallbackCount(), testCase.runs.join('')).toBeGreaterThan(before);
      established = true;
      try {
        expect(tables, testCase.runs.join('')).toEqual(overflows(testCase).map((line) => line.text));
      } finally {
        established = false;
      }
    }
  });

  it('lays a flagged paragraph in a table cell or a text box out as the established rules do', () => {
    const run = (text: string) => ({
      type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null,
    });
    const paragraphOf = (runs: unknown[]) => ({
      type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
      spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
      defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', overflowPunct: true, runs,
    });
    const nobody = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
    // 140 pt wide, compatibility mode 14. In the cell, whose policy hangs no
    // mark, the round-8 mark pair after a space; in the text box, two marks
    // after the spaces, of which at most one may hang.
    const texts = ['hello banana 。', '¢banana'];
    const boxTexts = ['xxxxxxxxxxxxx 。', '」x'];
    const cell = {
      type: 'table', colWidths: [140], borders: nobody, jc: 'left', layout: 'fixed',
      cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
      rows: [{ rowHeight: null, rowHeightRule: 'auto', isHeader: false, cells: [{
        content: [paragraphOf(texts.map(run))], colSpan: 1, vMerge: null, borders: nobody,
        background: null, vAlign: 'top', widthPt: 140,
      }] }],
    };
    const box = paragraphOf([{
      type: 'shape', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null,
      widthPt: 140, heightPt: 100, textAnchor: 't', textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0,
      textVert: null, textBlocks: [{ text: boxTexts.join(''), fontSizePt: 20, alignment: 'left',
        runs: boxTexts.map((text) => ({ text, fontSizePt: 20, fontFamily: 'NotInMetrics' })) }],
    }]);
    const section: SectionProps = {
      pageWidth: 240, pageHeight: 40000, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    };
    const numberLines = (body: unknown): string[][] => {
      const found: string[][] = [];
      const seen = new Set<object>();
      const walk = (value: unknown): void => {
        if (value === null || typeof value !== 'object' || seen.has(value)) return;
        seen.add(value);
        const node = value as { kind?: string; lines?: { placements: { kind: string; text?: string }[] }[] };
        if (node.kind === 'paragraph' && Array.isArray(node.lines)) {
          const lines = node.lines.map((line) => line.placements.filter((p) => p.kind === 'text').map((p) => p.text).join(''));
          if (/^(hello|xxx)/u.test(lines.join(''))) found.push(lines);
        }
        for (const child of Object.values(value)) walk(child);
      };
      walk(layoutBodyModel([body as BodyElement], section, makeCtx(), {}, { eastAsiaLanguage: 'ja-JP', compatibilityMode: 14 }).pages);
      return found;
    };
    for (const [name, body] of [['cell', cell], ['text box', box]] as const) {
      const before = fallbackCount();
      const tables = numberLines(body);
      expect(tables, name).toHaveLength(1);
      expect(fallbackCount(), name).toBeGreaterThan(before);
      established = true;
      try {
        expect(tables, name).toEqual(numberLines(body));
      } finally {
        established = false;
      }
    }
  });
});
