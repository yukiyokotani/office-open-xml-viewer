import { beforeAll, describe, expect, it, vi } from 'vitest';
import { resolveWordKinsokuRules } from '@silurus/ooxml-core';
import {
  initParser, inkLeftPt, inkRightPt, lineText, paragraphLayouts, parse, r, runs, type Options,
} from './test-support/dash-line-breaks.test-support.js';

// WORD_DASH_LINE_BREAKS is exact by construction: a paragraph either passes
// the output check of its pass under the per-language tables (no line past
// its band by more than a mark that may hang, no Latin word cut, no line end
// the tables forbid) or has exactly the layout it has without the rule
// (paragraph-measure.ts). Over seeded dash, CJK, punctuation, right-to-left
// and cluster-extender texts, band
// widths, languages, custom tables, overflowPunct, kinsoku off, fixed and
// AutoFit cells and run partitions, every layout is compared with the one
// the same code produces with the rule switched off.

let withoutRule = false;
vi.mock('./line-breaker/segment-builder.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./line-breaker/segment-builder.js')>();
  return {
    ...actual,
    buildSegments: (...[source, environment]: Parameters<typeof actual.buildSegments>) => actual.buildSegments(
      source, withoutRule ? { ...environment, wordDashLineBreaks: undefined } : environment),
  };
});

/** Every intrinsic width the layout asked for, in order. */
const intrinsic: number[] = [];
vi.mock('./layout/intrinsic-width.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/intrinsic-width.js')>();
  return {
    ...actual,
    measureParagraphIntrinsicWidths: (...args: Parameters<typeof actual.measureParagraphIntrinsicWidths>) => {
      const widths = actual.measureParagraphIntrinsicWidths(...args);
      intrinsic.push(widths.minWidthPt, widths.maxWidthPt);
      return widths;
    },
  };
});

beforeAll(initParser);

const ALPHABET = [
  'a', 'a', 'b', 'n', '1', '2', '-', '-', '-', '-', '\u2013', '\u2013', '\u2014', '\u2014', ' ', ' ',
  ')', '(', '/', '>', '<', '_', ',', '.', ':', '"', '\u05d0', '\u6f22', '\u5b57', '\u3041', '\u30fc',
  '\u3001', '\u3002', '\u300c', '\u300d', '\uff08', '\uff09', '\u{20BB7}', '\u200d', '\u0301', '\u00a0', '\u2011',
];
/** Right-to-left words among the dashes: a line's spaces and marks are not
 * drawn where its logical end is. */
const BIDI = [
  'a', 'b', 'n', '1', '-', '-', '\u2013', '\u2014', ' ', ' ', ' ', ' ', '\u05d0', '\u05d0', '\u05d0', '\u05d0',
  '\u6f22', '\u{20BB7}', '\u30fc', ')', '(', '/', '"',
];
/** Cluster extenders beside the dashes, at seams too. */
const CLUSTERS = [
  'a', '1', '-', '-', '\u2013', '\u2014', '\u2014', '\u5b57', '\u6f22', '\u3041', ' ',
  '\u200d', '\u200d', '\u200c', '\u0301', '\u0301', '\ufe0f', '\u3099', '\u{1F469}', '\u{1F1EF}',
];
const LANGUAGES = [undefined, 'ja-JP', 'zh-CN', 'zh-TW', 'ko-KR'] as const;

function random(seed: number): () => number {
  let state = seed;
  return () => (state = (Math.imul(state, 1664525) + 1013904223) >>> 0) / 2 ** 32;
}

interface Case {
  readonly text: string;
  readonly parts: readonly string[];
  readonly options: Options & { readonly widthPt: number };
  readonly kinsokuOff: boolean;
  readonly overflowPunct: boolean;
  readonly custom?: { readonly lang: string; readonly before?: string; readonly after?: string };
}

function generate(next: () => number, alphabet: readonly string[], rtlParagraph: boolean): Case {
  const pick = <T>(values: readonly T[]): T => values[Math.floor(next() * values.length)]!;
  const length = 3 + Math.floor(next() * 12);
  let text = '';
  for (let i = 0; i < length; i++) text += pick(alphabet);
  // A combining mark or joiner needs a base, and XML drops a leading one.
  text = text.replace(/^[\u200d\u200c\u0301\ufe0f\u3099 ]+/u, '').replace(/ +$/u, '') || '-';
  if (!/[-\u2013\u2014]/u.test(text)) text += pick(['-', '--', '\u2013', '\u2014']) + pick(['a', '\u6f22', ')', '1']);
  const parts: string[] = [];
  let current = '';
  for (const ch of text) {
    if (current && next() < 0.3) { parts.push(current); current = ''; }
    current += ch;
  }
  parts.push(current);
  const eastAsia = pick(LANGUAGES);
  const kinsokuOff = next() < 0.1;
  const overflowPunct = next() < 0.5;
  const lang = eastAsia ?? 'ja-JP';
  const custom = next() < 0.15
    ? (next() < 0.5 ? { lang, after: pick(['-', '\u2013\u2014-', '\u2014']) } : { lang, before: pick(['-', '\u2013', '\u2014-a']) })
    : undefined;
  const layout = next();
  return {
    text, parts, kinsokuOff, overflowPunct, custom,
    options: {
      widthPt: 30 + 10 * Math.floor(next() * 8),
      ...(eastAsia ? { eastAsia } : {}),
      ...(layout < 0.45 ? { table: true } : layout < 0.6 ? { table: true, autoFit: true } : {}),
      paragraphProperties: `${rtlParagraph ? '<w:bidi/>' : ''}${kinsokuOff ? '<w:kinsoku w:val="0"/>' : ''}${overflowPunct ? '' : '<w:overflowPunct w:val="0"/>'}`,
      ...(custom ? { settings: custom.after !== undefined
        ? `<w:noLineBreaksAfter w:lang="${custom.lang}" w:val="${custom.after}"/>`
        : `<w:noLineBreaksBefore w:lang="${custom.lang}" w:val="${custom.before}"/>` } : {}),
    },
  };
}

interface Laid {
  readonly lines: readonly string[];
  /** Each line's ink edge, its trailing spaces left out. */
  readonly ink: readonly number[];
  /** Each line's left ink edge (a right-to-left paragraph runs past the band there). */
  readonly inkLeft: readonly number[];
  readonly intrinsic: readonly number[];
  /** The width the paragraph was laid out in. */
  readonly bandPt: number;
}

function layout(testCase: Case, parts: readonly string[], rule: boolean): Laid {
  intrinsic.length = 0;
  withoutRule = !rule;
  try {
    const paragraph = paragraphLayouts(parse(runs(parts), testCase.options))[0];
    const lines = paragraph?.lines ?? [];
    return {
      lines: lines.map(lineText),
      ink: lines.map(inkRightPt),
      inkLeft: lines.map(inkLeftPt),
      intrinsic: [...intrinsic],
      bandPt: paragraph?.flowBounds.widthPt ?? 0,
    };
  } finally {
    withoutRule = false;
  }
}

const sorted = (text: string) => [...text].sort().join('');

const GRAPHEMES = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const base = (cluster: string | undefined) => cluster?.codePointAt(0) ?? -1;

/** Line ends the paragraph's per-language tables forbid, and Latin words
 * cut between two lines. */
function faults(testCase: Case, lines: readonly string[]): string[] {
  const rules = resolveWordKinsokuRules({
    eastAsiaLanguage: testCase.options.eastAsia,
    ...(testCase.custom?.before !== undefined ? { noLineBreaksBefore: [{ lang: testCase.custom.lang, val: testCase.custom.before }] } : {}),
    ...(testCase.custom?.after !== undefined ? { noLineBreaksAfter: [{ lang: testCase.custom.lang, val: testCase.custom.after }] } : {}),
  });
  const found: string[] = [];
  for (let index = 0; index + 1 < lines.length; index++) {
    const head = lines[index]!;
    // A line's text is in visual order: with a Hebrew letter its ends are not the source's.
    if (/\u05d0/u.test(head + lines[index + 1]!)) continue;
    const end = [...GRAPHEMES.segment(head.replace(/ +$/u, ''))].at(-1)?.segment;
    const lead = [...GRAPHEMES.segment(lines[index + 1]!)][0]?.segment;
    if (end === undefined || lead === undefined) continue;
    if (/^[a-z0-9]/u.test(lead) && /^[a-z0-9]/u.test(end) && !head.endsWith(' ')) found.push(`cut ${head}|${lead}`);
    // No line starts with the rest of a grapheme cluster.
    if ([...GRAPHEMES.segment(end + lead)].length === 1 && !head.endsWith(' ')) found.push(`cluster ${head}|${lead}`);
    if (testCase.kinsokuOff) continue;
    const forbidden = head.endsWith(' ')
      ? rules.spacedLineStartForbidden!.has(base(lead)) || rules.spacedLineEndForbidden!.has(base(end))
      : rules.lineStartForbidden.has(base(lead)) || rules.lineEndForbidden.has(base(end));
    if (forbidden) found.push(`forbidden ${head}|${lead}`);
  }
  return found;
}

describe('WORD_DASH_LINE_BREAKS against the layout without it', () => {
  it.each([
    ['mixed', ALPHABET, false], ['bidirectional', BIDI, false], ['right-to-left', BIDI, true], ['cluster', CLUSTERS, false],
  ] as const)('keeps a %s paragraph only where its lines pass the check', (_name, alphabet, rtlParagraph) => {
    const next = random(2545);
    const failures: unknown[] = [];
    let kept = 0;
    const seamDependent = { rule: 0, main: 0 };
    const count = Number(process.env.DASH_N ?? 1500);
    for (let sample = 0; sample < count; sample++) {
      const testCase = generate(next, alphabet, rtlParagraph);
      const label = { text: testCase.text, parts: testCase.parts, ...testCase.options };
      const whole = { rule: layout(testCase, [testCase.text], true), main: layout(testCase, [testCase.text], false) };
      const split = { rule: layout(testCase, testCase.parts, true), main: layout(testCase, testCase.parts, false) };
      for (const [form, { rule, main }] of [['one run', whole], ['runs', split]] as const) {
        // (Characters sorted: bidi reorders a line's Hebrew letters.)
        if (sorted(rule.lines.join('')) !== sorted(main.lines.join(''))) failures.push({ label, form, text: rule.lines });
        // Intrinsic widths never read the rule.
        if (rule.intrinsic.join() !== main.intrinsic.join()) failures.push({ label, form, intrinsic: rule.intrinsic, main: main.intrinsic });
        if (rule.lines.join('|') === main.lines.join('|')) continue;
        kept++;
        // One mark may hang past the band where the paragraph lets it.
        const bound = Math.max(rule.bandPt + (testCase.overflowPunct ? 10 : 0), ...main.ink) + 1e-6;
        const leftBound = Math.min(testCase.overflowPunct ? -10 : 0, ...main.inkLeft) - 1e-6;
        if (rule.inkLeft.some(ink => ink < leftBound)) failures.push({ label, form, inkLeft: rule.inkLeft, lines: rule.lines, main: main.lines, mainInkLeft: main.inkLeft });
        if (rule.ink.some(ink => ink > bound)) failures.push({ label, form, ink: rule.ink, band: [rule.bandPt, main.bandPt], mainInk: main.ink, lines: rule.lines, main: main.lines });
        // No fault the layout without the rule does not have at the same line end.
        const established = faults(testCase, main.lines);
        // (A right-to-left paragraph's line text is in visual order: its ends are not read.)
        const found = rtlParagraph ? [] : faults(testCase, rule.lines).filter(fault => !established.includes(fault));
        if (found.length > 0) failures.push({ label, form, found, lines: rule.lines, main: main.lines });
      }
      // Formatting seams: counted, as the layout without the rule depends
      // on them too (a seam is a break opportunity of its own in places).
      if (whole.main.lines.join('|') !== split.main.lines.join('|')) seamDependent.main++;
      if (whole.rule.lines.join('|') !== split.rule.lines.join('|')) seamDependent.rule++;
    }
    expect(failures.slice(0, 20)).toEqual([]);
    // The rule decides a share of every corpus (a left-to-right paragraph
    // with right-to-left text is laid out without it).
    expect(kept).toBeGreaterThan(count / 50);
    // The rule decides on the complete text, so it adds no dependence on seams.
    expect(seamDependent.rule).toBeLessThanOrEqual(seamDependent.main);
  }, 600_000);
});

describe('WORD_DASH_LINE_BREAKS across formatting seams', () => {
  it('breaks letters, digits and dashes the same way in every run partition', () => {
    const next = random(2545);
    const pick = <T>(values: readonly T[]): T => values[Math.floor(next() * values.length)]!;
    const failures: unknown[] = [];
    let checked = 0;
    for (let sample = 0; sample < Number(process.env.DASH_N ?? 1500); sample++) {
      let text = '';
      for (let i = 3 + Math.floor(next() * 14); i > 0; i--) text += pick(['a', 'a', 'b', '1', '-', '-', '\u2013', '\u2014', ' ']);
      text = text.trim() || '-';
      const parts: string[] = [];
      let current = '';
      for (const ch of text) {
        if (current && next() < 0.3) { parts.push(current); current = ''; }
        current += ch;
      }
      parts.push(current);
      const options = { widthPt: 30 + 10 * Math.floor(next() * 8), ...(next() < 0.5 ? { table: true } : {}) };
      // A word wider than the band is cut, which fails the check: that
      // paragraph has the layout without the rule, and is compared where
      // that layout does not depend on the partition itself.
      const overlong = (text.match(/[ab1]+[-\u2013\u2014]?/gu) ?? []).some(piece => piece.length * 10 > options.widthPt);
      const lines = (of: readonly string[], rule: boolean) => {
        withoutRule = !rule;
        try { return paragraphLayouts(parse(runs(of), options))[0]!.lines.map(lineText).join('|'); } finally { withoutRule = false; }
      };
      if (overlong && lines([text], false) !== lines(parts, false)) continue;
      checked++;
      const whole = lines([text], true);
      const split = lines(parts, true);
      if (whole !== split) failures.push({ parts, ...options, overlong, whole, split });
    }
    expect(failures.slice(0, 20)).toEqual([]);
    expect(checked).toBeGreaterThan(Number(process.env.DASH_N ?? 1500) / 2);
  }, 600_000);
});
