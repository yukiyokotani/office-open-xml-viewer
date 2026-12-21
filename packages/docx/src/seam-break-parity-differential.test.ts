import { beforeAll, describe, expect, it } from 'vitest';
import { graphemeClusterOffsets, resolveWordKinsokuRules } from '@silurus/ooxml-core';
import {
  initParser, inkLeftPt, inkRightPt, lineText, paragraphLayouts, parse, runs, type Options,
} from './test-support/one-paragraph-layout.test-support.js';

// FORMATTING_SEAM_NO_BREAK: the lines of a paragraph are a function of its
// text and metrics, not of how the text is cut into runs. Every case lays
// one text out twice (as one run, and cut into runs that differ only in
// colour, which changes no metric and no paragraph class) and compares the
// source ranges of the lines; bidirectional text is reordered by segment,
// so the visual text of a line is not compared.

beforeAll(initParser);

const COLOUR = '<w:color w:val="C00000"/>';

function lineEnds(parts: readonly string[], options: Options): number[] {
  const paragraph = paragraphLayouts(parse(runs(parts, '', COLOUR), options))[0];
  return (paragraph?.lines ?? []).map((line) => line.range.end);
}

/** The source text of each line, and whether every line's ink is inside the band. */
function lines(parts: readonly string[], options: Options): { text: string[]; fits: boolean } {
  const paragraph = paragraphLayouts(parse(runs(parts, '', COLOUR), options))[0]!;
  const source = parts.join('');
  return {
    text: paragraph.lines.map((line) => source.slice(line.range.start, line.range.end)),
    fits: paragraph.lines.every((line) => inkRightPt(line) <= paragraph.flowBounds.widthPt + 1e-6),
  };
}

const NO_OVERFLOW = '<w:overflowPunct w:val="0"/>';

describe('a formatting seam breaks as the same position inside one run', () => {
  it.each<[string, number, Options?]>([
    // A solidus, a full stop and a hyphen pair hold no opportunity.
    ['aaaa--bbbb cc/¦dd', 80],
    ['aaaa bbb.¦cc', 80],
    ['aaaa bb-¦-cc', 80],
    ['aaaaaa¦bbbbbb cc', 80],
    // An opening bracket does not end a line, a closing one does not begin one.
    ['aaaaaa b(¦n', 80],
    ['xxxx aaaaa¦)b', 90],
    ['1a-¦(a)', 40],
    // The authored hyphen opportunity of the complete text stays.
    ['aaaaaa-¦bbbbbb', 80],
    ['aaaaa¦a-bbbbbb', 80],
    // CJK text breaks between its characters, under the kinsoku tables.
    ['漢漢漢漢漢漢¦漢漢漢', 70],
    ['漢漢漢漢漢漢漢¦、漢', 70],
    ['漢漢漢漢漢漢（¦漢漢', 70],
    ['漢漢漢漢漢漢漢¦　漢', 70],
    ['漢漢漢aaa¦aaa漢漢', 70],
    // Thai text breaks at the dictionary boundaries of the whole word.
    ['ภาษาไทย¦ภาษา¦ไทยภาษาไทย', 80],
    ['ภาษาไ¦ทยภาษาไทยภาษาไทย', 80],
    // A table cell and an AutoFit table take the same lines.
    ['aaaa--bbbb cc/¦dd', 80, { table: true }],
    ['aaaa--bbbb cc/¦dd', 80, { table: true, autoFit: true }],
  ])('breaks %s text at the same places however it is cut into runs', (marked, widthPt, extra = {}) => {
    const parts = marked.split('¦');
    const options = { widthPt, ...extra };
    expect(lineEnds(parts, options)).toEqual(lineEnds([parts.join('')], options));
  });

  it('still breaks at a seam where the complete text has an opportunity', () => {
    // After the authored hyphen, and after the space that ends a run.
    expect(lineEnds(['aaaaaa-', 'bbbbbb'], { widthPt: 80 })).toEqual([7, 13]);
    expect(lineEnds(['aaaaaa ', 'bbbbbb'], { widthPt: 80 })).toEqual([7, 13]);
    // And not where it has none.
    expect(lineEnds(['aaaa bbb/', 'cccc'], { widthPt: 80 })).toEqual([5, 13]);
  });
});

describe('a unit wider than its line', () => {
  it.each<[string, Options]>([
    ['paragraph', {}],
    ['paragraph with kinsoku off', { paragraphProperties: `${NO_OVERFLOW}<w:kinsoku w:val="0"/>` }],
    ['fixed table cell', { table: true }],
  ])('ends the line where a glued member is cut, in a %s', (_name, extra) => {
    // The line ends at the cut: its end is not retracted for the rest
    // afterwards, which would move the bracket down and cut `kg`.
    const options = { widthPt: 40, paragraphProperties: NO_OVERFLOW, ...extra };
    for (const [head, tail] of [['hello abc(\u2014 kg', ''], ['hello a', 'bc(\u2014 kg'], ['hello abc(', '\u2014 kg'], ['hello abc(\u2014 k', 'g']]) {
      expect(lines(tail ? [head!, tail] : [head!], options)).toEqual({ text: ['hell', 'o ', 'abc(', '\u2014 kg'], fits: true });
    }
    expect(lines(['hello abc(\u2014 x\u2013'], options)).toEqual({ text: ['hell', 'o ', 'abc(', '\u2014 x\u2013'], fits: true });
  });

  it.each<[string, number, string[]]>([
    // A dictionary word that fills the line and the mark after it: with
    // overflowPunct off the mark does not stay past the line end. It is
    // joined across a font slot, so the line's end moves down with it.
    ['ประเท¦ศไทย,', 90, ['ประเทศไท', 'ย,']],
    ['มหาวิทยา¦ลัย,', 110, ['มหาวิทยาลั', 'ย,']],
    ['โรงพยา¦บาล,', 90, ['โรงพยาบา', 'ล,']],
    ['ก ประเท¦ศไทย,', 90, ['ก ', 'ประเทศไท', 'ย,']],
    ['ประเท¦ศไทย¦)', 90, ['ประเทศไท', 'ย)']],
    // The formatting slice of a Latin piece breaks by width, as the one
    // segment of a single run does.
    ['abcdefghi¦,', 90, ['abcdefghi', ',']],
  ])('keeps %s inside the band with overflowPunct off, however it is cut into runs', (marked, widthPt, expected) => {
    const parts = marked.split('¦');
    for (const container of [{}, { table: true }]) {
      const options = { widthPt, paragraphProperties: NO_OVERFLOW, ...container };
      expect(lines(parts, options)).toEqual({ text: expected, fits: true });
      expect(lines([parts.join('')], options)).toEqual({ text: expected, fits: true });
    }
  });

  it('breaks a formatting slice led by a forbidden character by width where the paragraph lets punctuation overflow', () => {
    // `-` and `a` may not begin a line by the custom table; the unit is
    // wider than the line and one run cuts it there all the same.
    const options = { widthPt: 40, eastAsia: 'zh-TW', settings: '<w:noLineBreaksBefore w:lang="zh-TW" w:val="\u2014-a"/>' };
    const expected = { text: ['\u2013 ', '1a)-', '%(ab', '-a'], fits: true };
    expect(lines(['\u2013 1a)-%(ab-a'], options)).toEqual(expected);
    expect(lines(['\u2013 1a)-%(a', 'b', '-a'], options)).toEqual(expected);
  });
});

// Seeded random text. The pieces remove the seam-only opportunities, so
// text whose every U+0020-delimited unit fits its line, without glue
// characters, breaks identically (`settled`, exact for the Latin and mixed corpora).
// What is left elsewhere are paths that place a joined unit member by
// member: an overlong unit cut by the emergency split, a unit glued across
// spaces by U+00A0 or a noBreakHyphen, slot seams beside a formatting seam,
// cluster marks in a run of their own. Each corpus has a ceiling for those
// rather than zero. The ceilings are the measured counts: lower them with a
// fix, never raise them. A larger run also reports what each layout shows
// that a reader would call a fault (faults), for one run and for runs.

const WORDS = ['a', 'a', 'b', '1', '-', '-', '\u2013', '\u2014', ' '];
const LATIN = ['a', 'a', 'b', 'n', '1', '2', '-', '-', '\u2013', '\u2014', ' ', ' ', ')', '(', '/', '>', '<', '_', ',', '.',
  ':', '"', '\u00a0', '\u2011', '\u201c', '\u201d', '\u2026', '%', '$'];
const CJK = ['a', '1', ' ', '\u6f22', '\u5b57', '\u6f22', '\u5b57', '\u3041', '\u30fc', '\u3001', '\u3002', '\u300c', '\u300d',
  '\uff08', '\uff09', '\u{20BB7}', '\u2014', '\u2026', '\u3000', '\uff01', '\u30a2', '\uac00'];
const MIXED = ['a', 'a', 'b', 'n', '1', '2', '-', '-', '-', '-', '\u2013', '\u2013', '\u2014', '\u2014', ' ', ' ',
  ')', '(', '/', '>', '<', '_', ',', '.', ':', '"', '\u05d0', '\u6f22', '\u5b57', '\u3041', '\u30fc',
  '\u3001', '\u3002', '\u300c', '\u300d', '\uff08', '\uff09', '\u{20BB7}', '\u200d', '\u0301', '\u00a0', '\u2011'];
const THAI = ['a', '1', ' ', '\u0e01', '\u0e32', '\u0e23', '\u0e44', '\u0e17', '\u0e22', '\u0e04', '\u0e19', '\u0e14',
  '\u0e35', '\u0e21', '\u0e48', '\u0e2d', '\u0e07', '\u6f22', ',', '-'];
const BIDI = ['a', 'b', 'n', '1', '-', '-', '\u2013', '\u2014', ' ', ' ', ' ', ' ', '\u05d0', '\u05d0', '\u05d0', '\u05d0',
  '\u6f22', '\u{20BB7}', '\u30fc', ')', '(', '/', '"'];
const CLUSTERS = ['a', '1', '-', '-', '\u2013', '\u2014', '\u2014', '\u5b57', '\u6f22', '\u3041', ' ',
  '\u200d', '\u200d', '\u200c', '\u0301', '\u0301', '\ufe0f', '\u3099', '\u{1F469}', '\u{1F1EF}'];
const LANGUAGES = [undefined, 'ja-JP', 'zh-CN', 'zh-TW', 'ko-KR'] as const;

function random(seed: number): () => number {
  let state = seed;
  return () => (state = (Math.imul(state, 1664525) + 1013904223) >>> 0) / 2 ** 32;
}

function generate(next: () => number, alphabet: readonly string[], rtlParagraph: boolean) {
  const pick = <T>(values: readonly T[]): T => values[Math.floor(next() * values.length)]!;
  const length = 3 + Math.floor(next() * 12);
  let text = '';
  for (let index = 0; index < length; index += 1) text += pick(alphabet);
  text = text.replace(/^[\u200d\u200c\u0301\ufe0f\u3099 ]+/u, '').replace(/ +$/u, '') || '-';
  // The corpora without a dash of their own always hold one.
  if (alphabet !== LATIN && alphabet !== CJK && alphabet !== THAI && !/[-\u2013\u2014]/u.test(text)) {
    text += pick(['-', '--', '\u2013', '\u2014']) + pick(['a', '\u6f22', ')', '1']);
  }
  const parts: string[] = [];
  let current = '';
  for (const character of text) {
    if (current && next() < 0.3) { parts.push(current); current = ''; }
    current += character;
  }
  parts.push(current);
  const eastAsia = pick(LANGUAGES);
  const kinsokuOff = next() < 0.1;
  const overflowPunct = next() < 0.5;
  const language = eastAsia ?? 'ja-JP';
  const custom = next() < 0.15
    ? (next() < 0.5 ? { after: pick(['-', '\u2013\u2014-', '\u2014']) } : { before: pick(['-', '\u2013', '\u2014-a']) })
    : undefined;
  const container = next();
  const options: Options = {
    widthPt: 30 + 10 * Math.floor(next() * 8),
    ...(eastAsia ? { eastAsia } : {}),
    ...(container < 0.45 ? { table: true } : container < 0.6 ? { table: true, autoFit: true } : {}),
    paragraphProperties: `${rtlParagraph ? '<w:bidi/>' : ''}${kinsokuOff ? '<w:kinsoku w:val="0"/>' : ''}${
      overflowPunct ? '' : '<w:overflowPunct w:val="0"/>'}`,
    ...(custom ? { settings: 'after' in custom
      ? `<w:noLineBreaksAfter w:lang="${language}" w:val="${custom.after}"/>`
      : `<w:noLineBreaksBefore w:lang="${language}" w:val="${custom.before}"/>` } : {}),
  };
  return { text, parts, options, kinsokuOff, overflowPunct, rtlParagraph,
    tables: {
      eastAsiaLanguage: eastAsia,
      ...(custom?.after !== undefined ? { noLineBreaksAfter: [{ lang: language, val: custom.after }] } : {}),
      ...(custom?.before !== undefined ? { noLineBreaksBefore: [{ lang: language, val: custom.before }] } : {}),
    } };
}

const FAULTS = ['overflow', 'forbidden', 'cut'] as const;

/** What a layout of a random case shows that a reader would call a fault,
 * counted for a larger run (the corpora hold units wider than their line,
 * so none of these is zero): ink past the band by more than the one mark
 * overflowPunct lets hang, a line edge the paragraph's kinsoku tables
 * forbid, and a Latin word or number cut between two lines. */
function faults(testCase: ReturnType<typeof generate>, parts: readonly string[]): Record<typeof FAULTS[number], boolean> {
  const paragraph = paragraphLayouts(parse(runs(parts, '', COLOUR), testCase.options))[0];
  const laid = paragraph?.lines ?? [];
  const hang = testCase.overflowPunct ? 10 : 0;
  const found = {
    overflow: laid.some((line) => inkRightPt(line) > paragraph!.flowBounds.widthPt + hang + 1e-6 || inkLeftPt(line) < -hang - 1e-6),
    forbidden: false,
    cut: false,
  };
  // (A line's text is in visual order: with right-to-left text its ends are not the source's.)
  if (testCase.rtlParagraph) return found;
  const rules = resolveWordKinsokuRules(testCase.tables);
  const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  const base = (cluster: string) => cluster.codePointAt(0)!;
  for (let index = 0; index + 1 < laid.length; index += 1) {
    const head = lineText(laid[index]!);
    const following = lineText(laid[index + 1]!);
    if (/\u05d0/u.test(head + following)) continue;
    const end = [...graphemes.segment(head.replace(/ +$/u, ''))].at(-1)?.segment;
    const lead = [...graphemes.segment(following)][0]?.segment;
    if (end === undefined || lead === undefined) continue;
    const spaced = head.endsWith(' ');
    if (!spaced && /^[a-z0-9]/u.test(lead) && /^[a-z0-9]/u.test(end)) found.cut = true;
    if (!testCase.kinsokuOff && (spaced
      ? rules.spacedLineStartForbidden!.has(base(lead)) || rules.spacedLineEndForbidden!.has(base(end))
      : rules.lineStartForbidden.has(base(lead)) || rules.lineEndForbidden.has(base(end)))) found.forbidden = true;
  }
  return found;
}

/** Cases per corpus: 150 by default, SEAM_PARITY_CASES for a larger run. */
const CASES = Number(process.env.SEAM_PARITY_CASES ?? 150);

describe('random text cut into runs', () => {
  it.each<[string, readonly string[], boolean, boolean, number, number]>([
    // name, alphabet, right-to-left paragraph, whether settled cases are
    // exact at every size (they are at the default size in every corpus),
    // then the ceilings of all seam-dependent cases: of the 150 default
    // cases, and per thousand of a run of any other size (measured on 6000;
    // 17 to 163 per thousand before the pieces).
    ['words', WORDS, false, true, 1, 1],
    ['latin', LATIN, false, true, 4, 21],
    ['cjk', CJK, false, false, 0, 5],
    ['mixed', MIXED, false, true, 1, 12],
    ['thai', THAI, false, false, 8, 58],
    ['bidirectional', BIDI, false, false, 0, 4],
    ['right-to-left', BIDI, true, false, 0, 4],
    ['cluster', CLUSTERS, false, false, 2, 12],
  ])('bounds the run-split dependence of %s text and never cuts a grapheme cluster', (name, alphabet, rtl, settledExact, ceiling, perThousand) => {
    const next = random(2545);
    let dependent = 0;
    let settledDependent = 0;
    const clusterCuts: string[] = [];
    const counts = { whole: { overflow: 0, forbidden: 0, cut: 0 }, split: { overflow: 0, forbidden: 0, cut: 0 } };
    for (let index = 0; index < CASES; index += 1) {
      const testCase = generate(next, alphabet, rtl);
      const { text, parts, options } = testCase;
      if (process.env.SEAM_PARITY_CASES) {
        for (const [form, of] of [['whole', [text]], ['split', parts]] as const) {
          const found = faults(testCase, of);
          for (const fault of FAULTS) if (found[fault]) counts[form][fault] += 1;
        }
      }
      const whole = lineEnds([text], options);
      const split = lineEnds(parts, options);
      if (whole.join() !== split.join()) {
        dependent += 1;
        const settled = !/[\u00a0\u2011]/u.test(text)
          && text.split(' ').every((unit) => [...unit].length * 10 <= options.widthPt!);
        if (settled) settledDependent += 1;
      }
      // (A line ends after a U+0020 whatever follows it, a mark or joiner
      // that extends the space included.)
      const boundaries = new Set([0, ...graphemeClusterOffsets(text), text.length]);
      for (const end of [...whole, ...split]) {
        if (!boundaries.has(end) && text[end - 1] !== ' ') clusterCuts.push(`${JSON.stringify(parts)} at ${end}`);
      }
    }
    // A larger run reports its counts (vitest --disableConsoleIntercept).
    if (process.env.SEAM_PARITY_CASES) {
      console.info(`${name}: ${dependent} of ${CASES} seam-dependent, ${settledDependent} settled; one run ${
        JSON.stringify(counts.whole)}, runs ${JSON.stringify(counts.split)}`);
    }
    expect(clusterCuts).toEqual([]);
    if (CASES === 150 || settledExact) expect(settledDependent).toBe(0);
    expect(dependent).toBeLessThanOrEqual(CASES === 150 ? ceiling : Math.ceil(CASES * perThousand / 1000));
  }, 600_000);
});
