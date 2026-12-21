import { beforeAll, describe, expect, it } from 'vitest';
import { graphemeClusterOffsets, resolveWordKinsokuRules } from '@silurus/ooxml-core';
import {
  initParser, inkLeftPt, inkRightPt, paragraphLayouts, parse, runs, type Options,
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

  it.each<[string, number, string[], Options?]>([
    // The slice that does not fit moves down with what the line's last
    // break leaves of its unit, where that fits a line: the unit is not
    // measured from its start, which stays on the line.
    ['日本語¦:¦English', 90, ['日本', '語:English'], { eastAsia: 'zh-TW', paragraphProperties: NO_OVERFLOW }],
    ['日本語¦:¦Eng¦lish', 90, ['日本', '語:English'], { eastAsia: 'zh-TW', paragraphProperties: NO_OVERFLOW }],
    ['日本語¦:¦English', 90, ['日本', '語:English']],
    // One mark may run past the text extent, and only the mark that ends
    // its segment: marks cut into runs of their own do not hang one by one.
    ['hello¦…¦!¦!¦!¦world', 70, ['hello…!', '!!world']],
    ['hello¦…¦!¦!¦!¦world', 70, ['hello…!', '!!world'], { table: true }],
    ['hello¦…¦!¦!¦!', 70, ['hello', '…!!!']],
    // A glued leader is cut by width with its slices.
    ['“word”¦.¦.¦.¦next', 70, ['“word”.', '..next']],
    ['“word”¦.¦.¦.¦next', 70, ['“word”.', '..next'], { paragraphProperties: NO_OVERFLOW }],
  ])('lays %s out inside the band as in one run', (marked, widthPt, expected, extra = {}) => {
    const parts = marked.split('¦');
    const options = { widthPt, ...extra };
    expect(lines(parts, options)).toEqual({ text: expected, fits: true });
    expect(lines([parts.join('')], options)).toEqual({ text: expected, fits: true });
  });

  it.each<[string, number, string[], Options?]>([
    // A dictionary word wider than its line is cut where the width ends,
    // in whichever slice that falls: a slice that goes on with the word
    // takes the room the line has left.
    ['ป¦ระเทศไทย,cat', 40, ['ประเ', 'ทศไท', 'ย,ca', 't'], { table: true, eastAsia: 'ja-JP' }],
    ['ป¦ระเท¦ศไทย,cat', 40, ['ประเ', 'ทศไท', 'ย,ca', 't']],
    ['ป¦ร¦ะ¦เ¦ท¦ศ¦ไ¦ท¦ย¦,cat', 40, ['ประเ', 'ทศไท', 'ย,ca', 't']],
    ['ก ป¦ระเทศไทย', 40, ['ก ', 'ประเ', 'ทศไท', 'ย']],
    // A slice no part of which fits goes on with a dictionary word an
    // earlier slice begins on the line: the line ends at the dictionary
    // break before that word.
    ['ภาษ¦าภ¦าษา¦?¦2¦0¦24', 50, ['ภาษา', 'ภาษา?', '2024'], { table: true, eastAsia: 'ja-JP', paragraphProperties: NO_OVERFLOW }],
    ['.โรงพย¦าบาล漢字.,¦cat', 90, ['.โรง', 'พยาบาล漢', '字.,cat'], { eastAsia: 'zh-CN', paragraphProperties: NO_OVERFLOW }],
    // The rest of a slice led by a mark of the line's last character goes
    // on with the dictionary word.
    ['มหาว¦ิทยาลั¦ย', 60, ['มหาวิท', 'ยาลัย'], { eastAsia: 'ja-JP' }],
    // Leaders cut into slices move the character before them as one does.
    ['ศไทย¦.¦?(¦.', 50, ['ศไท', 'ย.?(.'], { table: true, eastAsia: 'zh-CN', paragraphProperties: NO_OVERFLOW }],
  ])('cuts the dictionary word of %s by width as in one run', (marked, widthPt, expected, extra = {}) => {
    const parts = marked.split('¦');
    const options = { widthPt, ...extra };
    expect(lines(parts, options)).toEqual({ text: expected, fits: true });
    expect(lines([parts.join('')], options)).toEqual({ text: expected, fits: true });
  });

  it('keeps a leader after CJK text past the line end rather than cutting the word it leads', () => {
    // With overflowPunct off the CJK character before a leader moves down
    // with it only where the two fit a line: `語:cat` does not, and `cat`
    // is not cut for it.
    for (const container of [{}, { table: true }]) {
      const options = { widthPt: 30, eastAsia: 'ja-JP', paragraphProperties: NO_OVERFLOW, ...container };
      for (const parts of [['日本語:cat'], ['日本語', ':', 'cat'], ['日本語:c', 'at']]) {
        expect(lines(parts, options).text).toEqual(['日本語:cat']);
      }
    }
  });

  it('keeps the slices of a glued leader that begins past the line end with it, as one run does', () => {
    // The leader `...next` begins where the band ends: one run keeps it
    // whole past the line end (no word is cut for a mark), and so do its
    // slices, instead of leading a line with a full stop and cutting `next`.
    for (const paragraphProperties of ['', NO_OVERFLOW]) {
      const options = { widthPt: 50, paragraphProperties };
      expect(lines(['“word”', '.', '.', '.', 'next'], options).text).toEqual(['“word”...next']);
      expect(lines(['“word”...next'], options).text).toEqual(['“word”...next']);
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
// fix, never raise them.
// Every case is also judged on its own: the layout of the runs shows no
// fault (faults) the layout of one run does not show. A larger run has a
// ceiling for those too (units of noBreakHyphen runs and of cluster marks
// wider than their line; each was no fault the line breaker did not show
// for the same runs before the pieces).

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
// Words as documents hold them, for narrow cells: dictionary words, Latin
// words and numbers, CJK words and the marks between them.
const PHRASES = ['ประเทศไทย', 'ภาษา', 'โรงพยาบาล', 'มหาวิทยาลัย', 'cat', 'Word', 'PDF', '2024', '日本語', '漢字', 'カタカナ',
  ',', '.', ':', '(', ')', '!', '?', '、', '。', ' ', ' ', ' '];
const LANGUAGES = [undefined, 'ja-JP', 'zh-CN', 'zh-TW', 'ko-KR'] as const;

function random(seed: number): () => number {
  let state = seed;
  return () => (state = (Math.imul(state, 1664525) + 1013904223) >>> 0) / 2 ** 32;
}

function generate(next: () => number, alphabet: readonly string[], rtlParagraph: boolean) {
  const pick = <T>(values: readonly T[]): T => values[Math.floor(next() * values.length)]!;
  const length = 3 + Math.floor(next() * (alphabet === PHRASES ? 6 : 12));
  let text = '';
  for (let index = 0; index < length; index += 1) text += pick(alphabet);
  text = text.replace(/^[\u200d\u200c\u0301\ufe0f\u3099 ]+/u, '').replace(/ +$/u, '') || '-';
  // The corpora without a dash of their own always hold one.
  if (alphabet !== LATIN && alphabet !== CJK && alphabet !== THAI && alphabet !== PHRASES && !/[-\u2013\u2014]/u.test(text)) {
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

/** One layout of a random case: where its lines end in the source, and
 * what it shows that a reader would call a fault (the corpora hold units
 * wider than their line, so none of these is zero over a corpus): ink past
 * the band by more than the one mark overflowPunct lets hang, a line edge
 * the paragraph's kinsoku tables forbid, and a Latin word or number cut
 * between two lines. */
function laid(testCase: ReturnType<typeof generate>, parts: readonly string[]): {
  ends: number[]; faults: Record<typeof FAULTS[number], boolean>;
} {
  const paragraph = paragraphLayouts(parse(runs(parts, '', COLOUR), testCase.options))[0];
  const rows = paragraph?.lines ?? [];
  const hang = testCase.overflowPunct ? 10 : 0;
  const faults = {
    overflow: rows.some((line) => inkRightPt(line) > paragraph!.flowBounds.widthPt + hang + 1e-6 || inkLeftPt(line) < -hang - 1e-6),
    forbidden: false,
    cut: false,
  };
  const ends = rows.map((line) => line.range.end);
  // Line edges are read in the source, so right-to-left text is judged too.
  const source = parts.join('');
  const rules = resolveWordKinsokuRules(testCase.tables);
  const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  const base = (cluster: string) => cluster.codePointAt(0)!;
  for (let index = 0; index + 1 < rows.length; index += 1) {
    const head = source.slice(rows[index]!.range.start, rows[index]!.range.end);
    const following = source.slice(rows[index + 1]!.range.start, rows[index + 1]!.range.end);
    const end = [...graphemes.segment(head.replace(/ +$/u, ''))].at(-1)?.segment;
    const lead = [...graphemes.segment(following)][0]?.segment;
    if (end === undefined || lead === undefined) continue;
    const spaced = head.endsWith(' ');
    if (!spaced && /^[A-Za-z0-9]/u.test(lead) && /^[A-Za-z0-9]/u.test(end)) faults.cut = true;
    if (!testCase.kinsokuOff && (spaced
      ? rules.spacedLineStartForbidden!.has(base(lead)) || rules.spacedLineEndForbidden!.has(base(end))
      : rules.lineStartForbidden.has(base(lead)) || rules.lineEndForbidden.has(base(end)))) faults.forbidden = true;
  }
  return { ends, faults };
}

/** Cases per corpus: 150 by default, SEAM_PARITY_CASES for a larger run. */
const CASES = Number(process.env.SEAM_PARITY_CASES ?? 150);

describe('random text cut into runs', () => {
  it.each<[string, readonly string[], boolean, boolean, number, number, number]>([
    // name, alphabet, right-to-left paragraph, whether settled cases are
    // exact at every size (they are at the default size in every corpus),
    // then the ceilings of all seam-dependent cases: of the 150 default
    // cases, and per thousand of a run of any other size (measured on 6000;
    // 17 to 163 per thousand before the pieces), and per thousand of the
    // cases whose runs show a fault one run does not (none of the 150).
    ['words', WORDS, false, true, 1, 1, 0],
    ['latin', LATIN, false, true, 3, 14, 2],
    ['cjk', CJK, false, false, 0, 5, 1],
    ['mixed', MIXED, false, true, 1, 9, 1],
    ['thai', THAI, false, false, 0, 12, 0],
    ['bidirectional', BIDI, false, false, 0, 3, 1],
    ['right-to-left', BIDI, true, false, 0, 3, 1],
    // (The one cluster case, 4361 of 6000: marks in a run of their own after
    // a dash that a custom table keeps from a line end, in a cell three
    // characters wide. The marks have an advance only in this probe font,
    // and stay with their base past the band, where one run cuts before it.)
    ['cluster', CLUSTERS, false, false, 2, 12, 1],
    // (Dictionary words, Latin words, numbers, CJK and marks in narrow cells.
    // One case of 6000, 508, is worse than one run and than the seams were
    // before: two marks in a slice of their own before a dictionary word,
    // the second of which one run lets hang and the slice moves down.)
    ['phrases', PHRASES, false, false, 0, 9, 2],
  ])('bounds the run-split dependence of %s text, adds no fault to a case and never cuts a grapheme cluster', (
    name, alphabet, rtl, settledExact, ceiling, perThousand, worsePerThousand,
  ) => {
    const next = random(2545);
    let dependent = 0;
    let settledDependent = 0;
    const clusterCuts: string[] = [];
    const worse: string[] = [];
    const counts = { whole: { overflow: 0, forbidden: 0, cut: 0 }, split: { overflow: 0, forbidden: 0, cut: 0 } };
    for (let index = 0; index < CASES; index += 1) {
      const testCase = generate(next, alphabet, rtl);
      const { text, parts, options } = testCase;
      const whole = laid(testCase, [text]);
      const split = laid(testCase, parts);
      for (const fault of FAULTS) {
        if (whole.faults[fault]) counts.whole[fault] += 1;
        if (split.faults[fault]) counts.split[fault] += 1;
      }
      const added = FAULTS.filter((fault) => split.faults[fault] && !whole.faults[fault]);
      if (added.length > 0) worse.push(`${index} ${JSON.stringify(parts)} ${added.join()}`);
      if (whole.ends.join() !== split.ends.join()) {
        dependent += 1;
        const settled = !/[\u00a0\u2011]/u.test(text)
          && text.split(' ').every((unit) => [...unit].length * 10 <= options.widthPt!);
        if (settled) settledDependent += 1;
      }
      // (A line ends after a U+0020 whatever follows it, a mark or joiner
      // that extends the space included.)
      const boundaries = new Set([0, ...graphemeClusterOffsets(text), text.length]);
      for (const end of [...whole.ends, ...split.ends]) {
        if (!boundaries.has(end) && text[end - 1] !== ' ') clusterCuts.push(`${JSON.stringify(parts)} at ${end}`);
      }
    }
    // A larger run reports its counts (vitest --disableConsoleIntercept).
    if (process.env.SEAM_PARITY_CASES) {
      console.info(`${name}: ${dependent} of ${CASES} seam-dependent, ${settledDependent} settled; one run ${
        JSON.stringify(counts.whole)}, runs ${JSON.stringify(counts.split)}; runs add a fault in ${worse.length}${
        worse.map((line) => `\n  ${line}`).join('')}`);
    }
    expect(clusterCuts).toEqual([]);
    if (CASES === 150) expect(worse).toEqual([]);
    else expect(worse.length).toBeLessThanOrEqual(Math.ceil(CASES * worsePerThousand / 1000));
    if (CASES === 150 || settledExact) expect(settledDependent).toBe(0);
    expect(dependent).toBeLessThanOrEqual(CASES === 150 ? ceiling : Math.ceil(CASES * perThousand / 1000));
  }, 600_000);
});
