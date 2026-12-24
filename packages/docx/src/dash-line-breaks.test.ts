import { beforeAll, describe, expect, it } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { measureParagraphIntrinsicWidths } from './layout/intrinsic-width.js';
import { compatProfile } from './test-support/compat-environment.test-support.js';
import {
  canvas, initParser, inkRightPt, lineText, paragraphLayouts, parse, r, runs, type Options,
} from './test-support/one-paragraph-layout.test-support.js';
import type { ParagraphLayoutContext } from './layout-context.js';
import { resolveWordKinsokuRules } from '@silurus/ooxml-core';
import type { DocParagraph } from './types.js';
import type { LineLayout } from './layout/types.js';

// WORD_DASH_LINE_BREAKS through the parser and the production layout. Every
// scalar is 0.5 em wide (10 pt at the 20 pt size below), so a 100 pt band
// holds exactly ten characters and a line's text shows where it broke.

beforeAll(initParser);

/** The body text of the first paragraph, its line ends marked `|`. */
function wrapped(content: string, options?: Options): string {
  return paragraphLayouts(parse(content, options))[0]!.lines.map(lineText).join('|');
}

/** Lead word `z…` (k letters) and a space, then the token, then ` nn`. */
const lead = (k: number, token: string) => `${'z'.repeat(k)} ${token} nn`;

const COLOUR = '<w:color w:val="C00000"/>';
const BOLD = '<w:b/>';
/** Partitions of `text`: one run, each two-way split and each character
 * alone. */
function partitions(text: string): string[][] {
  const chars = [...text];
  const result = [[text], chars];
  for (let i = 1; i < chars.length; i++) result.push([chars.slice(0, i).join(''), chars.slice(i).join('')]);
  return result;
}
describe('WORD_DASH_LINE_BREAKS', () => {
  it.each([
    // Between letters: after any dash of the run, never before the first.
    [1, 'aaaa--bbbb', 'z aaaa--|bbbb nn'],
    [4, 'aaaa--bbbb', 'zzzz aaaa-|-bbbb nn'],
    [3, 'aaaa---bbbb', 'zzz aaaa--|-bbbb nn'],
    [5, 'aaaa---bbbb', 'zzzzz |aaaa---|bbbb nn'],
    [1, 'a------------b', 'z a-------|-----b nn'],
    // Digits on either side.
    [4, '10--20', 'zzzz 10--|20 nn'],
    [6, '10--20', 'zzzzzz 10-|-20 nn'],
    [5, '5--abc', 'zzzzz 5--|abc nn'],
    [4, 'abc--5', 'zzzz abc--|5 nn'],
    // Word-initial.
    [3, '--option', 'zzz --|option nn'],
    [1, '-12345678', 'z -|12345678 |nn'],
    [1, '-abcdefgh', 'z -|abcdefgh |nn'],
    // Symbols.
    [2, 'aaaa->bbbb', 'zz aaaa-|>bbbb nn'],
    [1, 'aaaa<--bbbb', 'z aaaa<--|bbbb nn'],
    [1, 'xn--abcdefgh', 'z xn--|abcdefgh |nn'],
    // Standalone runs fill the line.
    [2, '-'.repeat(20), `zz -------|----------|--- nn`],
    [3, '\u2013'.repeat(12), `zzz ${'\u2013'.repeat(6)}|${'\u2013'.repeat(6)} nn`],
    [3, '\u2014'.repeat(12), `zzz ${'\u2014'.repeat(6)}|${'\u2014'.repeat(6)} nn`],
    [1, `Name:${'\u2014'.repeat(10)}`, `z Name:\u2014\u2014\u2014|${'\u2014'.repeat(7)} nn`],
    [1, `Name:${'-'.repeat(10)}`, `z Name:---|------- nn`],
    // En and em dashes between letters.
    [1, 'aaaa\u2013\u2013bbbb', 'z aaaa\u2013\u2013|bbbb nn'],
    [4, 'aaaa\u2013\u2013bbbb', 'zzzz aaaa\u2013|\u2013bbbb nn'],
    [1, 'aaaa\u2014bbbb', 'z aaaa\u2014|bbbb nn'],
    // Never before a dash after a letter: the token moves whole, whatever
    // font slot the dash takes.
    [5, 'aaaa-bbbb', 'zzzzz |aaaa-bbbb |nn'],
    [5, 'aaaa\u2014bbbb', 'zzzzz |aaaa\u2014bbbb |nn'],
    [5, 'aaaa\u2013bbbb', 'zzzzz |aaaa\u2013bbbb |nn'],
    // UAX #14 keeps the classes it forbids a break before, and LB21a.
    [1, 'aaaa-)bbb', 'z |aaaa-)bbb |nn'],
    [1, 'aaaa-\u201dbbb', 'z |aaaa-\u201dbbb |nn'],
    // (The number is drawn left of the Hebrew word: visual order.)
    [4, '\u05d0\u05d1\u05d2\u05d3-1', 'zzzz |1\u05d0\u05d1\u05d2\u05d3- nn'],
    [4, '\u05d0\u05d1\u05d2\u05d3-\u05d4\u05d5', 'zzzz \u05d0\u05d1\u05d2\u05d3-|\u05d4\u05d5 nn'],
    // Unchanged.
    [1, 'aaaa-1bbbb', 'z aaaa-|1bbbb nn'],
    [3, '_'.repeat(12), `zzz |${'_'.repeat(10)}|__ nn`],
    [3, '='.repeat(12), `zzz |${'='.repeat(10)}|== nn`],
    [1, 'label_____', 'z |label_____ |nn'],
    [1, 'aaaa \u2013 bbbb', 'z aaaa \u2013 |bbbb nn'],
  ])('lead %i + %s', (k, token, expected) => {
    const text = lead(k, token);
    expect(wrapped(r(text))).toBe(expected);
    // The same break however the token is cut into runs: at seams that differ
    // in paint alone (one text) and at bold ones (segment boundaries).
    for (const alternate of [COLOUR, BOLD]) for (const parts of partitions(token)) {
      // (Each line's characters sorted: bidi reorders Hebrew letters in runs of their own.)
      const sorted = (lines: string) => lines.split('|').map(line => [...line].sort().join('')).join('|');
      expect(sorted(wrapped(r(`${'z'.repeat(k)} `) + runs(parts, '', alternate) + r(' nn'))), `${alternate} ${parts.join('|')}`)
        .toBe(sorted(expected));
    }
  });

  it.each([
    // Before an em dash or after it, as each piece fits.
    [5, 'aaaa\u2014bbbb', 'zzzzz aaaa|\u2014bbbb nn'],
    [4, 'aaaa\u2014bbbb', 'zzzz aaaa\u2014|bbbb nn'],
    [5, 'aaaa\u2014(bbb)', 'zzzzz aaaa|\u2014(bbb) nn'],
    // Never between two dashes of a run.
    [4, 'aaaa\u2014\u2014bbbb', 'zzzz aaaa|\u2014\u2014bbbb nn'],
    [4, 'aaaa\u2013\u2013bbbb', 'zzzz |aaaa\u2013\u2013bbbb |nn'],
    [4, 'aaaa--bbbb', 'zzzz |aaaa--bbbb |nn'],
    [6, '-'.repeat(8), `zzzzzz |${'-'.repeat(8)} |nn`],
    [6, '\u2014'.repeat(8), `zzzzzz |${'\u2014'.repeat(8)} |nn`],
    // Only after the other two.
    [5, 'aaaa-bbbb', 'zzzzz |aaaa-bbbb |nn'],
    [5, 'aaaa\u2013bbbb', 'zzzzz |aaaa\u2013bbbb |nn'],
    [3, 'aaaa--bbbb', 'zzz aaaa--|bbbb nn'],
  ])('leaves the text of an OpenDocument file to UAX #14: lead %i + %s', (k, token, expected) => {
    // In one run, and with the dashes in a run of the text on either side.
    const [, head, dashes, tail] = /^(\w*)([-\u2013\u2014]+)(.*)$/u.exec(token)!;
    for (const alternate of [COLOUR, BOLD]) for (const parts of [[token], [head!, dashes! + tail!], [head! + dashes!, tail!]]) {
      const document = parse(r(`${'z'.repeat(k)} `) + runs(parts, '', alternate) + r(' nn'), { compatibilityMode: null });
      document.settings = { ...document.settings, __plainTableRowPagination: true } as typeof document.settings;
      expect(paragraphLayouts(document)[0]!.lines.map(lineText).join('|'), `${alternate} ${parts.join('|')}`).toBe(expected);
    }
  });

  it('breaks the same way inside an internal hyperlink', () => {
    const link = (content: string) => `<w:hyperlink w:anchor="Target">${content}</w:hyperlink>`;
    expect(wrapped(r('z ') + link(r('aaaa--bbbb')) + r(' nn'))).toBe('z aaaa--|bbbb nn');
    expect(wrapped(r('z ') + link(r('-abcdefgh')) + r(' nn'))).toBe('z -|abcdefgh |nn');
    expect(wrapped(r('z ') + link(r('Name:') + r('-'.repeat(10), '<w:b/>')) + r(' nn')))
      .toBe('z Name:---|------- nn');
    expect(wrapped(r('zzzzz ') + link(r('aaaa') + r('\u2014bbbb', '<w:b/>')) + r(' nn')))
      .toBe('zzzzz |aaaa\u2014bbbb |nn');
  });

  it('keeps authored no-break hyphens, fitText and ruby whole', () => {
    expect(wrapped(r(lead(1, 'aaaa\u2011\u2011bbbb')))).toBe('z |aaaa--bbbb |nn');
    // A noBreakHyphen beside an ordinary hyphen: the ordinary one still breaks.
    expect(wrapped(r(lead(1, 'aaaa\u2011-bbbb')))).toBe('z aaaa--|bbbb nn');
    expect(wrapped(r('zzzz ') + r('aa--bb', '<w:fitText w:val="1200" w:id="7"/>') + r(' nn'))).toBe('zzzz |aa--bb nn');
    const ruby = `<w:r><w:ruby><w:rubyPr><w:hps w:val="10"/><w:hpsRaise w:val="10"/><w:hpsBaseText w:val="20"/></w:rubyPr><w:rt>${r('x')}</w:rt><w:rubyBase>${r('aaaa--bb')}</w:rubyBase></w:ruby></w:r>`;
    expect(wrapped(r('zzz ') + ruby + r(' nn'))).toBe('zzz |aaaa--bb |nn');
  });

  it('lets the kinsoku tables veto a dash leading or ending a line, whatever the run seams', () => {
    const custom = '<w:noLineBreaksBefore w:lang="ja-JP" w:val="\u2013"/>';
    const options = { eastAsia: 'ja-JP', settings: custom };
    const token = 'aaaa\u2013\u2013bbbb';
    // Word's Japanese table lets an en dash begin a line.
    expect(wrapped(r(lead(4, token)), { eastAsia: 'ja-JP' })).toBe('zzzz aaaa\u2013|\u2013bbbb nn');
    for (const parts of partitions(token)) {
      expect(wrapped(r('zzzz ') + runs(parts) + r(' nn'), options), parts.join('|'))
        .toBe('zzzz |aaaa\u2013\u2013bbbb |nn');
    }
    // A table that forbids the dash at a line end keeps it with what follows.
    const end = { eastAsia: 'zh-CN', settings: '<w:noLineBreaksAfter w:lang="zh-CN" w:val="-"/>' };
    expect(wrapped(r(lead(1, 'aaaa--bbbb')), end)).toBe('z |aaaa--bbbb |nn');
    // Supplementary-plane Han beside the dashes is CJK text for the tables.
    const han = '\u{20BB7}\u{20BB7}\u2013\u2013\u{20BB7}\u{20BB7}';
    for (const parts of partitions(han)) {
      const lines = wrapped(r('zzzzz ') + runs(parts) + r(' nn'), options).split('|');
      for (const line of lines) expect(line.startsWith('\u2013'), parts.join('|')).toBe(false);
    }
    // Under the Japanese default table a Han character may precede an em dash line start.
    expect(wrapped(r(`zzzzzzz \u6f22\u6f22\u2014\u2014`), { eastAsia: 'ja-JP' })).toBe('zzzzzzz \u6f22\u6f22|\u2014\u2014');
  });

  it('never lets a formatting seam push ink past a fixed table cell', () => {
    // The right edge of the last cluster of each line, in the cell's frame.
    const inkRight = (line: LineLayout) => Math.max(0, ...line.placements.flatMap(p => p.kind === 'text'
      ? p.clusters.map(c => p.origin.xPt + c.offset.xPt + c.advancePt) : []));
    const cases: [string[], number, Options][] = [
      [['aaaa', '-bbb'], 60, {}], [['aaaa-', '-bbb'], 60, {}], [['aaaa', '\u2014', 'bbbbbbbbbbbbbb'], 60, {}],
      [['-'.repeat(13), '-'.repeat(13)], 60, {}],
    ];
    for (const [parts, width, options] of cases) {
      const cell = paragraphLayouts(parse(r('zz ') + runs(parts) + r(' nn'), { ...options, table: true, widthPt: width }))[0]!;
      for (const line of cell.lines) expect(inkRight(line), parts.join('|')).toBeLessThanOrEqual(width + 1e-6);
    }
  });

  it('adds no break after a joiner that follows a dash, in one run or across seams', () => {
    const text = 'aaaa-\u200dbbbb';
    for (const parts of partitions(text)) {
      expect(wrapped(r('zz ') + runs(parts) + r(' nn'), { widthPt: 110 }), parts.join('|')).toBe(`zz |${text} |nn`);
    }
  });

  it('keeps supplementary-plane Han beside a dash as before, in any partition', () => {
    const han = '\u{20BB7}\u{20BB7}\u2013\u{20BB7}\u{20BB7}';
    for (const parts of partitions(han)) {
      expect(wrapped(r('zz ') + runs(parts) + r(' nn'), { widthPt: 50, eastAsia: 'ja-JP' }), parts.join('|'))
        .toBe('zz \u{20BB7}\u{20BB7}|\u2013\u{20BB7}\u{20BB7} |nn');
    }
  });

  it('adds no break after a dash an authored table keeps from a line end', () => {
    const options = { widthPt: 60, eastAsia: 'ja-JP', settings: '<w:noLineBreaksAfter w:lang="ja-JP" w:val="\u2013\u2014-"/>' };
    // The table refuses every end after a dash, so the rule adds none and
    // the layout without it stands.
    expect(wrapped(r('zz aaaa\u2013\u2013bbbb nn'), options)).toBe('zz |aaaa|\u2013\u2013bbbb |nn');
    expect(wrapped(r('zz aaaa--bbbb nn'), options)).toBe('zz |aaaa|--bbbb |nn');
  });

  it('keeps the established hyphen breaks under a table that forbids a dash at a line end', () => {
    const options = { eastAsia: 'ja-JP', settings: '<w:noLineBreaksAfter w:lang="ja-JP" w:val="\u2013\u2014-"/>' };
    expect(wrapped(r('zz aaaa-bbbb nn'), { ...options, widthPt: 60 })).toBe('zz |aaaa|-bbbb |nn');
    expect(wrapped(r('zz aaaa-') + r('bbbb', '<w:b/>') + r(' nn'), { ...options, widthPt: 60 })).toBe('zz |aaaa|-bbbb |nn');
    expect(wrapped(r('zz aaaa-bbbb nn'), { ...options, widthPt: 80 })).toBe('zz aaaa|-bbbb nn');
    expect(wrapped(r('zz aaaa-') + r('bbbb', '<w:b/>') + r(' nn'), { ...options, widthPt: 80 })).toBe('zz aaaa|-bbbb nn');
  });

  it('applies in a paragraph the kinsoku tables leave to the established rules', () => {
    // A word wider than the line is cut, which lays the paragraph out again.
    expect(wrapped(r('z'.repeat(14) + ' aaaa--bbbb nn'))).toBe(`${'z'.repeat(10)}|zzzz aaaa-|-bbbb nn`);
    expect(wrapped(r('aaaa--bbbb nn'), { widthPt: 60, paragraphProperties: '<w:kinsoku w:val="0"/>' })).toBe('aaaa--|bbbb |nn');
  });

  it('applies beside right-to-left text in a left-to-right paragraph', () => {
    expect(wrapped(r('\u05d0\u05d0 z aaaa--bbbb nn'), { widthPt: 130 }).split('|')[1]).toBe('bbbb nn');
  });

  it('breaks a word after CJK text at its dashes', () => {
    const han = '\u6f22'.repeat(6);
    for (const dash of ['-', '\u2013']) for (const parts of partitions(`10${dash}20`)) {
      expect(wrapped(r(han) + runs(parts) + r('\u6f22'), { eastAsia: 'ja-JP' }), parts.join('|')).toBe(`${han}10${dash}|20\u6f22`);
    }
    for (const dash of ['-', '\u2014']) {
      expect(wrapped(r(han + dash.repeat(6)), { eastAsia: 'ja-JP' }), dash).toBe(`${han}${dash.repeat(4)}|${dash.repeat(2)}`);
    }
  });

  describe('by compatibility mode and characterSpacingControl', () => {
    const control = (value: string) => `<w:characterSpacingControl w:val="${value}"/>`;
    const compressing = ['compressPunctuation', 'compressPunctuationAndJapaneseKana'].map(control);
    const kana = '\u306a\u306a\u306a\u3001';
    const every: readonly Options[] = [
      ...['', control('doNotCompress'), ...compressing].map(settings => ({ settings })),
      ...[14, 12].flatMap(compatibilityMode => ['', control('doNotCompress')].map(settings => ({ compatibilityMode, settings }))),
    ];
    const mode14 = compressing.map(settings => ({ compatibilityMode: 14, settings }));
    const before14 = [12, 11, null].flatMap(compatibilityMode => compressing.map(settings => ({ compatibilityMode, settings })));
    const lines = (parts: readonly string[], widthPt: number, options: Options) =>
      wrapped(r(parts[0]!) + runs(parts.slice(1)), { eastAsia: 'ja-JP', widthPt, ...options });

    it.each<[string, string, string, number, string, string, string]>([
      // Lead, word, tail, width: the lines where every dash breaks, in mode
      // 14 with compression and below it.
      ['\u306a\u306a\u306a\u306a', 'E-mail', '\u304b\u304b', 75, 'E-|mail\u304b\u304b', '|E-mail\u304b|\u304b', '|E-mail\u304b|\u304b'],
      ['\u306a\u306a\u306a\u306a', '10\u201320', '\u304b\u304b', 75, '10\u2013|20\u304b\u304b', '10\u2013|20\u304b\u304b', '|10\u201320\u304b\u304b'],
      ['\u306a\u306a\u306a\u306a', 'ab\u2014cd', '\u304b\u304b', 75, 'ab\u2014|cd\u304b\u304b', '|ab\u2014cd\u304b\u304b', '|ab\u2014cd\u304b\u304b'],
      ['z ', 'aaaa-bbbb', ' nn', 100, 'aaaa-|bbbb nn', '|aaaa-bbbb |nn', '|aaaa-bbbb |nn'],
      ['z ', 'aaaa--bbbb', ' nn', 100, 'aaaa--|bbbb nn', '|aaaa--bbbb |nn', '|aaaa--bbbb |nn'],
      ['z ', 'aaaa\u2014bbbb', ' nn', 100, 'aaaa\u2014|bbbb nn', '|aaaa\u2014bbbb |nn', '|aaaa\u2014bbbb |nn'],
      ['z ', 'aaaa\u2013bbbb', ' nn', 100, 'aaaa\u2013|bbbb nn', 'aaaa\u2013|bbbb nn', '|aaaa\u2013bbbb |nn'],
      ['z ', 'aaaa\u2014\u201cbbbb\u201d', ' nn', 110, 'aaaa\u2014|\u201cbbbb\u201d nn', '|aaaa\u2014\u201cbbbb\u201d |nn', '|aaaa\u2014\u201cbbbb\u201d |nn'],
      // Wider than its line, a word is cut where the line is full.
      ['z ', 'aaaa-bbbbbbbb', '', 100, 'aaaa-|bbbbbbbb', '|aaaa-bbbbb|bbb', '|aaaa-bbbbb|bbb'],
      ['\u306a\u306a', 'aaaa\u2014bbbbbbbb', '', 100, 'aaaa\u2014|bbbbbbbb', '|aaaa\u2014bbbbb|bbb', '|aaaa\u2014bbbbb|bbb'],
      // Between CJK text the dashes keep together and the text breaks beside them.
      ['\u306a\u306a\u306a\u306a', '--', '\u304b\u304b\u304b', 50, '-|-\u304b\u304b\u304b', '|--\u304b\u304b\u304b', '|--\u304b\u304b\u304b'],
      ['\u306a\u306a\u306a\u306a', '--', '\u304b\u304b\u304b', 60, '--|\u304b\u304b\u304b', '--|\u304b\u304b\u304b', '--|\u304b\u304b\u304b'],
    ])('breaks %s%s%s at %ipt', (head, word, tail, widthPt, all, enDash, none) => {
      for (const [documents, expected] of [[every, all], [mode14, enDash], [before14, none]] as const) {
        for (const options of documents) for (const table of [false, true]) for (const parts of partitions(word)) {
          expect(lines([head, ...parts, tail], widthPt, { ...options, table }), JSON.stringify([options, table, parts]))
            .toBe(head + expected);
        }
      }
    });

    it('breaks E-mail after an ideographic comma by the document', () => {
      // The compressing documents below mode 15 narrow the comma to a half cell.
      for (const options of every) expect(lines([kana, 'E-mail', '\u304b'], 75, options), JSON.stringify(options)).toBe(`${kana}E-|mail\u304b`);
      for (const options of [...mode14, ...before14]) {
        expect(lines([kana, 'E-mail', '\u304b'], 75, options), JSON.stringify(options)).toBe(`${kana}|E-mail\u304b`);
      }
    });
  });

  // Tokens and break orders of Windows Word 16.0.20625, at widths of this
  // canvas that fit the same pieces.
  it.each([
    // A run of dashes in Japanese text splits between any two.
    ['\u306a\u306a\u306a\u306a\u2014\u2014\u304b\u304b\u304b', 40, '\u306a\u306a\u306a\u306a|\u2014\u2014\u304b\u304b|\u304b'],
    ['\u306a\u306a\u306a\u306a\u2014\u2014\u304b\u304b\u304b', 50, '\u306a\u306a\u306a\u306a\u2014|\u2014\u304b\u304b\u304b'],
    ['\u306a\u306a\u306a\u306a\u2014\u2014\u304b\u304b\u304b', 60, '\u306a\u306a\u306a\u306a\u2014\u2014|\u304b\u304b\u304b'],
    ['\u306a\u306a\u306a\u306a\u2013\u2013\u304b\u304b\u304b', 50, '\u306a\u306a\u306a\u306a\u2013|\u2013\u304b\u304b\u304b'],
    ['\u306a\u306a\u306a\u306a--\u304b\u304b\u304b', 50, '\u306a\u306a\u306a\u306a-|-\u304b\u304b\u304b'],
    ['\u306a\u306a\u306a\u306a\u2014\u2014\u2014\u2014\u304b\u304b\u304b', 70, '\u306a\u306a\u306a\u306a\u2014\u2014\u2014|\u2014\u304b\u304b\u304b'],
    // Brackets keep to their sides.
    ['\u306a\u306a\u306a\u306a\u2014\u2014\u300d\u304b\u304b', 60, '\u306a\u306a\u306a\u306a\u2014|\u2014\u300d\u304b\u304b'],
    ['\u306a\u306a\u306a\u306a\u300c\u2014\u2014\u304b\u304b', 50, '\u306a\u306a\u306a\u306a|\u300c\u2014\u2014\u304b\u304b'],
    ['\u306a\u306a\u306a\u306a\u300c\u2014\u2014\u304b\u304b', 60, '\u306a\u306a\u306a\u306a\u300c\u2014|\u2014\u304b\u304b'],
    // A word after kana breaks after its dash on the line it starts on, and
    // moves whole when not even that piece fits.
    ['\u306a\u306a\u306a\u306a10-20\u304b\u304b', 74, '\u306a\u306a\u306a\u306a|10-20\u304b|\u304b'],
    ['\u306a\u306a\u306a\u306a10-20\u304b\u304b', 75, '\u306a\u306a\u306a\u306a10-|20\u304b\u304b'],
    ['\u306a\u306a\u306a\u306aab-cd\u304b\u304b', 75, '\u306a\u306a\u306a\u306aab-|cd\u304b\u304b'],
    ['\u306a\u306a\u306a\u306a10\u201320\u304b\u304b', 75, '\u306a\u306a\u306a\u306a10\u2013|20\u304b\u304b'],
    ['\u306a\u306a\u306a\u306aab\u2014cd\u304b\u304b', 75, '\u306a\u306a\u306a\u306aab\u2014|cd\u304b\u304b'],
  ])('breaks %s at %ipt in Japanese text', (text, widthPt, expected) => {
    for (const parts of partitions(text)) for (const hint of ['', '<w:rFonts w:hint="eastAsia"/>']) {
      expect(wrapped(runs(parts, hint), { eastAsia: 'ja-JP', widthPt }), `${hint} ${parts.join('|')}`).toBe(expected);
    }
  });

  it.each([
    // Before an opening quotation mark or bracket, never before a closing one.
    ['aaaa\u2014\u201cbbbb\u201d', 100, 'nnnn aaaa\u2014|\u201cbbbb\u201d'],
    ['aaaa-\u201cbbbb\u201d', 100, 'nnnn aaaa-|\u201cbbbb\u201d'],
    ['aaaa\u2014(bbbb)', 100, 'nnnn aaaa\u2014|(bbbb)'],
    ['word\u2014\u201d', 100, 'nnnn |word\u2014\u201d'],
    ['word-\u201d', 100, 'nnnn |word-\u201d'],
    ['word\u2014, then', 100, 'nnnn |word\u2014, |then'],
    ['aaaa\u2014)bbbb', 100, 'nnnn |aaaa\u2014)bbbb'],
    // Beside other marks.
    ['etc.\u2014aaaa', 100, 'nnnn etc.\u2014|aaaa'],
    ['p.\u2013q.', 80, 'nnnn p.\u2013|q.'],
    ['[10]-[12]', 100, 'nnnn [10]-|[12]'],
    ['(-123)', 70, 'nnnn (-|123)'],
    ['\u201caaaa\u201d\u2014bbbb', 120, 'nnnn \u201caaaa\u201d\u2014|bbbb'],
    // A unit wider than its line is cut at the character that fits, a closing
    // mark included.
    ['word\u2014\u201d', 50, 'nnnn |word\u2014|\u201d'],
    ['word\u2014\u201d', 40, 'nnnn |word|\u2014\u201d'],
    ['word-\u201d', 50, 'nnnn |word-|\u201d'],
    ['word\u2014, then', 50, 'nnnn |word\u2014|, |then'],
    ['aaaa\u2014)bbbb', 60, 'nnnn |aaaa\u2014)|bbbb'],
    ['aaaa\u2014)bbbb', 50, 'nnnn |aaaa\u2014|)bbbb'],
    ['aaaa\u2014)bbbb', 40, 'nnnn |aaaa|\u2014)bb|bb'],
    ['aaaa\u2014\u201cbbbb\u201d', 50, 'nnnn |aaaa\u2014|\u201cbbbb|\u201d'],
    ['\u201caaaa\u201d\u2014bbbb', 60, 'nnnn |\u201caaaa\u201d|\u2014bbbb'],
    ['\u201caaaa\u201d\u2014bbbb', 50, 'nnnn |\u201caaaa|\u201d\u2014|bbbb'],
  ])('breaks %s at %ipt beside quotation marks and brackets', (token, widthPt, expected) => {
    for (const table of [false, true]) for (const alternate of [COLOUR, BOLD]) for (const parts of partitions(token)) {
      expect(wrapped(r('nnnn ') + runs(parts, '', alternate), { widthPt, table }), `${table} ${alternate} ${parts.join('|')}`)
        .toBe(expected);
    }
  });

  it('divides text in its East Asian font like ideographs (WORD_AUTOFIT_LATIN_WORD_WITH_MARK)', () => {
    const HINT = '<w:rFonts w:hint="eastAsia"/>';
    // Canvas text of this file: 10pt a character, `AB ` before the token.
    for (const token of ['\u25cb\u25cb\u25cb\u25cb\u25cb', '\u03b1\u03b2\u03b3\u03b4\u03b5', '\u{20bb7}\u{20bb7}\u{20bb7}\u{20bb7}\u{20bb7}']) {
      const cells = [...token];
      const always = cells[0]!.length === 2;
      for (const parts of [[token], [cells.slice(0, 2).join(''), cells.slice(2).join('')]]) for (const eastAsia of ['ja-JP', 'zh-CN']) {
        const lines = (hint: string, language = eastAsia) => wrapped(r('AB ') + runs(parts, hint), { eastAsia: language, widthPt: 60 });
        const divided = `AB ${cells.slice(0, 3).join('')}|${cells.slice(3).join('')}`;
        const whole = `AB |${token}`;
        expect(lines(HINT), `${token} ${parts.length} ${eastAsia}`).toBe(divided);
        expect(lines(''), `${token} ${parts.length} ${eastAsia}`).toBe(always ? divided : whole);
        if (parts.length === 1) for (const other of ['ko-KR', 'en-US']) expect(lines(HINT, other), `${token} ${other}`).toBe(always ? divided : whole);
      }
    }
    // No line ends after an opening mark or begins with a closing one.
    expect(wrapped(r('AB ') + r('\u25cb\u25cb\u25cb\u2019\u25cb', HINT), { eastAsia: 'ja-JP', widthPt: 60 })).toBe('AB \u25cb\u25cb|\u25cb\u2019\u25cb');
    // Letters of the ASCII font stay a word.
    expect(wrapped(r('AB ') + r('CD\u25cb\u25cb\u25cb', HINT), { eastAsia: 'ja-JP', widthPt: 60 })).toBe('AB CD\u25cb|\u25cb\u25cb');
    expect(wrapped(r('AB ') + r('CDEF\u25cb', HINT), { eastAsia: 'ja-JP', widthPt: 60 })).toBe('AB |CDEF\u25cb');
  });

  it('keeps letters whole that take no East Asian font by a hint in a known language', () => {
    const HINT = '<w:rFonts w:hint="eastAsia"/>';
    const lines = (token: string, eastAsia?: string, rPr = '') =>
      wrapped(r('AB ') + r(token, rPr), { ...(eastAsia ? { eastAsia } : {}), widthPt: 60 });
    // Letters beyond U+FFFF of no ideographic plane, without the hint: Gothic,
    // Adlam, Chakma, Arabic and mathematical letters.
    for (const letter of ['\u{10330}', '\u{1e900}', '\u{11103}', '\u{10ec3}', '\u{1d400}']) for (const eastAsia of ['ja-JP', 'zh-CN', undefined]) {
      expect(lines(letter.repeat(5), eastAsia), `${letter} ${eastAsia}`).toBe(`AB |${letter.repeat(5)}`);
    }
    // Emoji divide.
    for (const eastAsia of ['ja-JP', 'zh-CN', undefined]) {
      expect(lines('\u{1f600}'.repeat(5), eastAsia), String(eastAsia)).toBe(`AB ${'\u{1f600}'.repeat(3)}|${'\u{1f600}'.repeat(2)}`);
    }
    // Hinted letters where no East Asian language is known; symbols divide.
    for (const word of ['\u043f\u0440\u0438\u0432\u0435', '\u03b1\u03b2\u03b3\u03b4\u03b5']) {
      expect(lines(word, undefined, HINT)).toBe(`AB |${word}`);
    }
    expect(lines('\u25cb'.repeat(5), undefined, HINT)).toBe('AB \u25cb\u25cb\u25cb|\u25cb\u25cb');
    // A middle dot is a letter of the word in Simplified Chinese only.
    expect(lines('kN\u00b7mm', 'zh-CN', HINT)).toBe('AB |kN\u00b7mm');
    for (const eastAsia of ['zh-TW', 'ja-JP']) expect(lines('kN\u00b7mm', eastAsia, HINT), eastAsia).toBe('AB kN\u00b7|mm');
  });

  it('hangs no closing mark of a unit after a dash', () => {
    // WORD_JUSTIFICATION_PUNCTUATION_HANG: none in a table cell or in mode 15,
    // with or without a document grid.
    for (const table of [true, false]) for (const sectionProperties of ['', '<w:docGrid w:type="lines" w:linePitch="360"/>']) {
      for (const eastAsia of ['ja-JP', 'zh-CN', 'zh-TW', 'ko-KR', 'en-US']) {
        const lines = (content: string) => wrapped(content, { widthPt: 50, table, eastAsia, sectionProperties });
        expect(lines(r('aaaa\u2014\u201cbbbb\u201d')), eastAsia).toBe('aaaa\u2014|\u201cbbbb|\u201d');
        expect(lines(runs(['aaaa\u2014)', 'bbbb'])), eastAsia).toBe('aaaa\u2014|)bbbb');
        // The same mark without a dash.
        expect(lines(r('\u201cbbbb\u201d')), eastAsia).toBe('\u201cbbbb|\u201d');
      }
    }
  });

  it.each([
    // The dash is cut from its word when the bracketed unit is wider than the
    // line: no opening mark ends a line, no closing mark leads one.
    // The least width of an AutoFit column holds that unit
    // (WORD_AUTOFIT_LATIN_WORD_WITH_MARK): its lines are the last value.
    ['\uff0810\u2013\uff1f\uff09', 30, '\uff0810|\u2013\uff1f\uff09', '\uff0810\u2013\uff1f\uff09'],
    ['\uff0810\u2013\uff1f\uff09', 40, '\uff0810|\u2013\uff1f\uff09', '\uff0810\u2013\uff1f\uff09'],
    ['\uff0810\u2013\uff1f\uff09', 50, '\uff0810|\u2013\uff1f\uff09', '\uff0810\u2013\uff1f\uff09'],
    ['\uff0810\u2013\uff1f\uff09', 60, '\uff0810\u2013\uff1f\uff09'],
    ['\u300caa\u2014\u3002\u300d', 40, '\u300caa|\u2014\u3002\u300d', '\u300caa\u2014\u3002\u300d'],
    ['\uff08aa\u201325\uff09', 30, '\uff08aa|\u2013|25\uff09', '\uff08aa\u2013|25\uff09'],
    ['\u6f22\u6f22\u300eaa\u201325\u300f', 40, '\u6f22\u6f22|\u300eaa\u2013|25\u300f'],
    ['(\uff08aa\uff09)\u2013bb', 50, '(\uff08|aa\uff09)\u2013|bb', '(\uff08aa\uff09)\u2013|bb'],
    ['aa\uff08\u2013bb)', 30, 'aa|\uff08\u2013|bb)'],
  ] as Array<[string, number, string, string?]>)('cuts %s at %ipt before the dash', (token, widthPt, expected, autoFit = expected) => {
    for (const eastAsia of ['ja-JP', 'zh-CN']) for (const sectionProperties of ['', '<w:docGrid w:type="lines" w:linePitch="360"/>']) {
      for (const options of [{ table: true }, { table: true, autoFit: true }, {}]) {
        for (const alternate of [COLOUR, BOLD]) for (const parts of partitions(token)) {
          expect(wrapped(runs(parts, '', alternate), { ...options, widthPt, eastAsia, sectionProperties }),
            JSON.stringify([eastAsia, options, sectionProperties, alternate, parts])).toBe('autoFit' in options ? autoFit : expected);
        }
      }
    }
  });

  it('cuts at the dash under the established rules, and at no wider intrinsic minimum', () => {
    // The word before the token is cut, which lays the paragraph out again.
    const after = (token: string, widthPt: number) =>
      wrapped(r(`${'w'.repeat(15)} ${token}`), { eastAsia: 'ja-JP', widthPt, table: true }).split('|').slice(Math.ceil(150 / widthPt)).join('|');
    expect(after('\uff0810\u2013\uff1f\uff09', 30)).toBe('\uff0810|\u2013\uff1f\uff09');
    expect(after('aa\u2014\uff1f\u201d', 30)).toBe('aa|\u2014\uff1f\u201d');
    expect(after('\uff08\u6f22\u6f22\u2013\u201d\uff09', 40)).toBe('\uff08\u6f22\u6f22|\u2013\u201d\uff09');
    expect(after('\u6f22\u6f22\u2014\u201c\u6f22\u6f22\u201d', 30)).toBe('\u6f22\u6f22\u2014|\u201c\u6f22|\u6f22\u201d');
    expect(wrapped(r('aa(\u6f22\u6f22)\u2013)'), { eastAsia: 'ja-JP', widthPt: 30, table: true })).toBe('aa|(\u6f22|\u6f22)|\u2013)');
    // An AutoFit column at its minimum holds every line.
    for (const token of ['\uff0810\u2013\uff1f\uff09', 'aa-\u201c\u300cbb\u300d\u201d', 'aa(\u6f22\u6f22)\u2014)']) {
      const cell = paragraphLayouts(parse(r(token), { eastAsia: 'ja-JP', widthPt: 20, table: true, autoFit: true }))[0]!;
      for (const line of cell.lines) expect(inkRightPt(line), token).toBeLessThanOrEqual(cell.flowBounds.widthPt + 1e-6);
    }
  });

  it.each(['\u200d', '\u0301', '\ufe0f', '\u200c'])('starts no line with the cluster extender %j of a seam', (extender) => {
    const options: Options = { widthPt: 30, eastAsia: 'zh-CN', table: true };
    expect(wrapped(runs(['\u5b57', `${extender}\u2014`, '1']), options)).toBe(`\u5b57${extender}\u2014|1`);
  });

  it('keeps LB21a after a Hebrew letter before a second hyphen', () => {
    // The two hyphens stay on one line (a line's text is in visual order).
    for (const parts of partitions('\u05d0--\u05d1\u05d1\u05d1\u05d1')) {
      const lines = wrapped(r('\u05d2\u05d2\u05d2\u05d2\u05d2\u05d2\u05d2 ') + runs(parts) + r(' \u05d3\u05d3'),
        { paragraphProperties: '<w:bidi/>' }).split('|');
      for (const line of lines) expect((line.match(/-/gu) ?? []).length % 2, `${parts.join('|')}: ${lines.join('|')}`).toBe(0);
    }
  });

  it('sizes an intrinsic minimum by the widest piece between two breaks', () => {
    const minimum = (content: string, settings: Parameters<typeof compatProfile>[0] = { compatibilityMode: 15 }) => {
      const doc = parse(content);
      const paragraph = doc.body[0] as DocParagraph & { type: 'paragraph' };
      const measure = canvas();
      const context: ParagraphLayoutContext = {
        lineGrid: { active: false, pitchPt: null },
        characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
        rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
        physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0,
        lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0, baseRtl: false,
        isJustified: false, stretchLastLine: false, tabStops: [], hasRuby: false, hasEastAsianText: false,
        kinsoku: resolveWordKinsokuRules({}), defaultTabPt: 36,
      };
      return measureParagraphIntrinsicWidths(paragraph, context, 1000, { context: measure, fontFamilyClasses: {} }, {
        pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb', documentHasEastAsianText: false,
        compat: compatProfile(settings),
        layoutServices: createLayoutServices(doc, { measureContext: measure }),
      }).minWidthPt;
    };
    expect(minimum(r('aaaa-bbbb'))).toBeCloseTo(50, 6);
    expect(minimum(r('aaaa--bbbb'))).toBeCloseTo(50, 6);
    expect(minimum(r(`Name:${'-'.repeat(30)}`))).toBeCloseTo(60, 6);
    // Where a document breaks no word at the dash, the word is the piece.
    const compressing = { characterSpacingControl: 'compressPunctuation' };
    expect(minimum(r('aaaa-bbbb'), { compatibilityMode: 14, ...compressing })).toBeCloseTo(90, 6);
    expect(minimum(r('aaaa\u2013bbbb'), { compatibilityMode: 14, ...compressing })).toBeCloseTo(50, 6);
    expect(minimum(r('aaaa\u2013bbbb'), { compatibilityMode: 12, ...compressing })).toBeCloseTo(90, 6);
  });

  it('fills every line of long condensed dash runs', () => {
    for (const [token, count, spacing] of [['-', 640, -20], ['-', 3000, -20], ['\u2014', 3000, -20], ['-', 6000, 0]] as const) {
      const lines = paragraphLayouts(parse(r(token.repeat(count), `<w:spacing w:val="${spacing}"/>`)))
        .flatMap(p => p.lines.map(lineText));
      expect(lines.join('')).toBe(token.repeat(count));
      const perLine = lines[0]!.length;
      for (const line of lines.slice(0, -1)) expect(line).toHaveLength(perLine);
    }
  }, 120_000);
});
