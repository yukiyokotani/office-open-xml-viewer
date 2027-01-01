import { describe, it, expect } from 'vitest';
import { DEFAULT_KINSOKU_RULES, WORD_KINSOKU_TABLES } from '@silurus/ooxml-core';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { LineLayout, TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, DocSettings, SectionProps } from './types';

// WORD_KINSOKU_TABLES: Word's per-language kinsoku tables, applied between
// characters and across U+0020 spaces.

/** Stub glyph advance: every character 0.5 em (10 pt at 20 pt), combining
 * marks none. */
function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s.replace(/\p{M}/gu, '')].length * p * 0.5,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

// A 200 pt band: twenty characters per line.
const section: SectionProps = {
  pageWidth: 240, pageHeight: 40000,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

interface Options {
  readonly settings?: DocSettings;
  readonly paragraph?: Partial<DocParagraph>;
  readonly section?: Partial<SectionProps>;
  /** Properties of every text run. */
  readonly run?: Readonly<Record<string, unknown>>;
  /** Runs before the text runs (an anchored drawing). */
  readonly leading?: DocParagraph['runs'];
  /** Properties of the text run at each index. */
  readonly perRun?: readonly (Readonly<Record<string, unknown>> | undefined)[];
}

function layoutLines(runs: readonly string[], options: Options = {}): LineLayout[] {
  const paragraph: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics',
    // A mark hanging past the line end (§17.3.1.21) is a separate rule.
    overflowPunct: false,
    runs: [...options.leading ?? [], ...runs.map((text, index) => ({
      type: 'text', text, bold: index % 2 === 1, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null, ...options.run, ...options.perRun?.[index],
    }))] as DocParagraph['runs'],
    ...options.paragraph,
  };
  const layout = layoutBodyModel(
    [{ type: 'paragraph', ...paragraph } as BodyElement], { ...section, ...options.section }, makeCtx(), {},
    options.settings,
  );
  return layout.pages.flatMap((page) => page.layers.body.flatMap((node) =>
    node.kind === 'paragraph' ? [...node.lines] : []));
}

function lines(runs: readonly string[], options: Options = {}): string[] {
  return layoutLines(runs, options).map((line) => line.placements
    .filter((p): p is TextPlacement => p.kind === 'text').map((p) => p.text).join(''));
}

/** Thirteen lead characters and a space: `aaaaa ` then fills the line, and
 * the first character of the token after it does not fit. */
const LEAD = 'x'.repeat(13) + ' ';
/** With twelve, `aaaaa ( ` fits and the word after it does not. */
const OPEN = 'x'.repeat(12) + ' ';
const language = (eastAsiaLanguage: string): Options => ({ settings: { eastAsiaLanguage } });
const visible = (line: string) => line.replace(/ +$/u, '').length;

describe('kinsoku across U+0020 spaces', () => {




  it('hangs a mark only when the spaces before it fit inside the band', () => {
    // A 120pt band. The spaces after 件 would end at 140pt once ￠ follows
    // them, so ￠ may not hang (§17.3.1.21); the Word table then moves 件.
    const hang: Options = { settings: { eastAsiaLanguage: 'zh-CN', compatibilityMode: 14 } as DocSettings,
      paragraph: { overflowPunct: true }, section: { pageWidth: 160 }, run: { langEastAsia: 'zh-cn' } };
    expect(lines(['價格調整後每件', '       ￠', '5'], hang)).toEqual(['價格調整後每', '件       ￠5']);
    expect(lines(['價格調整後每件       ￠5'], hang)).toEqual(['價格調整後每', '件       ￠5']);
    // At the paragraph end too.
    expect(lines(['價格調整後每件', '       ￠'], hang)).toEqual(['價格調整後每', '件       ￠']);
    // Spaces that fit leave the hang alone.
    expect(lines(['價格調整後每件每件每 ￠'], hang)).toEqual(['價格調整後每件每件每 ￠']);
  });

  it('hangs no mark outside the paragraph language\'s hanging set', () => {
    // ˇ is no mark the Chinese (Traditional) set hangs (§17.3.1.21): the
    // line breaks at the spaces, with ％ glued to it.
    const hang: Options = { settings: { eastAsiaLanguage: 'zh-TW' } as DocSettings,
      paragraph: { overflowPunct: true }, section: { pageWidth: 200 }, run: { langEastAsia: 'zh-tw' } };
    expect(lines(['xxxxxxxxxxxxxxx ˇ％'], hang)).toEqual(['xxxxxxxxxxxxxxx ', 'ˇ％']);
  });

  it('keeps a glued unit whole where a cut only the tables allow would force its head', () => {
    // 120pt: ゃ may begin a line in the Japanese table, but the head 。 after
    // the spaces could only be forced past the band; the unit moves whole.
    expect(lines([`a${' '.repeat(12)}。ゃ\u00a0漢`], { section: { pageWidth: 160 } }))
      .toEqual([`a${' '.repeat(12)}`, '。ゃ\u00a0漢']);
    // A unit hard-joined after the spaces that nothing before them can join
    // could only begin the next line after the spaces, where the table
    // forbids its lead: the paragraph takes the established layout.
    const glued: Options = { settings: { eastAsiaLanguage: 'zh-TW' } as DocSettings, section: { pageWidth: 160 },
      run: { langEastAsia: 'ja-jp', noBreakRanges: [{ start: 16, end: 17 }] } };
    expect(lines([`a${' '.repeat(13)}､°-な`], glued)).toEqual([`a${' '.repeat(12)}`, ' ､°-な']);
  });

  it('retracts to a word boundary, never inside a Latin word', () => {
    // 110pt: ¨ may not begin a line in the Chinese (Simplified) table.
    expect(lines(['hello abc 。¨'], { ...language('zh-CN'), section: { pageWidth: 150 } }))
      .toEqual(['hello ', 'abc 。¨']);
    // ･¢!ab is one unit by the Japanese table: it moves with the word before
    // the space, as ･ may not follow one.
    expect(lines(['ab hello ab ･¢!ab'], { section: { pageWidth: 200 } })).toEqual(['ab hello ', 'ab ･¢!ab']);
    // ◾ glued to the ideograph before it: the ideograph moves with the word.
    expect(lines([`${'漢'.repeat(15)}◾wordaaaaaa`])).toEqual(['漢'.repeat(14), '漢◾wordaaaaaa']);
  });

  it('breaks at the space when the word before it cannot move', () => {
    expect(lines(['internationalization ￠5'], language('zh-CN'))).toEqual(['internationalization ', '￠5']);
  });

  it.each([')x', '.5', '%%', '¢5', '。x', '）x', '◽x', '◾x'])(
    'moves the word before the spaces with %s', (token) => {
      expect(lines([`${LEAD}aaaaa ${token}`])).toEqual([LEAD, `aaaaa ${token}`]);
    },
  );

  it.each(['/x', '#1', '…x', 'ーx', 'ゃx', '–x', '＃x', '@x', '€x', '"x', "'x"])(
    'breaks at the space before %s, which may begin a line', (token) => {
      expect(lines([`${LEAD}aaaaa ${token}`])).toEqual([`${LEAD}aaaaa `, token]);
    },
  );

  it('moves an opening mark down with the word after the spaces', () => {
    expect(lines([`${OPEN}aaaaa ( bbbbbb`])).toEqual([`${OPEN}aaaaa `, '( bbbbbb']);
    expect(lines([`${OPEN}aaaaa ＄ bbbbbb`])).toEqual([`${OPEN}aaaaa `, '＄ bbbbbb']);
    // A mark that may end a line stays.
    expect(lines([`${OPEN}aaaaa # bbbbbb`])).toEqual([`${OPEN}aaaaa # `, 'bbbbbb']);
  });

  it('ends no line at spaces after an opening mark when the grapheme search retracts', () => {
    // 漢漢漢（ 幅 ） in a 70pt band without overflowPunct: ） may not begin the
    // line, and the line may not end at the spaces after （ either; （ moves
    // down with 幅.
    const noHang: Options = { settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 14 } as DocSettings,
      paragraph: { overflowPunct: false }, section: { pageWidth: 110 }, run: { langEastAsia: 'ja-jp' } };
    expect(lines(['漢漢漢（ 幅 ） 漢'], noHang)).toEqual(['漢漢漢', '（ 幅 ） 漢']);
    expect(lines(['漢漢漢（ ', '幅 ） 漢'], noHang)).toEqual(['漢漢漢', '（ 幅 ） 漢']);
  });

  it('keeps the space after a hanging mark on the line', () => {
    // 漢漢漢（ 幅 ） in a 70pt band, overflowPunct on in mode 14: ） hangs, and
    // the space after it starts no line (WORD_LINE_END_SPACES_START_NO_LINE).
    const hang: Options = { settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 14 } as DocSettings,
      paragraph: { overflowPunct: true }, section: { pageWidth: 110 }, run: { langEastAsia: 'ja-jp' } };
    expect(lines(['漢漢漢（ 幅 ） 漢'], hang)).toEqual(['漢漢漢（ 幅 ） ', '漢']);
    expect(lines(['漢漢漢（ ', '幅 ） 漢'], hang)).toEqual(['漢漢漢（ 幅 ） ', '漢']);
  });

  it('fits a word it moves down as it leads the next line, without the gap it leaves', () => {
    // 漢漢漢abc  ”def in a 90pt band, mode 15: ” may not begin a line after
    // the spaces, and abc  ”def fills exactly a line once moved, where abc
    // starts the line with no WORD_EAST_ASIAN_AUTO_SPACE gap before it.
    const autoSpaced: Options = { settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 } as DocSettings,
      section: { pageWidth: 130 }, run: { langEastAsia: 'ja-jp' } };
    expect(lines(['漢漢漢abc  ”def'], autoSpaced)).toEqual(['漢漢漢', 'abc  ”def']);
  });

  it('treats several spaces, a no-break space and run seams alike', () => {
    expect(lines([`${LEAD}aaa   )x`])).toEqual([LEAD, 'aaa   )x']);
    expect(lines([`${LEAD}aaaaa\u00a0)x`])).toEqual([LEAD, 'aaaaa\u00a0)x']);
    expect(lines([`${LEAD}aaaaa`, ' ', ')x'])).toEqual([LEAD, 'aaaaa )x']);
    expect(lines([`${LEAD}aaaaa `, ')x'])).toEqual([LEAD, 'aaaaa )x']);
    expect(lines([`${OPEN}aaaaa (`, ' bbbbbb'])).toEqual([`${OPEN}aaaaa `, '( bbbbbb']);
  });

  it('moves a chain of words that may not part', () => {
    // `)y` may not begin a line after `aaa ` either: both words move.
    expect(lines([`${'x'.repeat(11)} aaa )y )z`])).toEqual([`${'x'.repeat(11)} `, 'aaa )y )z']);
  });

  it('moves the CJK character before the spaces, not a whole run', () => {
    expect(lines([`${'あ'.repeat(19)} ）x`])).toEqual(['あ'.repeat(18), 'あ ）x']);
  });

  it('keeps the established break when the word cannot move', () => {
    // A single word on the line.
    expect(lines([`${'x'.repeat(19)} )x`])).toEqual([`${'x'.repeat(19)} `, ')x']);
    // The moved word and the unit after it do not fit one line together.
    expect(lines([`xxxx ${'a'.repeat(12)} )${'x'.repeat(8)}`]))
      .toEqual([`xxxx ${'a'.repeat(12)} `, `)${'x'.repeat(8)}`]);
    // A word longer than the line still breaks between its letters.
    const long = lines([`xxxx ${'a'.repeat(30)} )x`]);
    expect(long.join('')).toBe(`xxxx ${'a'.repeat(30)} )x`);
    expect(Math.max(...long.map(visible))).toBeLessThanOrEqual(20);
  });

  it('never moves text past the band', () => {
    const text = Array.from({ length: 40 }, (_, index) => `${'w'.repeat(1 + (index * 7) % 9)} )`).join(' ');
    const result = lines([text]);
    expect(result.join('')).toBe(text);
    expect(Math.max(...result.map(visible))).toBeLessThanOrEqual(20);
    // No line starts with the mark.
    expect(result.slice(1).some((line) => line.startsWith(')'))).toBe(false);
  });

  it('applies in justified paragraphs and on a character grid', () => {
    expect(lines([`${LEAD}aaaaa )x`], { paragraph: { alignment: 'both' } })).toEqual([LEAD, 'aaaaa )x']);
    expect(lines([`${LEAD}aaaaa )x`], {
      section: { docGridType: 'linesAndChars', docGridLinePitch: 24, docGridCharSpace: 0 },
    })).toEqual([LEAD, 'aaaaa )x']);
  });

  it('breaks at every space in a paragraph with kinsoku off', () => {
    expect(lines([`${LEAD}aaaaa )x`], { paragraph: { kinsoku: false } })).toEqual([`${LEAD}aaaaa `, ')x']);
    expect(lines([`${OPEN}aaaaa ( bbbbbb`], { paragraph: { kinsoku: false } }))
      .toEqual([`${OPEN}aaaaa ( `, 'bbbbbb']);
  });

  it('keeps right-to-left paragraphs breaking at every space', () => {
    // From left to right: the line-end space hangs at the left.
    expect(lines([`${LEAD}aaaaa )x`], { paragraph: { bidi: true } })).toEqual([` ${LEAD}aaaaa`, ')x']);
  });
});

describe('the table follows the document East Asian language', () => {
  it('takes the Japanese table without a language or for another one', () => {
    for (const options of [{}, language('en-us'), language('de-DE')]) {
      expect(lines([`${LEAD}aaaaa )x`], options)).toEqual([LEAD, 'aaaaa )x']);
      // • is not a Japanese member.
      expect(lines([`${LEAD}aaaaa •x`], options)).toEqual([`${LEAD}aaaaa `, '•x']);
    }
  });

  it('takes the Traditional Chinese table for zh-TW', () => {
    expect(lines([`${LEAD}aaaaa •x`], language('zh-tw'))).toEqual([LEAD, 'aaaaa •x']);
    // % is not a Traditional Chinese member.
    expect(lines([`${LEAD}aaaaa %%`], language('zh-TW'))).toEqual([`${LEAD}aaaaa `, '%%']);
  });

  it('takes the Simplified Chinese table for zh-CN', () => {
    expect(lines([`${LEAD}aaaaa >x`], language('zh-cn'))).toEqual([LEAD, 'aaaaa >x']);
    expect(lines([`${LEAD}aaaaa >x`])).toEqual([`${LEAD}aaaaa `, '>x']);
  });

  it('applies the Korean table across spaces and between characters', () => {
    expect(lines([`${LEAD}aaaaa )x`], language('ko-kr'))).toEqual([LEAD, 'aaaaa )x']);
    expect(lines([`${OPEN}aaaaa ( bbbbbb`], language('ko-KR'))).toEqual([`${OPEN}aaaaa `, '( bbbbbb']);
    const kana = 'あ'.repeat(20);
    expect(lines([`${kana}）い`], language('ko-kr'))).toEqual(['あ'.repeat(19), 'あ）い']);
    expect(lines([`${kana.slice(1)}（い`], language('ko-kr'))).toEqual(['あ'.repeat(19), '（い']);
    // 、 is a Japanese and Chinese member only.
    expect(lines([`${kana}、い`], language('ko-kr'))).toEqual([kana, '、い']);
    expect(lines([`${kana}、い`])).toEqual(['あ'.repeat(19), 'あ、い']);
  });
});

describe('the Japanese table between characters', () => {
  const kana = 'あ'.repeat(20);

  it.each(['ゃ', 'ー', '〜', '‐', '–'])('lets %s begin a line', (mark) => {
    expect(lines([`${kana}${mark}い`])).toEqual([kana, `${mark}い`]);
  });

  it.each(['、', '¢', '・', '゛', '◽'])('keeps %s from beginning a line', (mark) => {
    expect(lines([`${kana}${mark}い`])).toEqual(['あ'.repeat(19), `あ${mark}い`]);
  });
});

describe('the per-character table at a run seam', () => {
  const kana = 'あ'.repeat(20);
  // The same text in one run and with the mark in a run of its own.
  const both = (mark: string, options: Options = {}) => [
    lines([`${kana}${mark}い`], options),
    lines([kana, mark, 'い'], options),
    lines([kana, `${mark}い`], options),
  ];

  it.each(['ゃ', 'ー', 'ッ'])('lets %s in its own run begin a line', (mark) => {
    for (const result of both(mark)) expect(result).toEqual([kana, `${mark}い`]);
  });

  it.each(['、', '¢', '◽'])('keeps %s in its own run from beginning a line', (mark) => {
    for (const result of both(mark)) expect(result).toEqual(['あ'.repeat(19), `あ${mark}い`]);
  });

  it('takes the Simplified Chinese table at a seam', () => {
    // 〃 is a zh-CN member only.
    for (const result of both('〃', language('zh-cn'))) expect(result).toEqual(['あ'.repeat(19), 'あ〃い']);
    for (const result of both('〃')) expect(result).toEqual([kana, '〃い']);
  });

  it('takes the Korean table at a seam', () => {
    for (const result of both('）', language('ko-kr'))) expect(result).toEqual(['あ'.repeat(19), 'あ）い']);
    for (const result of both('、', language('ko-kr'))) expect(result).toEqual([kana, '、い']);
  });

  it('keeps a Latin comma in its own run with its word in every language', () => {
    for (const options of [{}, language('ko-kr')]) {
      expect(lines([`${LEAD}aaaaaa`, ',', ' bb'], options)).toEqual([LEAD, 'aaaaaa, bb']);
    }
  });
});

describe('custom tables (§17.15.1.58/.59)', () => {
  it('replaces the table of the selected language', () => {
    const settings: DocSettings = { kinsokuCustomTables: { noLineBreaksBefore: [{ lang: 'ja-JP', val: '」' }] } };
    expect(lines([`${LEAD}aaaaa )x`], { settings })).toEqual([`${LEAD}aaaaa `, ')x']);
    expect(lines([`${LEAD}aaaaa 」x`], { settings })).toEqual([LEAD, 'aaaaa 」x']);
    // The other direction keeps its default table.
    expect(lines([`${OPEN}aaaaa ( bbbbbb`], { settings })).toEqual([`${OPEN}aaaaa `, '( bbbbbb']);
  });

  it('ignores a table of another language', () => {
    const settings: DocSettings = { kinsokuCustomTables: { noLineBreaksBefore: [{ lang: 'en-US', val: '」' }] } };
    expect(lines([`${LEAD}aaaaa )x`], { settings })).toEqual([LEAD, 'aaaaa )x']);
    const korean: DocSettings = { eastAsiaLanguage: 'ko-kr', kinsokuCustomTables: { noLineBreaksBefore: [{ lang: 'ja-JP', val: '」' }] } };
    expect(lines([`${LEAD}aaaaa )x`], { settings: korean })).toEqual([LEAD, 'aaaaa )x']);
  });

  it('selects the table of the document language among several', () => {
    const settings: DocSettings = {
      eastAsiaLanguage: 'zh-cn',
      kinsokuCustomTables: { noLineBreaksBefore: [{ lang: 'ja-JP', val: ')' }, { lang: 'zh-CN', val: '」' }] },
    };
    expect(lines([`${LEAD}aaaaa )x`], { settings })).toEqual([`${LEAD}aaaaa `, ')x']);
  });
});

describe('work across spaces', () => {
  it('stays linear in a long paragraph of mark-led words', () => {
    const paragraph = (pairs: number) => Array.from({ length: pairs }, (_, index) => `w${index % 10} )`).join(' ');
    // Warm up the shared layout paths.
    lines([paragraph(200)]);
    const time = (pairs: number) => {
      const started = performance.now();
      const result = lines([paragraph(pairs)]);
      const elapsed = performance.now() - started;
      expect(result.join('')).toBe(paragraph(pairs));
      return elapsed;
    };
    const small = Math.max(time(1000), 1);
    const large = time(4000);
    // Four times the text: linear work grows about fourfold; a rescan of the
    // line per space would grow it sixteenfold.
    expect(large / small).toBeLessThan(10);
  }, 60_000);
});

describe('a table member in its own run after other text', () => {
  const full = '12345678901234567890';

  it.each(['%', '¢', '‰', '′', '℃', '°'])('takes the character before %s down with it, or breaks before it', (mark) => {
    const ideographs = '漢'.repeat(20);
    for (const lang of ['ja-JP', 'zh-CN', 'zh-TW', 'ko-KR'] as const) {
      const table = WORD_KINSOKU_TABLES[lang];
      const forbidden = table.start.includes(mark);
      expect(lines([ideographs, mark], language(lang)), lang)
        .toEqual(forbidden ? [ideographs.slice(0, -1), `漢${mark}`] : [ideographs, mark]);
      // The number fills the line and has no earlier break: it is cut before
      // the mark (WORD_OVERLONG_TOKEN_EMERGENCY_BREAK).
      expect(lines([full, mark], language(lang)), lang).toEqual([full, mark]);
    }
  });

  it('never runs a glued unit past the band at a table member', () => {
    for (const mark of ['%', '¢', '・', '◽']) {
      for (const runs of [[full, mark], ['abcdefghij\u00a0klmnopqrst', mark], ['xx 1234567\u00a0890123456', `${mark}x`]]) {
        const result = lines(runs);
        expect(result.join('')).toBe(runs.join(''));
        expect(Math.max(...result.map(visible))).toBeLessThanOrEqual(20);
      }
    }
  });
});

describe('a paragraph with kinsoku off', () => {
  it('breaks at the space before a mark of the table', () => {
    for (const mark of ['〃', '）', '、']) {
      expect(lines([`${LEAD}aaaaa ${mark}x`], { settings: { eastAsiaLanguage: 'zh-CN' }, paragraph: { kinsoku: false } }))
        .toEqual([`${LEAD}aaaaa `, `${mark}x`]);
    }
  });
});

describe('deprecated noLineBreaksBefore/After strings', () => {
  it('apply to the document language when no per-language table is given', () => {
    const settings: DocSettings = { noLineBreaksBefore: '」' };
    expect(lines([`${LEAD}aaaaa )x`], { settings })).toEqual([`${LEAD}aaaaa `, ')x']);
    expect(lines([`${LEAD}aaaaa 」x`], { settings })).toEqual([LEAD, 'aaaaa 」x']);
    const korean: DocSettings = { eastAsiaLanguage: 'ko-kr', noLineBreaksAfter: '' };
    expect(lines([`${OPEN}aaaaa ( bbbbbb`], { settings: korean })).toEqual([`${OPEN}aaaaa ( `, 'bbbbbb']);
    // The per-language tables win when both are present.
    const both: DocSettings = { noLineBreaksBefore: '」', kinsokuCustomTables: {} };
    expect(lines([`${LEAD}aaaaa )x`], { settings: both })).toEqual([LEAD, 'aaaaa )x']);
  });
});

describe('placements the tables cannot make legal', () => {
  const full = '12345678901234567890';

  it('breaks before an LB13 mark a custom table leaves out of an overlong word', () => {
    const settings: DocSettings = { kinsokuCustomTables: { noLineBreaksBefore: [{ lang: 'ja-JP', val: '」' }] } };
    expect(lines([full, ')'], { settings })).toEqual([full, ')']);
  });

  it('breaks before a table member in a run of its own in a paragraph with kinsoku off', () => {
    for (const mark of ['%', '¢', '◽']) {
      const result = lines([full, mark], { paragraph: { kinsoku: false }, run: { langEastAsia: 'ja-jp', bold: false } });
      expect(result, mark).toEqual([full, mark]);
    }
  });

  it('pulls the character before a mark in a run of its own down, UAX #14 classes too', () => {
    const ideographs = '漢'.repeat(20);
    expect(lines([ideographs, '﹐'], language('zh-TW'))).toEqual(['漢'.repeat(19), '漢﹐']);
    expect(lines([ideographs, '›'], language('zh-CN'))).toEqual(['漢'.repeat(19), '漢›']);
    expect(lines([ideographs, '’'], language('zh-CN'))).toEqual(['漢'.repeat(19), '漢’']);
  });

  it('keeps a forbidden leader after a tab, which no retraction crosses', () => {
    // `%` may not begin a line in the Japanese table: it keeps its place
    // after the tab, where it fits.
    expect(lines(['xxxxxxxxxxxxxxx\t% x'])).toEqual(['xxxxxxxxxxxxxxx% ', 'x']);
    // `。` after the space could only begin the next line, which the table
    // forbids across the space: the paragraph takes the established layout.
    expect(lines(['xxxxxxxxxxxxxxx\t% 。'])).toEqual(['xxxxxxxxxxxxxxx', '% 。']);
  });

  it('retracts before a glued group rather than at its protected edge', () => {
    const lead = '漢'.repeat(18);
    expect(lines([`${lead}\u00a0漢〃`], language('zh-CN'))).toEqual(['漢'.repeat(17), '漢\u00a0漢〃']);
    expect(lines([`${lead}\u00a0漢￠`])).toEqual(['漢'.repeat(17), '漢\u00a0漢￠']);
    // An authored noBreakHyphen (§17.3.3.18) protects both its edges.
    const run = { noBreakRanges: [{ start: 18, end: 19 }] };
    expect(lines([`${lead}-漢〃`], { ...language('zh-CN'), run })).toEqual(['漢'.repeat(17), '漢-漢〃']);
  });

  it('lets the established table end an overlong noBreakHyphen unit', () => {
    // 30pt band: the Japanese table keeps ¢ from a line start, the
    // established one does not.
    const run = { noBreakRanges: [{ start: 2, end: 3 }], bold: false };
    expect(lines(['5¢-9¢'], { run, section: { pageWidth: 70 } })).toEqual(['5', '¢-9', '¢']);
  });

  it('takes a glue character after a mark in a run of its own into the mark\'s head', () => {
    expect(lines(['漢'.repeat(19), '◽\u2060x'])).toEqual(['漢'.repeat(18), '漢◽\u2060x']);
  });

  it('keeps a ruby cell after a tab in its place only where the established rules do', () => {
    // A 185pt band: the tab ends at 180pt and the cell does not fit after it.
    const tabbed = {
      type: 'text', text: 'xxxxxxxxxxxxxxx\t', bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
      vertAlign: null, hyperlink: null,
    } as unknown as DocParagraph['runs'][number];
    const ruby = { ruby: { text: 'セント', fontSizePt: 6 } };
    const section = { pageWidth: 225 };
    // Nothing retracts past the tab: the cell would stay past the band, so
    // the paragraph takes the established placement, which keeps only a
    // leader its own table names too (`’`, not `¢`).
    expect(lines(['¢'], { leading: [tabbed], run: ruby, section })).toEqual(['xxxxxxxxxxxxxxx', '¢']);
    expect(lines(['’'], { leading: [tabbed], run: ruby, section })).toEqual(['xxxxxxxxxxxxxxx’']);
  });

  it('keeps the established break at spaces inside a narrowed float gap', () => {
    // A 40pt-wide drawing 100pt from the margin: a 100pt and a 60pt gap.
    const drawing = {
      type: 'image', imagePath: 'word/media/image1.png', mimeType: 'image/png', widthPt: 40, heightPt: 100,
      anchor: true, anchorYFromPara: true, anchorYRelativeFrom: 'paragraph', anchorYPt: 0,
      anchorXPt: 100, anchorXFromMargin: true, anchorXRelativeFrom: 'margin',
      wrapMode: 'square', wrapSide: 'bothSides', distTop: 0, distBottom: 0, distLeft: 0, distRight: 0,
    } as unknown as DocParagraph['runs'][number];
    // Left gap 'xxx aaaaa ', right gap ')x': no physical line starts with ')'.
    const physical = layoutLines(['xxx aaaaa )x'], { leading: [drawing] });
    expect(physical).toHaveLength(1);
    const placed = physical[0]!.placements.filter((p): p is TextPlacement => p.kind === 'text');
    expect(placed.map((p) => p.text).join('')).toBe('xxx aaaaa )x');
    expect(placed.at(-1)!.origin.xPt).toBeGreaterThanOrEqual(160);
  });
});

describe('a word moved down with a leader across spaces', () => {
  it('moves only when the word and the leader fit a whole line beside its unit', () => {
    // `yyyyyyyyy )zzzzzz` fits a line: the word goes down with `)`.
    expect(lines(['xxxxx yyyyyyyyy )zzzzzz'], language('ja-JP'))).toEqual(['xxxxx ', 'yyyyyyyyy )zzzzzz']);
    // Thirteen y would not: the line breaks at the space as before.
    expect(lines(['xxxxx yyyyyyyyyyyyy )zzzzzz'], language('ja-JP'))).toEqual(['xxxxx yyyyyyyyyyyyy ', ')zzzzzz']);
  });
});

/** How far a line's ink (trailing U+0020 spaces excluded) runs past the
 * band starting at the 20 pt margin. */
function inkOverflow(line: LineLayout, bandPt: number): number {
  let right = 20;
  for (const placement of line.placements) {
    if (placement.kind !== 'text') continue;
    const trailing = /[ ]*$/u.exec(placement.text)![0].length;
    if (trailing === placement.text.length) continue;
    const share = placement.advancePt / [...placement.text].length;
    right = Math.max(right, placement.origin.xPt + placement.advancePt - trailing * share);
  }
  return right - 20 - bandPt;
}

describe('the established rules lay out what the tables would overflow or cut', () => {
  it('keeps a Latin word whole before spaces and marks on a Korean character grid', () => {
    const options: Options = {
      settings: { eastAsiaLanguage: 'ko-KR' }, paragraph: { overflowPunct: true },
      section: { docGridType: 'linesAndChars', docGridLinePitch: 24, docGridCharSpace: 0 },
    };
    const laid = layoutLines(['abcdefghijklmnop   ›°》'], options);
    expect(lines(['abcdefghijklmnop   ›°》'], options)).toEqual(['abcdefghijklmnop   ', '›°》']);
    // One closing mark may hang past the band (§17.3.1.21), no more.
    for (const line of laid) expect(inkOverflow(line, 200)).toBeLessThanOrEqual(10);
  });

  it('keeps both words whole around a mark pair after a space in compatibility mode 14', () => {
    const options: Options = { settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 14 }, section: { pageWidth: 180 } };
    const result = lines(['hello banana 。¢banana'], options);
    expect(result).toEqual(['hello banana 。', '¢banana']);
    for (const line of layoutLines(['hello banana 。¢banana'], options)) expect(inkOverflow(line, 140)).toBeLessThanOrEqual(0);
  });
});

describe('a Latin word with combining marks', () => {
  it('reads the cut at the base of the last grapheme cluster', () => {
    // A zh-TW document with a ja-JP run: ¢ may not begin a line after the
    // space, and the word before it cannot move; e + U+0301 has no advance
    // of its own. The tables would end the line after the mark, inside the
    // word: the paragraph takes the established placement.
    const options: Options = { settings: { eastAsiaLanguage: 'zh-TW' }, section: { pageWidth: 180 },
      run: { langEastAsia: 'ja-jp' } };
    expect(lines(['ab expe\u0301rience ¢x'], options)).toEqual(['ab expe\u0301rience ', '¢x']);
  });
});

describe('a mark hanging past the band under the tables', () => {
  it('hangs no mark in compatibility mode 15', () => {
    // A left-aligned paragraph hangs no mark (WORD_JUSTIFICATION_PUNCTUATION_HANG):
    // the word before the mark moves down with it (WORD_KINSOKU_TABLES).
    const options: Options = { settings: { eastAsiaLanguage: 'zh-CN', compatibilityMode: 15 },
      paragraph: { overflowPunct: true } };
    expect(lines(['ab hello hello word ’ヾゝ'], options)).toEqual(['ab hello hello ', 'word ’ヾゝ']);
  });

  it('hangs exactly one final mark of the hanging set by its advance in compatibility mode 14', () => {
    const japanese = (compatibilityMode: number): Options => ({
      settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode } as DocSettings,
      paragraph: { overflowPunct: true }, section: { pageWidth: 120 }, run: { langEastAsia: 'ja-jp' },
    });
    // An 80 pt band: 。 after kana hangs one advance in mode 14.
    const hung = layoutLines(['なななななななな。なな'], japanese(14));
    expect(lines(['なななななななな。なな'], japanese(14))).toEqual(['なななななななな。', 'なな']);
    expect(inkOverflow(hung[0]!, 80)).toBe(10);
    // Mode 15 hangs nothing: the mark moves down with the kana before it.
    expect(lines(['なななななななな。なな'], japanese(15))).toEqual(['ななななななな', 'な。なな']);
    // After another mark (zh-TW, kinsoku off): 。 hangs after ╴, which
    // never hangs itself.
    const traditional = (pageWidth: number): Options => ({
      settings: { eastAsiaLanguage: 'zh-TW', compatibilityMode: 14 } as DocSettings,
      paragraph: { overflowPunct: true, kinsoku: false }, section: { pageWidth }, run: { langEastAsia: 'zh-tw' },
    });
    const after = layoutLines(['word word ・╴。'], traditional(160));
    expect(lines(['word word ・╴。'], traditional(160))).toEqual(['word word ・╴。']);
    expect(inkOverflow(after[0]!, 120)).toBe(10);
    for (const line of layoutLines(['word word ・╴。'], traditional(150))) {
      expect(inkOverflow(line, 110)).toBeLessThanOrEqual(0);
    }
    // On a Korean character grid only 】 hangs, ﹒」 inside the band.
    const grid: Options = {
      settings: { eastAsiaLanguage: 'ko-KR', compatibilityMode: 14 } as DocSettings, paragraph: { overflowPunct: true },
      section: { pageWidth: 110, docGridType: 'linesAndChars', docGridLinePitch: 24, docGridCharSpace: 0 },
      run: { langEastAsia: 'ko-kr' },
    };
    const korean = layoutLines(['word ﹒」】'], grid);
    expect(lines(['word ﹒」】'], grid)).toEqual(['word ﹒」】']);
    expect(inkOverflow(korean[0]!, 70)).toBe(10);
    // ％ is no mark the Japanese set hangs: it never runs past the band.
    const percent: Options = { settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 14 } as DocSettings,
      paragraph: { overflowPunct: true }, section: { pageWidth: 100 }, run: { langEastAsia: 'ja-jp' } };
    expect(lines(['word ·％'], percent)).toEqual(['word ', '·％']);
  });

  it('lays out a word glued across ASCII runs on a character grid', () => {
    const grid: Options = {
      settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 } as DocSettings,
      section: { pageWidth: 90, docGridType: 'snapToChars', docGridLinePitch: 24, docGridCharSpace: 0 },
      run: { langEastAsia: 'ja-jp' },
    };
    // The glued member may move its unit down (retractLeadingKinsoku): the
    // pass tracks admissions for it although the text is printable ASCII.
    // The overlong word cut after it makes the paragraph fall back to the
    // established rules, as every word cut does.
    expect(lines(['x ', 'a', 'b', 'c ', 'abcdef'], grid)).toEqual(['x abc ', 'abcde', 'f']);
  });

  it('measures an opening mark moved down as compressed at the line start only under the tables', () => {
    const options: Options = {
      settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 } as DocSettings,
      paragraph: { topLinePunct: true }, section: { pageWidth: 85 }, run: { langEastAsia: 'ja-jp' },
    };
    // A 45 pt band: （ moves down with abcd, the half cell it loses leading
    // the line (§17.3.1.43) making room for both.
    expect(lines(['漢漢漢（abcd xxxx'], options)).toEqual(['漢漢漢', '（abcd ', 'xxxx']);
    // A Latin word cut later makes the paragraph fall back to the established
    // rules, which measure the mark as placed and keep it at the line end.
    expect(lines(['漢漢漢（abcd xxxxx'], options)).toEqual(['漢漢漢（', 'abcd ', 'xxxx', 'x']);
  });

  it('fits text a retraction moves down on a character grid as the line it starts', () => {
    const grid = (docGridType: 'snapToChars' | 'linesAndChars', docGridCharSpace: number): Options => ({
      // Mode 15 widens the cells of a snapToChars grid; mode 14 keeps them.
      settings: { eastAsiaLanguage: 'zh-CN', compatibilityMode: docGridType === 'snapToChars' ? 14 : 15 } as DocSettings,
      section: { pageWidth: 125, docGridType, docGridLinePitch: 24, docGridCharSpace },
    });
    // An 85 pt band: neither the spaces after ‘ nor those before ‖ may end
    // the line. ‘ moves down with its spaces, and on a snapToChars grid the
    // line it starts allocates ‘, the spaces, ‖ and xyz as one Latin block
    // (72 pt at a 18 pt pitch), not by the cells they took after 漢 or
    // each alone.
    expect(lines(['漢‘  ‖xyz'], grid('snapToChars', -4096))).toEqual(['漢', '‘  ‖xyz']);
    expect(lines(['漢‘  ‖xyz'], grid('snapToChars', 4096))).toEqual(['漢', '‘  ‖xyz']);
    expect(lines(['漢‘  ‖xyz'], grid('linesAndChars', -4096))).toEqual(['漢‘  ‖xyz']);
    expect(lines(['漢‘  ‖xyz'], grid('linesAndChars', 4096))).toEqual(['漢', '‘  ‖xyz']);
    // The unit after the moved 《 is a glued group whose last piece is the
    // head of a segment: only that head's cells are allocated, so 《 moves
    // down and leads the group.
    const kana: Options = {
      settings: { compatibilityMode: 15 } as DocSettings, paragraph: { overflowPunct: true, indentLeft: 15 },
      section: { pageWidth: 202, docGridType: 'snapToChars', docGridLinePitch: 24, docGridCharSpace: -4096 },
    };
    expect(lines(['aaaaaa글글中中中カタカナab12', 'abcdef《xxxx◾xxxx・︹｀｡中abcdef-‰ ab﹞'], kana)).toEqual([
      'aaaaaa글글中中', '中カタカナ', 'ab12abcdef', '《xxxx◾xxxx・︹', '｀｡中abcdef-‰ ', 'ab﹞',
    ]);
    // A ruby cell after the moved text, or among it, is placed whole and
    // joins the line's Latin block: ( and its spaces move down with xyz
    // (72 pt at a 18 pt pitch, not 81 pt with the cell allocated alone).
    const ruby = { ruby: { text: 'ア', fontSizePt: 5 } };
    const snap = (pageWidth: number): Options => ({
      settings: { eastAsiaLanguage: 'zh-CN', compatibilityMode: 15 } as DocSettings,
      section: { pageWidth, docGridType: 'snapToChars', docGridLinePitch: 24, docGridCharSpace: -4096 },
    });
    expect(lines(['ab (   ', 'xyz'], { ...snap(115), perRun: [undefined, ruby] })).toEqual(['ab ', '(   xyz']);
    expect(lines(['漢', '(', '   xyz'], { ...snap(115), perRun: [undefined, ruby] })).toEqual(['漢', '(   xyz']);
  });

  it('falls back where a ruby cell after a decomposed letter would be cut from its word', () => {
    // The combining accent is a segment of its own, so the seam before the
    // ruby cell is a break opportunity of the line, not a word continuation.
    expect(lines(['e\u0301', 'a', 'b'], {
      settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 },
      section: { pageWidth: 60 },
      perRun: [{}, { ruby: { text: 'アア', fontSizePt: 6 } }, {}],
    })).toEqual(['e\u0301a', 'b']);
  });

  it('falls back where a ruby cell the tables move down makes a later word wider than its line', () => {
    // The tables start the second line at the ruby cell, where the unit
    // glued to it no longer fits and would be cut inside its word; the
    // established rules start that line one cell later and keep the word.
    const options = (pageWidth: number): Options => ({
      settings: { eastAsiaLanguage: 'ja-JP', compatibilityMode: 15 },
      section: { pageWidth },
      perRun: [{}, { ruby: { text: 'アア', fontSizePt: 6 } }, {}, {}],
    });
    expect(lines(['漢漢漢', 'a', 'ˇ', 'cat'], options(80))).toEqual(['漢漢漢a', 'ˇcat']);
    expect(lines(['漢漢漢', 'a', 'e\u0301', 'lan'], options(80))).toEqual(['漢漢漢a', 'e\u0301lan']);
  });

  it('falls back where a unit only the tables glue is cut at a boundary they forbid', () => {
    // The zh-TW table glues （漢）﹙﹚ into one unit wider than the 40 pt
    // band; its emergency split would end a line after ﹙ and begin the
    // next with ﹚, both of which the table forbids.
    expect(lines(['漢字漢字◾', '（漢', '）﹙﹚'], {
      settings: { eastAsiaLanguage: 'zh-TW', compatibilityMode: 15 },
      section: { pageWidth: 80 },
      run: { langEastAsia: 'zh-tw' },
    })).toEqual(['漢字漢字', '◾（漢）', '﹙﹚']);
  });

  it.each(['\u20DD', '\uFE00'])('reads a line end at the base of its cluster (%j after 『)', (mark) => {
    // 『 may not end a line in the zh-TW table, with a combining mark or a
    // variation selector after it as without.
    const options: Options = {
      settings: { eastAsiaLanguage: 'zh-TW', compatibilityMode: 15 },
      section: { pageWidth: 80 },
      run: { langEastAsia: 'zh-tw' },
    };
    expect(lines(['字', '◾', `『${mark}︵《`, '」'], options)).toEqual(['字◾', `『${mark}︵《」`]);
    // The mark in a run of its own belongs to the same cluster.
    expect(lines(['字', '◾', '『', `${mark}︵《`, '」'], options)).toEqual(['字◾', `『${mark}︵《」`]);
  });
});
