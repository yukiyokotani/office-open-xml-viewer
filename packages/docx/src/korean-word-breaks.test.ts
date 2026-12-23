import { beforeAll, describe, expect, it } from 'vitest';
import type { DocxDocumentModel } from './types.js';
import {
  initParser, lineText, paragraphLayouts, parse, r, runs, type Options,
} from './test-support/one-paragraph-layout.test-support.js';

// WORD_KOREAN_WORD_BREAKS through the parser and the production layout. Every
// character of the probe font, U+0020 included, is one cell wide.

beforeAll(initParser);

const KO = '<w:lang w:eastAsia="ko-KR"/>';
const JA = '<w:lang w:eastAsia="ja-JP"/>';
const NO_AUTOSPACE = '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>';

interface Settings extends Options {
  readonly autoSpace?: boolean;
  /** Changes the parsed model before it is laid out. */
  readonly model?: (model: DocxDocumentModel) => void;
}

/** The lines of `content` (runs, or the text of one) in a band of `cells`
 * characters, `/` between them, U+0020 at their ends left out. */
function set(cells: number, content: string, { model: change, autoSpace, ...options }: Settings = {}): string {
  const model = parse(content.startsWith('<') ? content : r(content),
    { eastAsia: 'ko-KR', widthPt: cells * 10, ...options, paragraphProperties: (autoSpace ? '' : NO_AUTOSPACE) + (options.paragraphProperties ?? '') });
  change?.(model);
  return paragraphLayouts(model)[0]!.lines.map((line) => lineText(line).replace(/ +$/u, '')).join('/');
}

const MIXED = '한글漢字 한글漢字漢字 한글과漢字를 섞어쓴 大韓民國(대한민국) 문서';
const MARKS = '가나「한국어」와、문서。끝（가나）다라：마바！사아';

describe('WORD_KOREAN_WORD_BREAKS', () => {
  it('ends a line of a Korean run at spaces only', () => {
    expect(set(10, MIXED)).toBe('한글漢字/한글漢字漢字/한글과漢字를 섞어쓴/大韓民國(대한민국)/문서');
    // Han alone, digits and letters beside Hangul, kana, jamo, marks.
    expect(set(6, 'ab 漢字漢字 漢字')).toBe('ab/漢字漢字/漢字');
    expect(set(8, '가나 2025년3월에 AI기술로 かなカナ를')).toBe('가나/2025년3월에/AI기술로/かなカナ를');
    expect(set(7, 'ㄱㄴ ㄷㄹㅁㅂ 가나 「한국」를 가①나')).toBe('ㄱㄴ ㄷㄹㅁㅂ/가나/「한국」를/가①나');
    expect(set(5, '가나다\u3000라마바 사')).toBe('가나다\u3000/라마바 사');
  });

  it.each(['ja-JP', 'zh-CN', undefined])('keeps only Hangul together in a run whose language is %s', (eastAsia) => {
    expect(set(6, '가나 다라마바사', { eastAsia })).toBe('가나/다라마바사');
    expect(set(10, MIXED, { eastAsia })).toBe('한글漢字 한글漢字漢/字 한글과漢字를/섞어쓴 大韓民國/(대한민국) 문서');
    expect(set(7, MARKS, { eastAsia })).toBe('가나「한국어」/와、문서。끝/（가나）다라：/마바！사아');
  });

  it('goes by the language of the run, not by that of the document', () => {
    for (const eastAsia of ['ko-KR', 'ja-JP', undefined]) {
      expect(set(5, r('가나 漢字漢字', KO), { eastAsia }), eastAsia).toBe('가나/漢字漢字');
      expect(set(5, r('가나 漢字漢字', JA), { eastAsia }), eastAsia).toBe('가나 漢字/漢字');
    }
  });

  it('holds across runs, and changes where the language does', () => {
    for (let cells = 2; cells <= 12; cells += 1) {
      for (const text of [MIXED, MARKS]) {
        for (const eastAsia of ['ko-KR', 'ja-JP']) {
          const parts = text.match(/.{1,3}/gsu)!;
          expect(set(cells, runs(parts), { eastAsia }), `${eastAsia} ${cells}`).toBe(set(cells, text, { eastAsia }));
        }
      }
    }
    expect(set(5, r('ab 漢字', KO) + r('漢字漢', JA))).toBe('ab 漢字/漢字漢');
    expect(set(4, r('ab 漢字', KO) + r('漢字漢', JA))).toBe('ab/漢字漢字/漢');
    // Hangul of a Japanese run goes on with the Korean word before it.
    expect(set(5, r('ab 漢字', KO) + r('가나', JA))).toBe('ab/漢字가나');
    // A zero width space at a seam is a break as inside a run.
    for (const parts of [['가나\u200b다라마 바'], ['가나\u200b', '다라마 바']]) {
      expect(set(5, runs(parts))).toBe('가나\u200b/다라마 바');
    }
  });

  it('cuts a word wider than its line at the last character that fits, whatever leads the next line', () => {
    expect(set(5, '가나 다라마바사아 자')).toBe('가나/다라마바사/아 자');
    expect(set(3, MARKS)).toBe('가나「/한국어/」와、/문서。/끝（가/나）다/라：마/바！사/아');
    expect(set(11, MARKS)).toBe('가나「한국어」와、문서/。끝（가나）다라：마바/！사아');
    // An ASCII mark after Hangul too, unlike one that ends Japanese text.
    expect(set(9, '大韓民國(대한민국) 문서')).toBe('大韓民國(대한민국/) 문서');
  });

  it('takes the established rules after a line end the table forbids, as other text does', () => {
    // The table of the Korean document lets 、 and 。 lead a line; Word does not
    // in a Japanese run (a control at three cells: 와、/문서。/끝).
    expect(set(3, r('나「한국어」와、문서。끝', JA))).toContain('/와、/문서。/끝');
  });

  it('moves whole in a justified line, whose spaces shrink for it as for a Latin word', () => {
    const paragraphProperties = '<w:jc w:val="both"/>';
    expect(set(10.5, '가 나 다 라 마바사 자차', { paragraphProperties })).toBe('가 나 다 라 마바사/자차');
    expect(set(10.5, 'a b c d efg hi', { paragraphProperties })).toBe('a b c d efg/hi');
  });

  it('breaks after a dash where a Latin word does', () => {
    expect(set(6, '가나 다라-마바 사')).toBe('가나 다라-/마바 사');
    expect(set(6, '가나 다라-마바 사', { compatibilityMode: 14, settings: '<w:characterSpacingControl w:val="compressPunctuation"/>' }))
      .toBe('가나/다라-마바/사');
  });

  it('breaks between any two characters with w:wordWrap off', () => {
    const paragraphProperties = '<w:wordWrap w:val="0"/>';
    expect(set(5, '가나다라마바사 漢字漢字', { paragraphProperties })).toBe('가나다라마/바사 漢字/漢字');
    // Under the Korean table (WORD_KINSOKU_TABLES), which 、 is no member of.
    expect(set(5, '가나다라마）바사', { paragraphProperties })).toBe('가나다라/마）바사');
    expect(set(5, '가나다라（마바사', { paragraphProperties })).toBe('가나다라/（마바사');
    expect(set(5, '가나다라마、바사', { paragraphProperties })).toBe('가나다라마/、바사');
  });

  it('gives an AutoFit cell the width of its longest word unless w:wordWrap is off', () => {
    const word = '가나漢字漢字다라';
    const cell = { table: true, autoFit: true };
    expect(set(3, `${word} 가`, cell)).toBe(`${word}/가`);
    expect(set(3, `${word} 가`, { ...cell, paragraphProperties: '<w:wordWrap w:val="0"/>' })).toBe('가나漢/字漢字/다라/가');
    expect(set(3, word, { ...cell, eastAsia: 'ja-JP' })).toBe('가나漢/字漢字/다라');
    // The automatic gaps inside the word count.
    expect(set(3, '제12조AI기술 가', { ...cell, autoSpace: true })).toBe('제12조AI기술/가');
  });

  it('leaves the text of an OpenDocument file as it was', () => {
    const model = (document: DocxDocumentModel) => {
      document.settings = { ...document.settings, __plainTableRowPagination: true } as DocxDocumentModel['settings'];
    };
    expect(set(5, '가나 다라마바사 자', { model })).toBe('가나 다라/마바사 자');
  });
});
