import { describe, expect, it } from 'vitest';
import {
  WORD_TOP_LINE_COMPRESSED_PUNCTUATION,
  wordTopLinePunctuationInScope,
  wordTopLinePunctuationLanguage,
} from './layout/line-compatibility.js';
import { layoutStubParagraph } from './test-support/word-space-fit.test-support.js';

describe('WORD_TOP_LINE_PUNCTUATION_COMPRESSION', () => {
  it('names the measured opening marks only', () => {
    for (const mark of '（「『【〔［｛〈《') expect(WORD_TOP_LINE_COMPRESSED_PUNCTUATION.has(mark)).toBe(true);
    for (const mark of '、。，．）」・　“(') expect(WORD_TOP_LINE_COMPRESSED_PUNCTUATION.has(mark)).toBe(false);
  });

  it('keeps to the measured scope', () => {
    const body = {
      story: 'body', headerFooter: false, framed: false, rtl: false, horizontal: true, grid: 'none', positionalTabs: false,
      fields: false, sourceExcluded: false, kashida: false,
    } as const;
    expect(wordTopLinePunctuationInScope(body)).toBe(true);
    expect(wordTopLinePunctuationInScope({ ...body, grid: 'linesAndChars' })).toBe(true);
    expect(wordTopLinePunctuationInScope({ ...body, grid: 'lines' })).toBe(true);
    expect(wordTopLinePunctuationInScope({ ...body, grid: 'snapToChars' })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, story: 'header' })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, story: 'textbox' })).toBe(true);
    expect(wordTopLinePunctuationInScope({ ...body, headerFooter: true })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, framed: true })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, rtl: true })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, kashida: true })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, horizontal: false })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, positionalTabs: true })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, fields: true })).toBe(false);
    expect(wordTopLinePunctuationInScope({ ...body, sourceExcluded: true })).toBe(false);
  });

  it('applies to Chinese, Japanese and Korean runs ([MS-OE376] §2.1.68)', () => {
    for (const language of ['ja-JP', 'zh-CN', 'zh-TW', 'ko-KR', 'ja']) expect(wordTopLinePunctuationLanguage(language)).toBe(true);
    for (const language of [undefined, 'en-US', 'jav-ID']) expect(wordTopLinePunctuationLanguage(language)).toBe(false);
  });

  it('gives a line starting with an opening mark half a cell more room', () => {
    // Bold BIZ UDGothic at 10pt: one-em cells of 10pt. Twenty cells starting
    // with （ in a band 4pt short of them.
    const run = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 10, bold: true } as const;
    const text = `（${'甲'.repeat(19)}${'乙'.repeat(5)}`;
    const firstLine = (topLinePunct: boolean, bandPt: number) => layoutStubParagraph({
      runs: [{ ...run, text }],
      environment: { compatibilityMode: 15, ...(topLinePunct ? { topLinePunct: true } : {}) },
      bandPt,
      justification: 'left',
    })[0]!.map((segment) => segment.text).join('');
    expect(firstLine(true, 196)).toHaveLength(20);
    expect(firstLine(false, 196)).toHaveLength(19);
    // More than half a cell short: the twentieth cell wraps either way.
    expect(firstLine(true, 194)).toHaveLength(19);
  });
});
