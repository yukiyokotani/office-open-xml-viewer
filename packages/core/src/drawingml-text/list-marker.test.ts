import { describe, expect, it } from 'vitest';
import { listNumberScalars } from '../fonts/list-number-scalars.js';
import { collectFontDemandScalars } from '../fonts/scalar-demand.js';
import { formatAutoNum } from './list-marker.js';

// What PowerPoint for Windows prints for these numbers.
const VALUES = [1, 2, 9, 10, 11, 20, 21, 23, 27, 28, 45, 53, 99, 100, 101, 110, 1234];
const PRINTED: Record<string, string> = {
  alphaLcParenBoth:
    '(a) (b) (i) (j) (k) (t) (u) (w) (aa) (bb) (ss) (aaa) (uuuu) (vvvv) (wwww) (fffff) (llllllllllllllllll)',
  alphaUcParenBoth:
    '(A) (B) (I) (J) (K) (T) (U) (W) (AA) (BB) (SS) (AAA) (UUUU) (VVVV) (WWWW) (FFFFF) (LLLLLLLLLLLLLLLLLL)',
  alphaLcParenR: 'a) b) i) j) k) t) u) w) aa) bb) ss) aaa) uuuu) vvvv) wwww) fffff) llllllllllllllllll)',
  alphaUcParenR: 'A) B) I) J) K) T) U) W) AA) BB) SS) AAA) UUUU) VVVV) WWWW) FFFFF) LLLLLLLLLLLLLLLLLL)',
  alphaLcPeriod: 'a. b. i. j. k. t. u. w. aa. bb. ss. aaa. uuuu. vvvv. wwww. fffff. llllllllllllllllll.',
  alphaUcPeriod: 'A. B. I. J. K. T. U. W. AA. BB. SS. AAA. UUUU. VVVV. WWWW. FFFFF. LLLLLLLLLLLLLLLLLL.',
  arabicParenBoth: '(1) (2) (9) (10) (11) (20) (21) (23) (27) (28) (45) (53) (99) (100) (101) (110) (1234)',
  arabicParenR: '1) 2) 9) 10) 11) 20) 21) 23) 27) 28) 45) 53) 99) 100) 101) 110) 1234)',
  arabicPeriod: '1. 2. 9. 10. 11. 20. 21. 23. 27. 28. 45. 53. 99. 100. 101. 110. 1234.',
  arabicPlain: '1 2 9 10 11 20 21 23 27 28 45 53 99 100 101 110 1234',
  romanLcParenBoth:
    '(i) (ii) (ix) (x) (xi) (xx) (xxi) (xxiii) (xxvii) (xxviii) (xlv) (liii) (xcix) (c) (ci) (cx) (mccxxxiv)',
  romanUcParenBoth:
    '(I) (II) (IX) (X) (XI) (XX) (XXI) (XXIII) (XXVII) (XXVIII) (XLV) (LIII) (XCIX) (C) (CI) (CX) (MCCXXXIV)',
  romanLcParenR: 'i) ii) ix) x) xi) xx) xxi) xxiii) xxvii) xxviii) xlv) liii) xcix) c) ci) cx) mccxxxiv)',
  romanUcParenR: 'I) II) IX) X) XI) XX) XXI) XXIII) XXVII) XXVIII) XLV) LIII) XCIX) C) CI) CX) MCCXXXIV)',
  romanLcPeriod: 'i. ii. ix. x. xi. xx. xxi. xxiii. xxvii. xxviii. xlv. liii. xcix. c. ci. cx. mccxxxiv.',
  romanUcPeriod: 'I. II. IX. X. XI. XX. XXI. XXIII. XXVII. XXVIII. XLV. LIII. XCIX. C. CI. CX. MCCXXXIV.',
  circleNumDbPlain: '① ② ⑨ ⑩ ⑪ ⑳ 21 23 27 28 45 53 99 100 101 110 1234',
  circleNumWdBlackPlain: '❶ ❷ ❾ ❿ ❶ ❿ ❶ ❸ ❼ ❽ ❺ ❸ ❾ ❿ ❶ ❿ ❹',
  circleNumWdWhitePlain: '➀ ➁ ➈ ➉ ➀ ➉ ➀ ➂ ➆ ➇ ➄ ➂ ➈ ➉ ➀ ➉ ➃',
  arabicDbPeriod: '１． ２． ９． １０． １１． ２０． ２１． ２３． ２７． ２８． ４５． ５３． ９９． １００． １０１． １１０． １２３４．',
  arabicDbPlain: '１ ２ ９ １０ １１ ２０ ２１ ２３ ２７ ２８ ４５ ５３ ９９ １００ １０１ １１０ １２３４',
  ea1ChsPeriod: '一. 二. 九. 十. 十一. 二十. 二十一. 二十三. 二十七. 二十八. 四十五. 五十三. 九十九. 一○○. 一○一. 一一○. 一二三四.',
  ea1ChsPlain: '一 二 九 十 十一 二十 二十一 二十三 二十七 二十八 四十五 五十三 九十九 一○○ 一○一 一一○ 一二三四',
  ea1ChtPeriod: '一. 二. 九. 十. 十一. 二○. 二一. 二三. 二七. 二八. 四五. 五三. 九九. 一○○. 一○一. 一一○. 一二三四.',
  ea1ChtPlain: '一 二 九 十 十一 二○ 二一 二三 二七 二八 四五 五三 九九 一○○ 一○一 一一○ 一二三四',
  ea1JpnChsDbPeriod: '一． 二． 九． 一○． 一一． 二○． 二一． 二三． 二七． 二八． 四五． 五三． 九九． 一○○． 一○一． 一一○． 一二三四．',
  ea1JpnKorPlain: '一 二 九 一○ 一一 二○ 二一 二三 二七 二八 四五 五三 九九 一○○ 一○一 一一○ 一二三四',
  ea1JpnKorPeriod: '一. 二. 九. 一○. 一一. 二○. 二一. 二三. 二七. 二八. 四五. 五三. 九九. 一○○. 一○一. 一一○. 一二三四.',
  arabic1Minus:
    '\u0623- \u0628- \u0630- \u0631- \u0632- \u0641- \u0642- \u0644- \u0648- \u064a- \u0638\u0638- \u0646\u0646- \u0636\u0636\u0636\u0636- \u0637\u0637\u0637\u0637- \u0638\u0638\u0638\u0638- \u0647\u0647\u0647\u0647- \u0628\u0628\u0628-',
  arabic2Minus:
    '\u0623- \u0628- \u0637- \u064a- \u0643- \u0631- \u0634- \u062b- \u063a- \u0638- \u0641\u0641- \u0630\u0630- \u0633\u0633\u0633\u0633- \u0639\u0639\u0639\u0639- \u0641\u0641\u0641\u0641- \u0636\u0636\u0636\u0636- \u0628\u0628\u0628-',
  hebrew2Minus:
    '\u05d0- \u05d1- \u05d8- \u05d9- \u05db- \u05e8- \u05e9- \u05ea\u05d0- \u05ea\u05d4- \u05ea\u05d5- \u05ea\u05ea\u05d0- \u05ea\u05ea\u05d8- \u05ea\u05ea\u05ea\u05ea\u05db- \u05ea\u05ea\u05ea\u05ea\u05dc- \u05ea\u05ea\u05ea\u05ea\u05de- \u05ea\u05ea\u05ea\u05ea\u05ea- \u05ea\u05ea\u05e0-',
  thaiAlphaPeriod: 'ก. ข. ฌ. ญ. ฎ. ท. ธ. บ. พ. ฟ. งง. ฏฏ. ดดด. ตตต. ถถถ. ฟฟฟ. คคคคคคคคคคคค.',
  thaiAlphaParenR: 'ก) ข) ฌ) ญ) ฎ) ท) ธ) บ) พ) ฟ) งง) ฏฏ) ดดด) ตตต) ถถถ) ฟฟฟ) คคคคคคคคคคคค)',
  thaiAlphaParenBoth: '(ก) (ข) (ฌ) (ญ) (ฎ) (ท) (ธ) (บ) (พ) (ฟ) (งง) (ฏฏ) (ดดด) (ตตต) (ถถถ) (ฟฟฟ) (คคคคคคคคคคคค)',
  thaiNumPeriod: '๑. ๒. ๙. ๑๐. ๑๑. ๒๐. ๒๑. ๒๓. ๒๗. ๒๘. ๔๕. ๕๓. ๙๙. ๑๐๐. ๑๐๑. ๑๑๐. ๑๒๓๔.',
  thaiNumParenR: '๑) ๒) ๙) ๑๐) ๑๑) ๒๐) ๒๑) ๒๓) ๒๗) ๒๘) ๔๕) ๕๓) ๙๙) ๑๐๐) ๑๐๑) ๑๑๐) ๑๒๓๔)',
  thaiNumParenBoth: '(๑) (๒) (๙) (๑๐) (๑๑) (๒๐) (๒๑) (๒๓) (๒๗) (๒๘) (๔๕) (๕๓) (๙๙) (๑๐๐) (๑๐๑) (๑๑๐) (๑๒๓๔)',
  hindiAlphaPeriod:
    'अ. आ. ऍ. ऎ. ए. ईई. उउ. ऋऋ. एए. ऐऐ. ऑऑऑ. उउउउ. इइइइइइइ. ईईईईईईई. उउउउउउउ. ऒऒऒऒऒऒऒ. ऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊऊ.',
  hindiNumPeriod: '१. २. ९. १०. ११. २०. २१. २३. २७. २८. ४५. ५३. ९९. १००. १०१. ११०. १२३४.',
  hindiNumParenR: '१) २) ९) १०) ११) २०) २१) २३) २७) २८) ४५) ५३) ९९) १००) १०१) ११०) १२३४)',
  hindiAlpha1Period: 'क. ख. झ. ञ. ट. न. प. ब. र. ल. टट. धध. शशश. षषष. ससस. जजजज. ठठठठठठठठठठठठठठ.',
};

describe('formatAutoNum', () => {
  it.each(Object.entries(PRINTED))('writes %s as PowerPoint does', (scheme, printed) => {
    expect(VALUES.map((value) => formatAutoNum(value, scheme))).toEqual(printed.split(' '));
  });

  it('begins the letters anew where PowerPoint does', () => {
    const labels = (scheme: string, ...values: number[]) => values.map((value) => formatAutoNum(value, scheme));
    expect(labels('alphaUcPeriod', 780, 781)).toEqual([`${'Z'.repeat(30)}.`, 'A.']);
    expect(labels('thaiAlphaPeriod', 780, 781)).toEqual([`${'ก'.repeat(20)}.`, 'ก.']);
    expect(labels('thaiAlphaPeriod', 41, 81, 82, 83, 123, 779)).toEqual(['ฮ.', 'ออ.', 'ฮฮฮ.', 'กกก.', 'ฮฮฮฮ.', `${'ฮ'.repeat(20)}.`]);
    expect(labels('hindiAlphaPeriod', 780, 781)).toEqual([`${'ऐ'.repeat(49)}.`, 'अ.']);
    expect(labels('hindiAlpha1Period', 28, 29, 30, 31, 34, 35, 781)).toEqual(['ल.', 'ळ.', 'व.', 'श.', 'ह.', 'कक.', 'क.']);
    expect(labels('arabic1Minus', 392, 393)).toEqual([`${'\u064a'.repeat(14)}-`, '\u0623-']);
    expect(labels('arabic2Minus', 392, 393)).toEqual([`${'\u0638'.repeat(14)}-`, '\u0623-']);
    expect(labels('hebrew2Minus', 392, 393)).toEqual([`${'\u05ea'.repeat(17)}\u05e6-`, '\u05d0-']);
  });

  it('counts an unknown scheme as arabicPeriod, and writes digits where a scheme has no number', () => {
    expect(formatAutoNum(3, 'unknown')).toBe('3.');
    expect(formatAutoNum(3, 'unknownParenR')).toBe('3)');
    expect(formatAutoNum(0, 'romanUcPeriod')).toBe('0.');
    expect(formatAutoNum(-42, 'thaiAlphaParenR')).toBe('-42)');
  });

  it('demands every character it writes', () => {
    for (const scheme of [...Object.keys(PRINTED), 'unknown']) {
      const demanded = new Set(listNumberScalars(scheme));
      for (const value of [-42, 0, ...Array.from({ length: 800 }, (_, i) => i + 1), 3999, 12345, 1_000_000]) {
        const missing = [...formatAutoNum(value, scheme)].filter((char) => !demanded.has(char));
        expect(missing, `${scheme} ${value}`).toEqual([]);
      }
      // 'all' would load every face of every family.
      expect(collectFontDemandScalars([listNumberScalars(scheme)], { budget: 10000 }), scheme).not.toBe('all');
    }
  });
});
