// The characters and the counting shared by the two families of number formats:
// ST_NumberFormat of WordprocessingML (./number-format.ts) and the automatic
// numbers of DrawingML lists (../drawingml-text/list-marker.ts). They stand in
// a module of their own, so that a viewer of sheets or slides does not carry
// the formats only a document has.

/** Inclusive code-point range → array of single-character strings. */
export function rangeChars(fromCp: number, toCp: number): string[] {
  const out: string[] = [];
  for (let cp = fromCp; cp <= toCp; cp++) out.push(String.fromCodePoint(cp));
  return out;
}

// ── Roman numerals ──────────────────────────────────────────────────────────
// §17.18.59 upperRoman/lowerRoman. Classic additive numerals, greedily consumed
// high→low. The four subtractive pairs (CM/CD/XC/XL/IX/IV) are inlined so
// 4/9/40/… render correctly. Values ≥ 4000 have no classical single glyph; Word
// writes repeated M (no vinculum bar), which the greedy 1000→M step reproduces
// (4000 → "MMMM").
export const ROMAN_TABLE: ReadonlyArray<readonly [number, string]> = [
  [1000, 'M'],
  [900, 'CM'],
  [500, 'D'],
  [400, 'CD'],
  [100, 'C'],
  [90, 'XC'],
  [50, 'L'],
  [40, 'XL'],
  [10, 'X'],
  [9, 'IX'],
  [5, 'V'],
  [4, 'IV'],
  [1, 'I'],
];

// Resource policy, not an OOXML numeric limit: one formatted ordinal may emit
// at most 4096 UTF-16 units. Check before repeat/allocation, not after building
// the string. Huge valid section starts can otherwise expand to millions of
// Roman/alphabetic glyphs. Throw rather than silently changing the numbering.
export const MAX_NUMBER_FORMAT_UNITS = 4096;
export function checkNumberFormatSize(units: number): void {
  if (units > MAX_NUMBER_FORMAT_UNITS) {
    throw new RangeError('Number-format output budget exceeded');
  }
}

/** Uppercase roman numerals for a positive integer. Caller guarantees n ≥ 1. */
export function toUpperRoman(n: number): string {
  let out = '';
  let rem = n;
  for (const [value, glyph] of ROMAN_TABLE) {
    const count = Math.floor(rem / value);
    checkNumberFormatSize(out.length + count * glyph.length);
    out += glyph.repeat(count);
    rem %= value;
  }
  return out;
}

// ── Repeat-letter alphabets ─────────────────────────────────────────────────
// §17.18.59 upperLetter/lowerLetter/arabicAlpha/arabicAbjad/russian*/
// thaiLetters/hindiVowels/hindiConsonants (and chicago) share ONE scheme
// (chosung/ganada cycle instead, see cycleAlphabet):
// a fixed ordered character set of size N; the value maps into 1..N, and for
// values > N the SAME character is REPEATED once per full N subtracted (§17.18.59
// "written once and then repeated for each time the size of the set was
// subtracted"). This is Word's letter-column-UNLIKE scheme — NOT base-N. For
// English (N=26): 27 → "aa", 53 → "aaa", 54 → "BBB". Caller guarantees n ≥ 1.
// (hebrew2 is NOT in this family — it appends a ת run instead; see toHebrew2.)
export function repeatAlphabet(n: number, glyphs: readonly string[]): string {
  const size = glyphs.length;
  const repeats = Math.floor((n - 1) / size) + 1;
  const glyph = glyphs[(n - 1) % size];
  checkNumberFormatSize(repeats * glyph.length);
  return glyph.repeat(repeats);
}

// §17.18.59 arabicAlpha "Arabic Alphabet" — positions 1–28 (spec character list).
export const ARABIC_ALPHA: readonly string[] = [
  'أ', 'ب', 'ت', 'ث', 'ج', 'ح', 'خ', 'د',
  'ذ', 'ر', 'ز', 'س', 'ش', 'ص', 'ض', 'ط',
  'ظ', 'ع', 'غ', 'ف', 'ق', 'ك', 'ل', 'م',
  'ن', 'ه', 'و', 'ي',
];

// §17.18.59 arabicAbjad "Arabic Abjad Numerals" — positions 1–28 (spec list).
export const ARABIC_ABJAD: readonly string[] = [
  'أ', 'ب', 'ج', 'د', 'ه', 'و', 'ز', 'ح',
  'ط', 'ي', 'ك', 'ل', 'م', 'ن', 'س', 'ع',
  'ف', 'ص', 'ق', 'ر', 'ش', 'ت', 'ث', 'خ',
  'ذ', 'ض', 'غ', 'ظ',
];

// §17.18.59 hebrew2 "Hebrew Alphabet" — positions 1–22 (spec list, note the
// non-contiguous ranges: aleph..yod, then kaf/lamed/mem, nun..ayin, pe, tsadi..tav).
export const HEBREW_ALPHABET: readonly string[] = [
  'א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ז', 'ח',
  'ט', 'י', // 1–10 aleph..yod
  'כ', 'ל', 'מ', // kaf, lamed, mem
  'נ', 'ס', 'ע', // nun, samekh, ayin
  'פ', // pe
  'צ', 'ק', 'ר', 'ש', 'ת', // tsadi, qof, resh, shin, tav
];

// §17.18.59 thaiLetters — positions 1–41 (spec: U+0E01, U+0E02, U+0E04,
// U+0E07–U+0E23, U+0E25, U+0E27–U+0E2E — the Thai consonants minus a few).
export const THAI_LETTERS: readonly string[] = [
  'ก', 'ข', 'ค',
  ...rangeChars(0x0E07, 0x0E23),
  'ล',
  ...rangeChars(0x0E27, 0x0E2E),
];

// §17.18.59 decimalEnclosedCircle "Decimal Numbers Enclosed in a Circle": the
// spec tables 1–20 → U+2460–U+2473 (①..⑳) and states that "for values greater
// than the size of the set, the items fall back to the decimal format" (its
// example: …, ⑲, ⑳, 21, …). Unicode does carry follow-on enclosed-number blocks
// (㉑..㉟ U+3251–U+325F, ㊱..㊿ U+32B1–U+32BF), but neither §17.18.59 nor the
// Word implementation notes ([MS-OE376] §2.1.580, which records this section's
// sibling deviations in detail) documents Word continuing the circled sequence
// past 20 — so we stay with the specified decimal fallback at 21+ until primary
// evidence (real Word output or an implementation note) shows otherwise. Caller
// guarantees n ≥ 1.
export function toEnclosedCircle(n: number): string {
  return n <= 20 ? String.fromCodePoint(0x2460 + (n - 1)) : String(n);
}

// ── Positional digit substitution ───────────────────────────────────────────
// §17.18.59 decimalFullWidth/thaiNumbers/hindiNumbers/ideographDigital/… : a
// base-10 positional system with a fixed 10-glyph digit set (index 0 is the zero
// glyph). The displayed text is the decimal string with each ASCII digit swapped
// for its glyph. Caller guarantees n ≥ 1 (n=0 also renders fine — "zeroGlyph").
export function toPositionalDigits(n: number, digits: readonly string[]): string {
  return String(n)
    .split('')
    .map((d) => digits[d.charCodeAt(0) - 0x30])
    .join('');
}

// Digit sets for the positional formats, index 0 = zero glyph … index 9.
// Full-width Arabic ０–９ (§17.18.59 decimalFullWidth, U+FF10–U+FF19).
export const DIGITS_FULLWIDTH: readonly string[] = rangeChars(0xff10, 0xff19);
// Thai numerals ๐–๙ (§17.18.59 thaiNumbers, U+0E50–U+0E59).
export const DIGITS_THAI: readonly string[] = rangeChars(0x0e50, 0x0e59);
// Hindi (Devanagari) numerals ०–९ (§17.18.59 hindiNumbers, U+0966–U+096F).
export const DIGITS_HINDI: readonly string[] = rangeChars(0x0966, 0x096f);
// taiwaneseDigital: CJK numerals with zero = ○ (U+25CB) (§17.18.59).
export const DIGITS_TAIWANESE: readonly string[] = [
  '○', '一', '二', '三', '四', '五', '六', '七',
  '八', '九',
];

/** A-Z, built once for the letter converters. */
export const LATIN_UPPER: readonly string[] = Array.from({ length: 26 }, (_, i) =>
  String.fromCharCode(0x41 + i),
);

// ── chineseCounting / taiwaneseCounting (十-prefix positional) ───────────────
// §17.18.59 chineseCounting: NOT the myriad grouping system. It is base-10
// positional with ONE special rule for the tens place: "Divide the value by 10
// and write the symbol for the remainder. If the quotient is less than 10, write
// 十 to the left of the symbol." So the 十 tens-word appears ONLY while the
// running quotient is a single digit — i.e. for 2-digit values (10–99). For
// values ≥ 100 the top quotient is ≥ 10, so the rule never fires and the number
// renders as pure positional digit substitution (with 〇 for zero).
// Verified against §17.18.59 examples: 10 → 十, 11 → 十一, 20 → 二十, 99 → 九十九,
// 100 → 一〇〇, 101 → 一〇一.
export function toChineseCounting(n: number, digits: readonly string[]): string {
  // digits[0] is the zero glyph (〇 for chineseCounting, ○ for taiwaneseCounting).
  if (n < 10) return digits[n];
  const TEN = '十'; // 十
  if (n < 100) {
    const tens = Math.floor(n / 10);
    const ones = n % 10;
    // Leading-one elision: 10–19 → 十… (no 一 before 十). 20+ → <digit>十.
    const head = tens === 1 ? TEN : digits[tens] + TEN;
    return ones === 0 ? head : head + digits[ones];
  }
  // ≥ 100: pure positional digit substitution (the 十 rule no longer applies).
  return toPositionalDigits(n, digits);
}
