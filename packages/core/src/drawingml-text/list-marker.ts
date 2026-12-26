// List marker labels (ECMA-376 §21.1.2.4), shared by the renderers (paint) and
// the PPTX font requests (which scripts a marker's text proves for its family).
import type { Bullet } from '../types/common.js';
import {
  ARABIC_ABJAD, ARABIC_ALPHA, DIGITS_FULLWIDTH, DIGITS_HINDI, DIGITS_TAIWANESE, DIGITS_THAI, HEBREW_ALPHABET,
  LATIN_UPPER, rangeChars, repeatAlphabet, THAI_LETTERS, toChineseCounting, toEnclosedCircle, toPositionalDigits,
  toUpperRoman,
} from '../text/number-alphabets.js';

// The independent vowels U+0905–U+0914 of hindiAlpha, and the consonants of
// hindiAlpha1: U+0915–U+0939 without the three that only transcribe other
// languages (U+0929, U+0931, U+0934).
const HINDI_VOWELS = rangeChars(0x0905, 0x0914);
const HINDI_CONSONANTS = rangeChars(0x0915, 0x0939).filter((char) => !'\u0929\u0931\u0934'.includes(char));

/** The scheme of an ST_TextAutonumberScheme value, and what stands around it. */
const SCHEME = /^(.+?)(Plain|Period|ParenR|ParenBoth|Minus)$/;

/**
 * Format an autoNum bullet label from a counter value and OOXML numType
 * (ECMA-376 §20.1.10.61, ST_TextAutonumberScheme). The standard names the
 * schemes without defining their numbers: these are the ones PowerPoint for
 * Windows prints. An unknown scheme counts as `arabicPeriod`.
 */
export function formatAutoNum(counter: number, numType: string): string {
  const [, scheme = '', around = 'Period'] = SCHEME.exec(numType) ?? [];
  const digits = String(counter);
  const number = counter >= 1 ? schemeNumber(counter, scheme) ?? digits : digits;
  switch (around) {
    case 'Plain': return number;
    case 'ParenR': return `${number})`;
    case 'ParenBoth': return `(${number})`;
    case 'Minus': return `${number}-`;
    // The double-byte schemes have a double-byte full stop.
    default: return number + (scheme === 'arabicDb' || scheme === 'ea1JpnChsDb' ? '\uff0e' : '.');
  }
}

/** Letters begin anew after 780 numbers, those of Arabic and Hebrew after 392. */
const wrap = (n: number, size: number): number => (n - 1) % size + 1;

function schemeNumber(n: number, scheme: string): string | undefined {
  switch (scheme) {
    case 'alphaLc': return repeatAlphabet(wrap(n, 780), LATIN_UPPER).toLowerCase();
    case 'alphaUc': return repeatAlphabet(wrap(n, 780), LATIN_UPPER);
    case 'romanLc': return toUpperRoman(n).toLowerCase();
    case 'romanUc': return toUpperRoman(n);
    case 'arabicDb': return toPositionalDigits(n, DIGITS_FULLWIDTH);
    case 'circleNumDb': return toEnclosedCircle(n);
    // Ten glyphs of Wingdings, which begin anew: 11 is 1 again.
    case 'circleNumWdBlack': return String.fromCharCode(0x2775 + wrap(n, 10));
    case 'circleNumWdWhite': return String.fromCharCode(0x277f + wrap(n, 10));
    case 'ea1Chs': return toChineseCounting(n, DIGITS_TAIWANESE);
    case 'ea1Cht': return n < 20 ? toChineseCounting(n, DIGITS_TAIWANESE) : toPositionalDigits(n, DIGITS_TAIWANESE);
    case 'ea1JpnKor':
    case 'ea1JpnChsDb': return toPositionalDigits(n, DIGITS_TAIWANESE);
    case 'arabic1': return repeatAlphabet(wrap(n, 392), ARABIC_ALPHA);
    case 'arabic2': return repeatAlphabet(wrap(n, 392), ARABIC_ABJAD);
    // Unlike the document format hebrew2, the repeated last letter leads.
    case 'hebrew2': {
      const rest = wrap(n, 392) - 1;
      return '\u05ea'.repeat(Math.floor(rest / 22)) + HEBREW_ALPHABET[rest % 22];
    }
    // PowerPoint repeats the last letter once more from its second round on (82,
    // 123, …); no other scheme does.
    case 'thaiAlpha': {
      const value = wrap(n, 780);
      const last = value > THAI_LETTERS.length && value % THAI_LETTERS.length === 0;
      return repeatAlphabet(last ? value + THAI_LETTERS.length : value, THAI_LETTERS);
    }
    case 'thaiNum': return toPositionalDigits(n, DIGITS_THAI);
    case 'hindiAlpha': return repeatAlphabet(wrap(n, 780), HINDI_VOWELS);
    case 'hindiAlpha1': return repeatAlphabet(wrap(n, 780), HINDI_CONSONANTS);
    case 'hindiNum': return toPositionalDigits(n, DIGITS_HINDI);
    default: return undefined;
  }
}

/** The running list of each level: its scheme and start, and its last number. */
export type DrawingMlListNumbers = Map<number, { list: string; last: number }>;

/**
 * The marker label of a paragraph, advancing `numbers`. '' without a character
 * or number marker, and for a paragraph without content: PowerPoint and Excel
 * draw no marker there and do not count it, so a blank line between "1." and
 * "2." keeps the sequence going.
 *
 * ECMA-376 does not state how the numbers run; PowerPoint's and Excel's PDFs
 * agree: a bullet or a paragraph without a marker ends the lists of its own
 * level and those below it, a number those below it only; another scheme or
 * another start begins a new list.
 */
export function drawingMlListLabel(
  bullet: Bullet | undefined, lvl: number, hasContent: boolean, numbers: DrawingMlListNumbers,
): string {
  const numbered = bullet?.type === 'autoNum';
  if (numbered && !hasContent) return '';
  for (const level of numbers.keys()) if (level > lvl || (level === lvl && !numbered)) numbers.delete(level);
  if (!numbered) return bullet?.type === 'char' && hasContent ? bullet.char : '';
  const start = bullet.startAt ?? 1;
  const list = `${bullet.numType} ${start}`;
  const running = numbers.get(lvl);
  const last = running?.list === list ? running.last + 1 : start;
  numbers.set(lvl, { list, last });
  return formatAutoNum(last, bullet.numType);
}
