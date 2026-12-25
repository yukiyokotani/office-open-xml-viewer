import { bidiClass, getDefaultBidiEngine } from '@silurus/ooxml-core/internal/bidi-line';

/** The bidi facts of a paragraph's joined text, per UTF-16 unit
 * (LIBREOFFICE_PARAGRAPH_BIDI). */
export interface ParagraphBidiText {
  /** Whether the unit takes the complex-script slot. */
  readonly complex: Uint8Array;
  /** The strong character that stands for the text before the unit, and for
   * the text from the unit on (one entry more than units). */
  readonly before: readonly string[];
  readonly after: readonly string[];
}

/** {@link ParagraphBidiText}, and where the run being appended starts in it. */
export interface ComplexSlots {
  readonly bidi: ParagraphBidiText;
  readonly start: number;
}

const LEFT_TO_RIGHT = '\u200e';
const RIGHT_TO_LEFT = '\u200f';
const ARABIC_LETTER = '\u061c';

/** {@link ParagraphBidiText} of the joined `texts` of a paragraph. The slot is
 * that of the text of right-to-left level runs, and of raised left-to-right
 * ones without a left-to-right letter (numbers beside right-to-left text). */
export function paragraphBidiText(texts: readonly string[], baseRtl: boolean): ParagraphBidiText {
  const full = texts.join('');
  const { levels } = getDefaultBidiEngine().computeLevels(full, baseRtl ? 'rtl' : 'ltr');
  const classes = Array.from(full, (character) => {
    const type = bidiClass(character.codePointAt(0)!);
    return character.length > 1 ? [type, type] : [type];
  }).flat();
  const complex = new Uint8Array(full.length);
  for (let start = 0; start < full.length;) {
    // (255: a format character that rule X9 removes; it parts no level run.)
    let level = levels[start]!;
    let end = start;
    let letter = false;
    for (; end < full.length && (levels[end] === 255 || level === 255 || levels[end] === level); end += 1) {
      if (level === 255) level = levels[end]!;
      letter ||= classes[end] === 'L';
    }
    if (level !== 255 && level > 0 && ((level & 1) === 1 || !letter)) complex.fill(1, start, end);
    start = end;
  }
  // UAX #9 W2, W7 and N1 read the last strong character before a line, and N1
  // the first after it that is strong or a number (a European number is of the
  // direction of the strong character before it, W7).
  const own = baseRtl ? RIGHT_TO_LEFT : LEFT_TO_RIGHT;
  const before = [own];
  for (const [index, type] of classes.entries()) {
    before.push(type === 'L' ? LEFT_TO_RIGHT : type === 'R' ? RIGHT_TO_LEFT : type === 'AL' ? ARABIC_LETTER : before[index]!);
  }
  const after = [own];
  for (let index = classes.length - 1; index >= 0; index -= 1) {
    const type = classes[index];
    after.push(type === 'EN' ? before[index]! : type === 'AN' ? RIGHT_TO_LEFT
      : type === 'L' || type === 'R' || type === 'AL' ? before[index + 1]! : after.at(-1)!);
  }
  return { complex, before, after: after.reverse() };
}

/** `word`, standing at `cursor` of its run's text, cut where the slot changes,
 * each part with its LayoutTextSeg.bidiContext. */
export function complexSlotSlices(
  { bidi, start: origin }: ComplexSlots, cursor: number, word: string,
): readonly Readonly<{ text: string; complex: boolean; context: string }>[] {
  const slices: { text: string; complex: boolean; context: string }[] = [];
  const at = origin + cursor;
  for (let start = 0; start < word.length;) {
    const complex = bidi.complex[at + start];
    let end = start + 1;
    while (end < word.length && bidi.complex[at + end] === complex) end += 1;
    slices.push({
      text: word.slice(start, end), complex: complex === 1,
      context: bidi.before[at + start]! + bidi.after[at + end]!,
    });
    start = end;
  }
  return slices;
}
