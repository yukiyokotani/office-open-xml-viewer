import { bidiClass, getDefaultBidiEngine } from '@silurus/ooxml-core/internal/bidi-line';

/** The bidi facts of a paragraph's joined text, per UTF-16 unit
 * (LIBREOFFICE_PARAGRAPH_BIDI). */
export interface ParagraphBidiText {
  /** Whether the unit takes the complex-script slot. */
  readonly complex: Uint8Array;
  /** The resolved UAX #9 level of the unit. */
  readonly levels: Uint8Array;
}

/** {@link ParagraphBidiText}, and where the run being appended starts in it. */
export interface ComplexSlots {
  readonly bidi: ParagraphBidiText;
  readonly start: number;
}

/** The text of one run, or of a field: a page number or a note mark
 * (`number`), or other text. */
export interface BidiPart {
  readonly text: string;
  readonly field?: 'number' | 'text';
}

/** {@link ParagraphBidiText} of the joined `parts` of a paragraph. A field is
 * one neutral character there; the text in it has levels of its own above
 * that character's. The slot is
 * that of the text of right-to-left level runs, and of raised left-to-right
 * ones without a left-to-right letter (numbers beside right-to-left text). */
export function paragraphBidiText(parts: readonly BidiPart[], baseRtl: boolean): ParagraphBidiText {
  const full = parts.map(({ text }) => text).join('');
  const engine = getDefaultBidiEngine();
  const { levels } = engine.computeLevels(
    parts.map(({ text, field }) => (field ? '\ufffc'.repeat(text.length) : text)).join(''), baseRtl ? 'rtl' : 'ltr');
  let at = 0;
  for (const { text, field } of parts) {
    const base = levels[at]!;
    if (field === 'text' && text.length > 0) {
      const odd = base & 1;
      engine.computeLevels(text, odd ? 'rtl' : 'ltr').levels
        .forEach((level, index) => { levels[at + index] = level === 255 ? level : level + base - odd; });
    }
    at += text.length;
  }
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
  return { complex, levels };
}

/** `word`, standing at `cursor` of its run's text, cut where the slot changes,
 * each part with its place in the paragraph's text. */
export function complexSlotSlices(
  { bidi, start: origin }: ComplexSlots, cursor: number, word: string,
): readonly Readonly<{ text: string; complex: boolean; start: number }>[] {
  const slices: { text: string; complex: boolean; start: number }[] = [];
  const at = origin + cursor;
  for (let start = 0; start < word.length;) {
    const complex = bidi.complex[at + start];
    let end = start + 1;
    while (end < word.length && bidi.complex[at + end] === complex) end += 1;
    slices.push({ text: word.slice(start, end), complex: complex === 1, start: at + start });
    start = end;
  }
  return slices;
}
