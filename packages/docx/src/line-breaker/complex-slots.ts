import { bidiClass, getDefaultBidiEngine } from '@silurus/ooxml-core/internal/bidi-line';

/** The bidi facts of a paragraph's joined text, per UTF-16 unit
 * (LIBREOFFICE_PARAGRAPH_BIDI). */
export interface ParagraphBidiText {
  /** Whether the unit takes the complex-script slot. */
  readonly complex: Uint8Array;
  /** The resolved UAX #9 level of the unit. */
  readonly levels: Uint8Array;
  /** The level of a field's character where its text starts and ends
   * (ParagraphLevelSpan.edges). */
  readonly edges: ReadonlyMap<number, number>;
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
 * that character's. It is resolved in pieces: what stands before its first
 * letter, and then up to a number that follows right-to-left letters.
 * The slot is that of the text of right-to-left level runs, and of raised
 * left-to-right ones without a left-to-right letter (numbers beside
 * right-to-left text). */
export function paragraphBidiText(parts: readonly BidiPart[], baseRtl: boolean): ParagraphBidiText {
  const full = parts.map(({ text }) => text).join('');
  const classes = Array.from(full, (character) => {
    const type = bidiClass(character.codePointAt(0)!);
    return character.length > 1 ? [type, type] : [type];
  }).flat();
  const engine = getDefaultBidiEngine();
  const { levels } = engine.computeLevels(
    parts.map(({ text, field }) => (field ? '\ufffc'.repeat(text.length) : text)).join(''), baseRtl ? 'rtl' : 'ltr');
  const isRtl = (type: string | undefined): boolean => type === 'R' || type === 'AL';
  const edges = new Map<number, number>();
  const leftToRight: [from: number, to: number][] = [];
  let at = 0;
  for (let index = 0; index < parts.length;) {
    const from = at;
    // (A field whose text takes several fonts is several parts.)
    const isField = parts[index]!.field === 'text';
    do at += parts[index++]!.text.length; while (isField && parts[index]?.field === 'text');
    if (!isField || at === from) continue;
    const base = levels[from]!;
    const cuts = [from];
    let letters = false;
    let afterRtl = false;
    for (let unit = from; unit < at; unit += 1) {
      const type = classes[unit]!;
      const strong = type === 'L' || isRtl(type);
      if (strong ? !letters : afterRtl && (type === 'EN' || type === 'AN')) cuts.push(unit);
      if (strong) letters = true;
      if (strong || cuts.at(-1) === unit) afterRtl = isRtl(type);
    }
    for (const [cut, start] of cuts.entries()) {
      const text = full.slice(start, cuts[cut + 1] ?? at);
      const odd = base & 1;
      engine.computeLevels(text, odd ? 'rtl' : 'ltr').levels
        .forEach((level, unit) => { levels[start + unit] = level === 255 ? level : level + base - odd; });
      edges.set(start, base);
    }
    edges.set(at, base);
    if (base === 0) leftToRight.push([from, at]);
  }
  const complex = new Uint8Array(full.length);
  for (let start = 0; start < full.length;) {
    // (255: a format character that rule X9 removes; it parts no level run.)
    let level = levels[start]!;
    let end = start;
    let letter = false;
    for (; end < full.length && !(end > start && edges.has(end)) && (levels[end] === 255 || level === 255 || levels[end] === level); end += 1) {
      if (level === 255) level = levels[end]!;
      letter ||= classes[end] === 'L';
    }
    if (level !== 255 && level > 0 && ((level & 1) === 1 || !letter)) complex.fill(1, start, end);
    start = end;
  }
  // In left-to-right text the marks of a field take the slot between
  // right-to-left letters, and between such a letter and a number after it.
  for (const [from, to] of leftToRight) {
    let after = -1;
    for (let unit = from; unit < to; unit += 1) {
      const type = classes[unit]!;
      if (type !== 'L' && !isRtl(type) && !edges.has(unit)) continue;
      if (after >= 0 && type !== 'L') complex.fill(1, after, unit);
      after = isRtl(type) ? unit : -1;
      if (after >= 0) complex[unit] = 1;
    }
  }
  return { complex, levels, edges };
}

/** `word`, standing at `cursor` of its run's text, cut where the slot changes
 * and at the ends of a field, each part with its place in the paragraph's text. */
export function complexSlotSlices(
  { bidi, start: origin }: ComplexSlots, cursor: number, word: string,
): readonly Readonly<{ text: string; complex: boolean; start: number }>[] {
  const slices: { text: string; complex: boolean; start: number }[] = [];
  const at = origin + cursor;
  for (let start = 0; start < word.length;) {
    const complex = bidi.complex[at + start];
    let end = start + 1;
    while (end < word.length && bidi.complex[at + end] === complex && !bidi.edges.has(at + end)) end += 1;
    slices.push({ text: word.slice(start, end), complex: complex === 1, start: at + start });
    start = end;
  }
  return slices;
}
