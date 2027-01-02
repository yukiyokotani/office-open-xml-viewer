import {
  containsSeaScript, DEFAULT_KINSOKU_RULES, isCjkBreakChar, seaMixedBreakOffsets,
} from '@silurus/ooxml-core/internal/text-breaks';

/** Where a line of a header or footer may break, as offsets of what then begins a line:
 *  after blanks, after a hyphen within a word, and as in a cell in East Asian text and
 *  between the words of Thai, Lao and Khmer. It takes the whole line, as the codes in a
 *  text divide words into runs. */
export function breakOffsets(text: string): number[] {
  const offsets: number[] = [];
  for (const { 0: word, index } of text.matchAll(/[^ ]+/g)) {
    // Blanks at the start of the text stay with its first word.
    if (offsets.length > 0 || text.slice(0, index).trim()) offsets.push(index);
    const words = containsSeaScript(word) ? new Set(seaMixedBreakOffsets(word)) : undefined;
    let before = '';
    let at = 0;
    for (const char of word) {
      if (at > 0 && (words?.has(at) || breaks(before, char, word.charAt(at - 2)))) offsets.push(index + at);
      before = char;
      at += char.length;
    }
  }
  return offsets;
}

/** @param earlier what stands before `before`, or nothing */
function breaks(before: string, char: string, earlier: string): boolean {
  // Not before a digit (UAX #14, LB25), nor after a hyphen that begins a word.
  if (before === '-') return earlier !== '' && !/[\d-]/.test(char);
  const [last, next] = [before.codePointAt(0)!, char.codePointAt(0)!];
  return (isCjkBreakChar(last) || isCjkBreakChar(next))
    && !DEFAULT_KINSOKU_RULES.lineEndForbidden.has(last) && !DEFAULT_KINSOKU_RULES.lineStartForbidden.has(next);
}
