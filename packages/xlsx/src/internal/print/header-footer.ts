import type { HeaderFooter, PageSetup, Run, RunFont } from '../../types.js';

/** What the codes of a header or footer stand for on one page. */
export interface PageFacts {
  readonly page: number;
  readonly pages: number;
  readonly sheet: string;
  readonly file: string;
  /** Folder of the file, with the separator at its end. */
  readonly path: string;
  /** See {@link clockFacts}. */
  readonly date: string;
  readonly time: string;
}

export interface HeaderFooterOptions {
  /** Font that holds until a code names another. */
  readonly font: { readonly name: string | null; readonly size: number };
  /** `#RRGGBB` of the theme codes, by what follows `&K` (`01+000`). The parser gives
   *  them; text of a code that is not in it keeps the default colour. */
  readonly themeColors?: { readonly [code: string]: string };
}

/** A text with its line feeds, or the place of the section's picture (`&G`). */
export type SectionRun = Run & { readonly picture?: true };
export type Sections = { readonly [side in Side]: readonly SectionRun[] };
export type Side = 'left' | 'center' | 'right';

const SIDES: { readonly [code: string]: Side } = { L: 'left', C: 'center', R: 'right' };
const FACTS: { readonly [code: string]: Exclude<keyof PageFacts, 'page' | 'pages'> } = {
  A: 'sheet', F: 'file', Z: 'path', D: 'date', T: 'time',
};
/** Where a text before the first section code belongs in Excel. */
const DEFAULT_SIDE: Side = 'center';
const MAX_FONT_SIZE = 409;
/** Characters of one text that are read; the rest is dropped. The standard sets no
 *  limit, and the time to lay a text out on every page grows with it. This is what
 *  Excel takes in a cell, far more than in a header. */
const MAX_TEXT_LENGTH = 32_767;

/** The number that `&P` prints on a page, counted from 0, of a sheet.
 *  @param automatic number of the first page if the sheet states none */
export function printedPageNumber(setup: PageSetup = {}, page: number, automatic = 1): number {
  // The file holds a negative number as its unsigned 32-bit value.
  return page + (setup.useFirstPageNumber === true ? (setup.firstPageNumber ?? 1) | 0 : automatic);
}

/** The header and the footer of a page (ECMA-376 §18.3.1.46). One that the sheet sets
 *  apart but does not state is empty; the standard falls back to the odd one, but
 *  Office does so only where `differentOddEven` is false ([MS-OE376]).
 *  `pages` ends the ids of the shapes that hold its pictures.
 *  @param page counted from 0
 *  @param sheetOfPaper the same page counted from 1 over all that is printed. In Excel
 *  it tells odd from even, and not the number that `&P` prints. */
export function headerFooterOfPage(
  settings: HeaderFooter, page: number, sheetOfPaper: number,
): { header?: string; footer?: string; pages: '' | 'EVEN' | 'FIRST' } {
  if (settings.differentFirst && page === 0) {
    return { header: settings.firstHeader, footer: settings.firstFooter, pages: 'FIRST' };
  }
  if (settings.differentOddEven && sheetOfPaper % 2 === 0) {
    return { header: settings.evenHeader, footer: settings.evenFooter, pages: 'EVEN' };
  }
  return { header: settings.oddHeader, footer: settings.oddFooter, pages: '' };
}

/** `&D` and `&T` at a moment, in UTC and as ISO 8601 writes them: the output depends
 *  neither on the time zone nor on the language of the machine. A document takes the
 *  moment once, when its export starts, so that all its pages agree. */
export function clockFacts(now: Date): Pick<PageFacts, 'date' | 'time'> {
  const [date, time] = now.toISOString().split('T');
  return { date, time: time.slice(0, 5) };
}

/** Reads the codes of a header or footer. A section given more than once goes on with
 *  its text, as the standard permits; Excel prints the parts over each other. A code that is unknown or not painted is dropped, and its text kept: the
 *  latter are `&H` (shadow) and `&O` (outline), which Excel does not print either. */
export function headerFooterSections(
  stated: string, facts: PageFacts, { font, themeColors }: HeaderFooterOptions,
): Sections {
  const text = stated.slice(0, MAX_TEXT_LENGTH);
  const sections: { [side in Side]: SectionRun[] } = { left: [], center: [], right: [] };
  let side = DEFAULT_SIDE;
  const plain = (): RunFont =>
    ({ bold: false, italic: false, underline: false, strike: false, name: font.name, size: font.size });
  let format = plain();
  const add = (value: string): void => {
    if (value) sections[side].push({ text: value.replace(/\r\n?/g, '\n'), font: { ...format } });
  };
  let at = 0;
  /** Takes what stands at the place if it has this form. */
  const take = (form: RegExp): RegExpExecArray | null => {
    form.lastIndex = at;
    const found = form.exec(text);
    if (found) at = form.lastIndex;
    return found;
  };
  while (at < text.length) {
    const code = text.indexOf('&', at);
    add(text.slice(at, code < 0 ? undefined : code));
    if (code < 0) break;
    at = code + 1;
    let found: RegExpExecArray | null;
    if ((found = take(/"([^"]*)"/y))) {
      setFont(format, found[1]);
    } else if ((found = take(/\d+/y))) {
      const size = Number(found[0]);
      if (size >= 1 && size <= MAX_FONT_SIZE) format.size = size;
    } else if ((found = take(/K(?:([0-9A-F]{6})|(\d\d[+-]\d{3}))/iy))) {
      format.color = found[1] ?? themeColors?.[found[2]];
    } else if ((found = take(/([PN])([+-]\d+)?/iy))) {
      const number = found[1].toUpperCase() === 'P' ? facts.page : facts.pages;
      add(String(number + Number(found[2] ?? 0)));
    } else {
      const letter = String.fromCodePoint(text.codePointAt(at) ?? 0).toUpperCase();
      at += letter.codePointAt(0)! > 0xffff ? 2 : 1;
      if (letter === '&') add('&');
      else if (letter === 'G') sections[side].push({ text: '', picture: true });
      else if (SIDES[letter]) [side, format] = [SIDES[letter], plain()];
      else if (FACTS[letter]) add(String(facts[FACTS[letter]]));
      else toggle(format, letter);
    }
  }
  return sections;
}

/** `name,type`; a name of `-` states none. A type in another language is not known. */
function setFont(format: RunFont, stated: string): void {
  const comma = stated.indexOf(',');
  const name = (comma < 0 ? stated : stated.slice(0, comma)).trim();
  if (name && name !== '-') format.name = name;
  const type = comma < 0 ? [] : stated.slice(comma + 1).toLowerCase().split(/\s+/).filter(Boolean);
  if (type.length === 0 || !type.every((word) => ['regular', 'bold', 'italic'].includes(word))) return;
  format.bold = type.includes('bold');
  format.italic = type.includes('italic');
}

function toggle(format: RunFont, letter: string): void {
  const script = (align: 'superscript' | 'subscript'): void => {
    if (format.vertAlign === align) delete format.vertAlign;
    else format.vertAlign = align;
  };
  const double = format.underlineStyle === 'double';
  switch (letter) {
    case 'B': format.bold = !format.bold; break;
    case 'I': format.italic = !format.italic; break;
    case 'S': format.strike = !format.strike; break;
    case 'X': script('superscript'); break;
    case 'Y': script('subscript'); break;
    // `&U` ends a double underline as well as a single one.
    case 'U':
      format.underline = !format.underline;
      delete format.underlineStyle;
      break;
    case 'E':
      format.underline = !double;
      if (double) delete format.underlineStyle;
      else format.underlineStyle = 'double';
      break;
  }
}
