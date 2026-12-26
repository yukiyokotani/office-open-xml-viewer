const DIGITS = '0123456789.()-';
const between = (first: number, last: number): string =>
  String.fromCharCode(...Array.from({ length: last - first + 1 }, (_, i) => first + i));

/** The numbers of the schemes that have more than European digits. Each is a
 * run of its script, a little more than the scheme writes, without
 * unassigned codes: the demand of those is every face. */
const NUMBERS: ReadonlyArray<readonly [scheme: RegExp, scalars: () => string]> = [
  [/^alphaLc/, () => between(0x61, 0x7a)],
  [/^alphaUc/, () => between(0x41, 0x5a)],
  [/^romanLc/, () => 'ivxlcdm'],
  [/^romanUc/, () => 'IVXLCDM'],
  [/^arabicDb/, () => `${between(0xff10, 0xff19)}\uff0e`],
  [/^circleNumDb/, () => between(0x2460, 0x2473)],
  [/^circleNumWdBlack/, () => between(0x2776, 0x277f)],
  [/^circleNumWdWhite/, () => between(0x2780, 0x2789)],
  [/^ea1/, () => '○一二三四五六七八九十\uff0e'],
  [/^arabic[12]/, () => `\u0623${between(0x0628, 0x063a)}${between(0x0641, 0x064a)}`],
  [/^hebrew2/, () => between(0x05d0, 0x05ea)],
  [/^thai/, () => between(0x0e01, 0x0e2e) + between(0x0e50, 0x0e59)],
  [/^hindi/, () => between(0x0905, 0x096f)],
];

/** Every scalar a list number of `scheme` (ST_TextAutonumberScheme) can be
 * written with, whatever its value: what formatAutoNum (../drawingml-text/
 * list-marker.ts) returns. Stated here, so that the font demand shares no
 * module with the renderer. */
export function listNumberScalars(scheme: string): string {
  return DIGITS + (NUMBERS.find(([pattern]) => pattern.test(scheme))?.[1]() ?? '');
}
