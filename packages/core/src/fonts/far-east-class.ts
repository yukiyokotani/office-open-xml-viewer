/**
 * Office's Far East line class of a face, from the document's own record of
 * that face (never from its name).
 *
 * Word and Excel give a face in the Far East code-page class (OpenType OS/2
 * ulCodePageRange1 bits 17–20: JIS/Japan, Chinese Simplified, Korean
 * Wansung, Chinese Traditional) a 1.3 × line box (office-auto-line.ts). A
 * document records the class of every face it names:
 *
 * - WordprocessingML `w:sig@csb0` (§17.8.3.20) is ulCodePageRange1 itself.
 * - Otherwise the face's charset (`w:charset` §17.8.3.2, DrawingML `charset`
 *   §20.1.10.41 signed, SpreadsheetML `charset` §18.8.18) names the one code
 *   page the producer recorded for it: SHIFTJIS_CHARSET 128 (bit 17),
 *   HANGUL_CHARSET 129 (bit 19), GB2312_CHARSET 134 (bit 18) and
 *   CHINESEBIG5_CHARSET 136 (bit 20). JOHAB_CHARSET 130 is bit 21, outside
 *   the class. DEFAULT_CHARSET 1 stands for the character set of the system
 *   and names no code page, so it records nothing.
 *
 * A face with neither record is outside the class, the same for every name.
 * The record describes the authored face and does not identify the class
 * of a substitute.
 */

const FAR_EAST_CODE_PAGE_BITS = 0x001e0000;
const DEFAULT_CHARSET = 1;
const FAR_EAST_CHARSETS: ReadonlySet<number> = new Set([128, 129, 134, 136]);

/** The class from `w:sig@csb0` (ST_LongHexNumber: eight hexadecimal digits),
 * or undefined when the value is absent, malformed or zero (a face that
 * declares no code page at all records nothing about its class). */
export function farEastClassFromCodePages(csb0: string | null | undefined): boolean | undefined {
  if (!csb0 || !/^[0-9a-fA-F]{1,8}$/u.test(csb0.trim())) return undefined;
  const codePages = Number.parseInt(csb0.trim(), 16);
  return codePages === 0 ? undefined : (codePages & FAR_EAST_CODE_PAGE_BITS) !== 0;
}

/** The class from a charset byte (DrawingML writes it signed: -128 is 128),
 * or undefined when the value is absent, not a byte or DEFAULT_CHARSET. */
export function farEastClassFromCharset(charset: number | null | undefined): boolean | undefined {
  if (charset == null || !Number.isInteger(charset) || charset < -128 || charset > 255) return undefined;
  if (charset === DEFAULT_CHARSET) return undefined;
  return FAR_EAST_CHARSETS.has(charset & 0xff);
}

/** The class of a face from its document record: code pages first, then the
 * charset; false when the document records neither. */
export function farEastFaceClass(record: Readonly<{
  codePages?: string | null;
  charset?: number | null;
}>): boolean {
  return farEastClassFromCodePages(record.codePages)
    ?? farEastClassFromCharset(record.charset)
    ?? false;
}
