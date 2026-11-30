// Shared pieces of the run-language specimens (docx-067, -068, -069): a
// w:lang element, 24 pt sample runs, and a borderless table whose rows pair a
// sample with its caption. Every length comes from the grid.

import { DOCX, FONT } from './grid.mjs';
import { p, r, spacing } from './wml.mjs';

const { LINE } = DOCX;

/** <w:lang> from { val, eastAsia, bidi }; undefined attributes are omitted. */
export const langEl = (l) => (l
  ? `<w:lang${l.val ? ` w:val="${l.val}"` : ''}${l.eastAsia ? ` w:eastAsia="${l.eastAsia}"` : ''}${l.bidi ? ` w:bidi="${l.bidi}"` : ''}/>`
  : '');

/** A 24 pt sample run. opts: { lang, rtl, font } (font names the eastAsia face). */
export const sample = (text, { lang, rtl = false, font } = {}) => r(text, [
  rtl ? `<w:rFonts w:cs="${FONT.arabic}"/>` : '',
  font ? `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}"/>` : '',
  '<w:sz w:val="48"/><w:szCs w:val="48"/>',
  rtl ? '<w:rtl/>' : '',
  langEl(lang),
].join(''));

/** A paragraph of two baselines holding 24 pt runs. */
export const sampleP = (runs) => p(spacing(2 * LINE, 'exact'), runs);
/** A one-baseline caption line, 9 pt (text) or 8 pt (small). */
export const line = (text, small = false) => p(spacing(LINE, 'exact'), r(text, small ? '<w:sz w:val="16"/>' : ''));

const tc = (w, content) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${content}</w:tc>`;

/** Borderless two-column table of exact-height rows. widths: [w1, w2];
 * rows: { lines, left, right } with left and right as XML paragraph strings. */
export function specTable(widths, rows) {
  return '<w:tbl><w:tblPr>'
    + `<w:tblW w:w="${widths[0] + widths[1]}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
    + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
    + `<w:tblGrid><w:gridCol w:w="${widths[0]}"/><w:gridCol w:w="${widths[1]}"/></w:tblGrid>`
    + rows.map((row) => `<w:tr><w:trPr><w:trHeight w:val="${row.lines * LINE}" w:hRule="exact"/></w:trPr>`
      + `${tc(widths[0], row.left)}${tc(widths[1], row.right)}</w:tr>`).join('')
    + '</w:tbl>';
}

/** Table block for the composer. */
export const tableBlock = (widths, rows) => ({
  kind: 'raw', height: rows.reduce((n, row) => n + row.lines, 0), xml: specTable(widths, rows),
});
