// A minimal Office theme part for specimens that resolve theme colours: the
// corpus accent is accent1, black and white are dk1 and lt1, and the fonts are
// the corpus family.

import { COLOR, FONT } from './grid.mjs';
import { XML_DECL } from './xml.mjs';

export const THEME_CT = 'application/vnd.openxmlformats-officedocument.theme+xml';
const clr = (name, rgb) => `<a:${name}><a:srgbClr val="${rgb}"/></a:${name}>`;
const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const ln = (w) => `<a:ln w="${w}"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`;
const effect = '<a:effectStyle><a:effectLst/></a:effectStyle>';

export const themePart = () => `${XML_DECL}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Corpus"><a:themeElements>`
  + `<a:clrScheme name="Corpus"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>`
  + `${clr('dk2', COLOR.ink)}${clr('lt2', COLOR.paper)}${clr('accent1', COLOR.accent)}${clr('accent2', COLOR.ink)}${clr('accent3', COLOR.accent)}`
  + `${clr('accent4', COLOR.ink)}${clr('accent5', COLOR.accent)}${clr('accent6', COLOR.ink)}${clr('hlink', COLOR.accent)}${clr('folHlink', COLOR.ink)}</a:clrScheme>`
  + `<a:fontScheme name="Corpus"><a:majorFont><a:latin typeface="${FONT.latin}"/><a:ea typeface="${FONT.eastAsia}"/><a:cs typeface="${FONT.latin}"/></a:majorFont>`
  + `<a:minorFont><a:latin typeface="${FONT.latin}"/><a:ea typeface="${FONT.eastAsia}"/><a:cs typeface="${FONT.latin}"/></a:minorFont></a:fontScheme>`
  + `<a:fmtScheme name="Corpus"><a:fillStyleLst>${solid}${solid}${solid}</a:fillStyleLst>`
  + `<a:lnStyleLst>${ln(6350)}${ln(12700)}${ln(19050)}</a:lnStyleLst><a:effectStyleLst>${effect}${effect}${effect}</a:effectStyleLst>`
  + `<a:bgFillStyleLst>${solid}${solid}${solid}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
