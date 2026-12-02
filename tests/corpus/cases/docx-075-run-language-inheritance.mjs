import { DOCX, FONT } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { langEl, line, sampleP, tableBlock } from '../lib/langspec.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// Run language (w:lang) inherited per attribute through a table style and a
// numbering level. Noto Sans Arabic changes ۴ ۶ ۷ (U+06F4, 06F6, 06F7) for
// Urdu (URD) and has no locl for Arabic. The document default has no w:bidi
// (corpus default en-GB / ja-JP).
//   A. Table style whose rPr sets w:lang w:bidi="ur-PK". A cell run carrying
//      only w:val="ar-SA" inherits the Urdu bidi language: Urdu forms. The
//      control row sets w:bidi="ar-SA" on the run: default forms.
//   B. Numbering level whose rPr sets w:lang w:bidi="ur-PK", lvlText made of
//      Arabic-Indic digits: the marker shows the Urdu forms; a marker run
//      with only w:val (the paragraph mark's rPr, which the marker also takes)
//      keeps them. Control: a level that sets w:bidi="ar-SA": default forms.
const { LINE, colStart, span } = DOCX;
const WIDTHS = [colStart(3), span(3, 4)];
const ARB = '۴ ۶ ۷';
const arabic = (lang) => r(ARB, `<w:rFonts w:cs="${FONT.arabic}"/><w:sz w:val="48"/><w:szCs w:val="48"/><w:rtl/>${langEl(lang)}`);
const cellP = (runs) => p('<w:pStyle w:val="UrduTable"/>', runs);
const rowA = (lang, a, b) => ({ lines: 2, left: cellP(arabic(lang)), right: line(a) + line(b) });

const TABLE_STYLE = '<w:style w:type="table" w:styleId="UrduBidi"><w:name w:val="Urdu bidi"/><w:basedOn w:val="TableNormal"/>'
  + '<w:rPr><w:lang w:bidi="ur-PK"/></w:rPr></w:style>'
  + '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="UrduTable"><w:name w:val="Urdu table"/><w:basedOn w:val="Normal"/></w:style>';

// B: a list whose level sets w:lang w:bidi; the marker is the level's own run.
const NUMBERING = XML_DECL + `<w:numbering ${W}>`
  + '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>'
  + `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="۴۶۷."/><w:lvlJc w:val="left"/>`
  + `<w:pPr><w:ind w:left="${span(1, 1)}" w:hanging="${span(1, 1)}"/></w:pPr>`
  + `<w:rPr><w:rFonts w:cs="${FONT.arabic}"/><w:sz w:val="48"/><w:szCs w:val="48"/><w:lang w:bidi="ur-PK"/></w:rPr></w:lvl></w:abstractNum>`
  + '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/>'
  + `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="۴۶۷."/><w:lvlJc w:val="left"/>`
  + `<w:pPr><w:ind w:left="${span(1, 1)}" w:hanging="${span(1, 1)}"/></w:pPr>`
  + `<w:rPr><w:rFonts w:cs="${FONT.arabic}"/><w:sz w:val="48"/><w:szCs w:val="48"/><w:lang w:val="ar-SA" w:bidi="ar-SA"/></w:rPr></w:lvl></w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
  + '</w:numbering>';
const item = (numId, text, markLang = '') => ({
  kind: 'raw',
  height: 2,
  xml: p(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr><w:spacing w:line="${2 * LINE}" w:lineRule="exact"/>${markLang ? `<w:rPr>${markLang}</w:rPr>` : ''}`, r(text)),
});
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, ...extra });

export default {
  id: 'docx-075',
  slug: 'run-language-inheritance',
  format: 'docx',
  title: 'Run language inheritance',
  covers: [
    'word/styles.xml|w:style@w:type=table',
    'word/styles.xml|w:style>w:rPr',
    'word/styles.xml|w:rPr>w:lang',
    'word/styles.xml|w:lang@w:bidi',
    'word/document.xml|w:tblPr>w:tblStyle',
    'word/document.xml|w:lang@w:val',
    'word/document.xml|w:lang@w:bidi',
    'word/numbering.xml|w:lvl>w:rPr',
    'word/numbering.xml|w:rPr>w:lang',
    'word/numbering.xml|w:lvl>w:lvlText',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-075',
      title: 'Run language inheritance',
      verify: [
        'Verify: each sample matches its "expect" line; the',
        'run language inherits per attribute from a table',
        'style and a numbering level. Urdu: changed ۴ ۶ ۷.',
      ],
    }),
    caption('A. Table style rPr w:lang w:bidi="ur-PK"', { at: DOCX.rowLine(2), before: 0 }),
    {
      kind: 'raw',
      height: 4,
      xml: tableBlock(WIDTHS, [
        rowA({ val: 'ar-SA' }, 'run: w:val="ar-SA" only', 'expect: Urdu forms (bidi from the style)'),
        rowA({ bidi: 'ar-SA' }, 'control: run w:bidi="ar-SA"', 'expect: default forms'),
      ]).xml.replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="UrduBidi"/>'),
    },
    caption('B. Numbering level rPr w:lang w:bidi="ur-PK"', { at: DOCX.rowLine(3), before: 0 }),
    item(1, 'level only: expect Urdu marker forms'),
    item(1, 'mark run w:val="ar-SA" only: expect Urdu forms', '<w:lang w:val="ar-SA"/>'),
    item(2, 'control, level w:bidi="ar-SA": default forms'),
  ], {
    ns: [R_NS],
    styles: TABLE_STYLE,
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
