import { DOCX, FONT, LANG } from '../lib/grid.mjs';
import { W, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// A styles part in which no paragraph style has w:default="1" (ECMA-376
// §17.7.4.9). The style named Normal has another styleId (Base); it sets bold
// and right alignment. Word applies the style whose name is Normal to
// paragraphs that have no w:pStyle, so the lines under A are bold and end at
// the right margin. The line under B names the style Plain and stays regular
// and left aligned. A consumer that looks only for w:default, or for the
// styleId Normal, sets the lines under A like the line under B.
const STYLES = XML_DECL + `<w:styles ${W}>`
  + '<w:docDefaults>'
  + `<w:rPrDefault><w:rPr><w:rFonts w:ascii="${FONT.latin}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.latin}" w:cs="${FONT.latin}"/>`
  + `<w:sz w:val="${DOCX.TYPE.text.sz}"/><w:lang w:val="${LANG.latin}" w:eastAsia="${LANG.eastAsia}"/></w:rPr></w:rPrDefault>`
  + `<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="${DOCX.TYPE.text.leading}" w:lineRule="exact"/></w:pPr></w:pPrDefault>`
  + '</w:docDefaults>'
  + '<w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Normal"/>'
  + '<w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="Plain"/></w:style>'
  + `<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:rPr><w:sz w:val="${DOCX.TYPE.caption.sz}"/></w:rPr></w:style>`
  + '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/>'
  + `<w:pPr><w:spacing w:line="${DOCX.TYPE.title.leading}" w:lineRule="exact"/></w:pPr>`
  + `<w:rPr><w:b/><w:sz w:val="${DOCX.TYPE.title.sz}"/></w:rPr></w:style>`
  + '</w:styles>';
const caption = (text, before = 1) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before });

export default {
  id: 'docx-102',
  slug: 'normal-named-default-style',
  format: 'docx',
  title: 'Default style by the name Normal',
  covers: [
    'word/styles.xml|w:style>w:name',
    'word/styles.xml|w:style@w:type=paragraph',
    'word/styles.xml|w:pPr>w:jc',
    'word/document.xml|w:pPr>w:pStyle',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-102',
      title: 'Style named Normal',
      verify: [
        'Verify: the two lines under A are bold and end',
        'at the right margin; the line under B is',
        'regular and starts at the left margin.',
      ],
    }),
    caption('A. No paragraph style named', 0),
    { kind: 'p', lines: ['ISO 216: A4 measures 210 mm by 297 mm.'] },
    { kind: 'p', lines: ['A5 is one half of it.'] },
    caption('B. The style Plain'),
    { kind: 'p', pStyle: 'Plain', lines: ['ISO 216: A4 measures 210 mm by 297 mm.'] },
  ], { parts: { 'word/styles.xml': STYLES } }),
};
