import { DOCX } from '../lib/grid.mjs';
import { R_NS, W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// Breaks inside header, footer and note stories (issue #2274). Each story
// holds <w:br w:type="page"/> and <w:br w:type="column"/>; the header also has
// a paragraph carrying an empty <w:pPr><w:sectPr/></w:pPr>. The body opens with
// a w:sdt whose w:docPartGallery is "Cover Pages". Breaks inside stories start
// no page or column (in the header and footnote they end the line, as in
// Word's PDFs; the footer is unmeasured), so the document keeps
// its authored two pages: the cover (sdt) on page 1, then (page break before
// the furniture) body text with a footnote on page 2.
const PAGE = '<w:r><w:br w:type="page"/></w:r>';
const COLUMN = '<w:r><w:br w:type="column"/></w:r>';
const NOTE_REF = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';
const HEADER = XML_DECL + `<w:hdr ${W}>`
  + p('', r('Header text') + PAGE + COLUMN)
  + p('<w:sectPr/>', r('Header paragraph with an empty sectPr'))
  + '</w:hdr>';
const FOOTER = XML_DECL + `<w:ftr ${W}>${p('', r('Footer text') + PAGE + COLUMN)}</w:ftr>`;
const FOOTNOTES = XML_DECL + `<w:footnotes ${W}>`
  + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
  + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
  + `<w:footnote w:id="1"><w:p><w:r>${NOTE_REF}<w:footnoteRef/></w:r>${r(' Note text')}${PAGE}${COLUMN}${r(' and after the breaks')}</w:p></w:footnote>`
  + '</w:footnotes>';
const COVER = '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/></w:docPartObj></w:sdtPr>'
  + `<w:sdtContent>${p('<w:pStyle w:val="Title"/>', r('Cover page content control'))}</w:sdtContent></w:sdt>`;

export default {
  id: 'docx-086',
  slug: 'story-breaks',
  format: 'docx',
  title: 'Breaks inside stories',
  covers: [
    'word/header1.xml|w:br@w:type=page',
    'word/header1.xml|w:br@w:type=column',
    'word/header1.xml|w:pPr>w:sectPr',
    'word/footer1.xml|w:br@w:type=page',
    'word/footer1.xml|w:br@w:type=column',
    'word/footnotes.xml|w:br@w:type=page',
    'word/footnotes.xml|w:br@w:type=column',
    'word/document.xml|w:sdtPr>w:docPartObj',
    'word/document.xml|w:docPartObj>w:docPartGallery',
    'word/document.xml|w:r>w:footnoteReference',
  ],
  parts: () => docxPackage([
    { kind: 'raw', height: 2, xml: COVER },
    ...header({
      id: 'docx-086',
      title: 'Story breaks',
      verify: [
        'Verify: two pages, as authored. The cover sdt',
        'is page 1; breaks in the header, footer and',
        'footnote do not add pages or columns.',
      ],
    }).map((b, i) => (i === 0 ? { ...b, pageBreakBefore: true } : b)),
    { kind: 'p', at: 11, cols: [1, 2], runs: [r('Body text with a footnote'), `<w:r>${NOTE_REF}<w:footnoteReference w:id="1"/></w:r>`], height: 1 },
  ], {
    ns: [R_NS],
    settings: '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>',
    firstSection: {
      refs: '<w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/>',
      headerDist: DOCX.HEADER_DIST,
      footerDist: DOCX.FOOTER_DIST,
    },
    parts: { 'word/header1.xml': HEADER, 'word/footer1.xml': FOOTER, 'word/footnotes.xml': FOOTNOTES },
    rels: [['rId3', 'header', 'header1.xml'], ['rId4', 'footer', 'footer1.xml'], ['rId5', 'footnotes', 'footnotes.xml']],
    overrides: {
      'word/header1.xml': `${WML}.header+xml`,
      'word/footer1.xml': `${WML}.footer+xml`,
      'word/footnotes.xml': `${WML}.footnotes+xml`,
    },
  }),
};
