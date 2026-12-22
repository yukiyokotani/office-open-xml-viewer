import { DOCX } from '../lib/grid.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { NOTE_PARTS, NOTE_STYLES, footnotesXml, noteRef } from '../lib/notegrid.mjs';
import { p, r } from '../lib/wml.mjs';
import { COVERING_HEADER, COVERING_REF, HEADER_REL, HEADER_TYPE } from './docx-146-row-over-covered-pages.mjs';

// A paragraph with a footnote on a page whose header covers the whole body
// band, followed by the paragraph that ends the section. The first page of the
// next section has no header (w:titlePg) and room for text and notes. ECMA-376
// §17.11 does not say where the note of such a page goes, and Word was not
// measured (#2652 fixed an error of the library here): the PDF answers it.
export default {
  id: 'docx-147',
  slug: 'footnote-on-covered-page',
  format: 'docx',
  title: 'Footnote on a page covered by the header',
  covers: [
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|w:sectPr>w:titlePg',
    'word/header1.xml|w:hdr>w:p',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-147',
      title: 'Note on a covered page',
      verify: [
        'Verify: both sentences of section 2, the note and the',
        'sentence of section 3 are all shown, each once. On',
        'which pages: compare the PDF.',
      ],
    }),
    { kind: 'section', type: 'nextPage', refs: COVERING_REF, headerDist: DOCX.HEADER_DIST },
    { kind: 'raw', xml: p('', r('Section 2: this sentence has a footnote.') + noteRef(1)) },
    { kind: 'p', text: 'Section 2: this sentence ends the section.' },
    { kind: 'section', type: 'nextPage', headerDist: DOCX.HEADER_DIST, titlePg: true },
    { kind: 'p', text: 'Section 3: a page without a header.' },
  ], {
    ns: [R_NS],
    styles: NOTE_STYLES,
    parts: {
      'word/header1.xml': COVERING_HEADER,
      'word/footnotes.xml': footnotesXml([[1, 'First paragraph of the note.', 'Second paragraph of the note.']]),
    },
    rels: [...NOTE_PARTS.rels, HEADER_REL],
    overrides: { ...NOTE_PARTS.overrides, 'word/header1.xml': HEADER_TYPE },
  }),
};
