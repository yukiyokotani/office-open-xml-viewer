import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header } from '../lib/docx.mjs';
import { NOTE_PARTS, NOTE_STYLES, footnotesXml, noteRef } from '../lib/notegrid.mjs';
import { p, r, spacing } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// #2505, mode 15; docx-145 has no compatibility mode. The line extends one
// grid line into the bottom margin. Only the second row owns a reference.
const { LIVE_W, LINE, LINES } = DOCX;
const row = (properties, content) => '<w:tr>' + properties
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const table = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + row(`<w:trPr><w:trHeight w:val="${(LINES - 10) * LINE}" w:hRule="exact"/><w:tblHeader/></w:trPr>`, p('', r('Table header')))
  + row('', p(spacing((LINES + 1) * LINE, 'exact'), r('This line carries a footnote.') + noteRef(1)))
  + '</w:tbl>';

export const headerOverFootnotedLine = ({ id, slug, title, heading, compat = true, verify }) => ({
  id,
  slug,
  format: 'docx',
  title,
  covers: [
    'word/document.xml|w:trPr>w:tblHeader',
    'word/document.xml|w:spacing@w:lineRule=exact',
    'word/document.xml|w:r>w:footnoteReference',
  ],
  parts: () => docxPackage([
    ...header({ id, title: heading, verify }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: table },
  ], {
    styles: NOTE_STYLES,
    ...NOTE_PARTS,
    parts: {
      'word/footnotes.xml': footnotesXml([[1, 'Note for the oversized line.', 'End of note.']]),
      ...(compat ? {} : { 'word/settings.xml': `${XML_DECL}<w:settings ${W}/>` }),
    },
  }),
});

export default headerOverFootnotedLine({
  id: 'docx-129',
  slug: 'header-over-footnoted-line',
  title: 'Repeated header above a footnoted line taller than the body band',
  heading: 'Table header and footnoted line',
  verify: [
    'Verify: page 2 shows the table header once.',
    'Page 3 shows the line and reference without the header.',
    'The footnote is alone on page 4.',
  ],
});
