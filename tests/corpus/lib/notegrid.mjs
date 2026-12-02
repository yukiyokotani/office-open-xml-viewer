// Shared pieces of the footnote separator specimens (docx-070, docx-071):
// footnotes.xml with the default separator stories and numbered notes of two
// paragraphs, and the note reference run.

import { DOCX } from './grid.mjs';
import { W, WML } from './docx.mjs';
import { XML_DECL, esc } from './xml.mjs';

export const NOTE_STYLES = '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
  + `<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="${DOCX.TYPE.caption.sz}"/></w:rPr></w:style>`;

const NOTE_REF = '<w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>';
export const noteRef = (id) => `<w:r>${NOTE_REF}<w:footnoteReference w:id="${id}"/></w:r>`;

/** notes: [[id, first paragraph text, second paragraph text]] */
export const footnotesXml = (notes) => XML_DECL + `<w:footnotes ${W}>`
  + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
  + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
  + notes.map(([id, first, second]) => `<w:footnote w:id="${id}">`
    + `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r>${NOTE_REF}<w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${esc(first)}</w:t></w:r></w:p>`
    + `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:t xml:space="preserve">${esc(second)}</w:t></w:r></w:p></w:footnote>`).join('')
  + '</w:footnotes>';

export const NOTE_PARTS = {
  rels: [['rId3', 'footnotes', 'footnotes.xml']],
  overrides: { 'word/footnotes.xml': `${WML}.footnotes+xml` },
};
