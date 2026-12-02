// Footnote and endnote stories for the note pagination specimens
// (docx-076, docx-077): note and endnote parts with the separator stories,
// notes of any number of paragraphs, an optional continuation notice, the
// reference runs, and numbered filler lines for pages whose fill is the
// subject.

import { DOCX } from './grid.mjs';
import { WML, W } from './docx.mjs';
import { XML_DECL, esc } from './xml.mjs';

const textStyle = (id, name) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/>`
  + `<w:rPr><w:sz w:val="${DOCX.TYPE.caption.sz}"/></w:rPr></w:style>`;
const refStyle = (id, name) => `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${name}"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>`;

/** Reference styles (superscript) and note text styles (caption size). */
export const NOTES_STYLES = refStyle('FootnoteReference', 'footnote reference') + textStyle('FootnoteText', 'footnote text')
  + refStyle('EndnoteReference', 'endnote reference') + textStyle('EndnoteText', 'endnote text');

const KIND = {
  footnote: { root: 'footnotes', ref: 'FootnoteReference', text: 'FootnoteText', mark: 'footnoteRef' },
  endnote: { root: 'endnotes', ref: 'EndnoteReference', text: 'EndnoteText', mark: 'endnoteRef' },
};
const refRun = (kind, id) => `<w:r><w:rPr><w:rStyle w:val="${KIND[kind].ref}"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
export const fnRef = (id) => refRun('footnote', id);
export const enRef = (id) => refRun('endnote', id);

const notePara = (style, content) => `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${content}</w:p>`;
const t = (text) => `<w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;

/** The notes part. notes: [[id, [paragraph text, ...]]]; the first paragraph
 * starts with the note's own mark. notice: text of a continuationNotice
 * story (id 1), or none. */
export function notesXml(kind, notes, { notice } = {}) {
  const k = KIND[kind];
  const story = (type, id, body) => `<w:${kind} w:type="${type}" w:id="${id}">${body}</w:${kind}>`;
  return XML_DECL + `<w:${k.root} ${W}>`
    + story('separator', -1, '<w:p><w:r><w:separator/></w:r></w:p>')
    + story('continuationSeparator', 0, '<w:p><w:r><w:continuationSeparator/></w:r></w:p>')
    + (notice ? story('continuationNotice', 1, notePara(k.text, t(notice))) : '')
    + notes.map(([id, paras]) => `<w:${kind} w:id="${id}">`
      + paras.map((text, i) => notePara(k.text, (i ? '' : `<w:r><w:rPr><w:rStyle w:val="${k.ref}"/></w:rPr><w:${k.mark}/></w:r>`) + t(i ? text : ` ${text}`))).join('')
      + `</w:${kind}>`).join('')
    + `</w:${k.root}>`;
}

/** Package extras for the notes parts present: rels, overrides. */
export function notesParts({ footnotes, endnotes }) {
  const rels = [];
  const overrides = {};
  const parts = {};
  if (footnotes) {
    rels.push(['rIdFootnotes', 'footnotes', 'footnotes.xml']);
    overrides['word/footnotes.xml'] = `${WML}.footnotes+xml`;
    parts['word/footnotes.xml'] = footnotes;
  }
  if (endnotes) {
    rels.push(['rIdEndnotes', 'endnotes', 'endnotes.xml']);
    overrides['word/endnotes.xml'] = `${WML}.endnotes+xml`;
    parts['word/endnotes.xml'] = endnotes;
  }
  return { rels, overrides, parts };
}

/** Settings list of the special stories, as Word writes it (before w:compat). */
export const notesSettings = ({ notice = false, endnotes = false } = {}) => '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/>'
  + (notice ? '<w:footnote w:id="1"/>' : '') + '</w:footnotePr>'
  + (endnotes ? '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>' : '');

/** Runs of numbered filler lines from..to, each a line of its own. */
export function fillerRuns(from, to, what) {
  const lines = [];
  for (let n = from; n <= to; n += 1) lines.push(`Line ${n}: ${what}`);
  return [`<w:r>${lines.map((line, i) => `${i ? '<w:br/>' : ''}<w:t>${esc(line)}</w:t>`).join('')}</w:r>`];
}
