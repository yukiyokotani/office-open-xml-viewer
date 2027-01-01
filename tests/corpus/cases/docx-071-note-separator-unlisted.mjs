import { noteSeparatorCase } from '../lib/notegrid-case.mjs';

// As docx-070, without w:footnotePr in settings.xml: Word does not use the
// separator stories then and prints its own, one single-spaced line of the
// Normal font: 12.26 pt instead of the exact 12 pt of docx-070, which moves
// the rule by 0.1 pt.
export default noteSeparatorCase({ id: 'docx-071', slug: 'note-separator-unlisted', title: 'Note separator, unlisted', listed: false });
