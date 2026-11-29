import { noteSeparatorCase } from '../lib/notegrid-case.mjs';

// As docx-070, without w:footnotePr in settings.xml: the separator stories
// (ids -1 and 0) are found by their w:type alone. Office output is identical
// to docx-070. Regression for fix #2401 (issue #2362).
export default noteSeparatorCase({ id: 'docx-071', slug: 'note-separator-unlisted', title: 'Note separator, unlisted', listed: false });
