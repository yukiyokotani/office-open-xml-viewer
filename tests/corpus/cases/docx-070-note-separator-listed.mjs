import { noteSeparatorCase } from '../lib/notegrid-case.mjs';

// Footnote separator and continuation separator stories under a line grid
// (w:docGrid type lines, linePitch 360 = 18 pt), left to right and tbRl, with
// the separators listed in settings.xml (w:footnotePr). Office facts (Word for
// Windows PDFs): the separator paragraph is never grid-snapped; note lines
// snap to the pitch. lrTb: rule 2.76 pt above the separator baseline, first
// note baseline 15.96 pt after it (13.68 pt without grid). tbRl: 3.84 pt and
// 16.08 pt (14.04 pt without grid). docx-071 omits the list; the output is
// identical. Regression for fix #2401 (issue #2362).
export default noteSeparatorCase({ id: 'docx-070', slug: 'note-separator-listed', title: 'Note separator, listed', listed: true });
