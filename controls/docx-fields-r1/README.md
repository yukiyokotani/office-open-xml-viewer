# STYLEREF and PAGEREF controls, round 1

Self-made; `python3 build.py` rebuilds them. Every stored field result reads
`STORED`, so a line that still shows it was not computed by Word. Fields stand
in brackets behind a label.

Export each file as it opens (no field update). Export `e-body.docx` a second
time after `ActiveDocument.Repaginate`, `ActiveDocument.Fields.Update` and
`ActiveDocument.Repaginate`, as `e-body-updated`.

| File | What it asks |
| --- | --- |
| `a-search.docx` | Which paragraph a header STYLEREF names on each page: styled text only later in the document (page 1, lines a-c), first and last (`\l`) on the page, none on the page, a paragraph that began on an earlier page (d, e), text in a cell, text box or footnote (f-h), empty paragraphs of the style (i, j, and line a on the last page), a style without text and an unknown style (k, m), a field without stored result (n), `w:fldSimple` (o), `\p` (q). |
| `b-names.docx` | Which spellings of a style name count: case, `1`, the style id, inner spaces, local names, unquoted names with spaces, aliases, linked styles, character styles (r first, s `\l`, joined runs of one style), a style named `7`, curly quotes. Page 2 has none of the styles. |
| `c-numbers.docx` | `\n`, `\r`, `\w`, `\s`, `\t` for "Chapter %1:", "%1.%2.", "(%3)", "Article %1." (upper roman), "Section %1.%2", "%3)", a bullet and an unnumbered paragraph. |
| `d-text.docx` | The text taken from a paragraph with a tab, a line break, hidden text, mixed formatting (is italic, bold or the size carried over?), a note reference, a field, tracked changes, special hyphens and a symbol; `\* MERGEFORMAT`, `\* CHARFORMAT`, `\* Upper`. |
| `e-body.docx` | Whether STYLEREF and PAGEREF in the body are computed on opening or keep the stored text, and what an update gives: `\p` on the same and another page, a lower roman section that starts at vii, `\*` formats, an unknown bookmark, another letter case, bookmarks behind a page break in their paragraph, between paragraphs, and late in a paragraph of several pages; PAGEREF in a header. |
| `f-height.docx` | A header that grows with the heading on page 2 and so pushes that heading to page 3. Which text do the headers of pages 2 and 3 show, and where does the body start? |
