# Cases LibreOffice cannot make

Refs #2263. LibreOffice's DOC and PPT output does not contain these
structures. Part A needs no new document; part B is only worth it where the
PDF of part A leaves the rule open.

## A. Export these public files with Word as they are

Word made all of them. Open each in Word, export it to PDF, and name the PDF
after the file. LO = LibreOffice source `sw/qa/`, POI = Apache POI
`test-data/`.

| File | Question the PDF answers |
| --- | --- |
| LO `extras/ww8export/data/tdf80635_marginRightRTL.doc`, `tdf80635_pageRightRTL.doc` | Right-to-left table with table-style borders: is the left or the right edge the style's left border? |
| LO `extras/ww8export/data/ooo92948-1.doc`, LO `extras/layout/data/tdf124601b.doc`, POI `hpsf/TestBug52372.doc` | A framed paragraph in a table cell: where is it placed, and does it move the row? |
| LO `extras/ww8export/data/tdf36711_inlineFrames.doc` | A frame with a stated distance to the text: which sides get it? |
| POI `document/Bug44603.doc` | A table style with paragraph properties: does the direct style of the cell's paragraph win? |
| LO `extras/ww8export/data/fdo68967.doc` | Row properties stored before the table style (sprmTIstd): are they kept or replaced? |
| LO `core/data/ww8/pass/fdo66692-2.doc` | Preferred width before or after a row that does not match the grid: which one is drawn? |
| LO `extras/ww8export/data/tdf124937.doc` | A default table style without a width before the row: is the default 0? |
| POI `document/Bug33519.doc`, POI `hpsf/TestSectionDictionary.doc` | A section without some margins: which value is used? Measure the header, body and footer positions. |

## B. Documents to make

Save each as "Word 97-2003 Document (*.doc)" or "PowerPoint 97-2003
Presentation (*.ppt)", then export it to PDF.

1. `doc-made-rtl-style-borders.doc` (Word). Insert a 3 x 3 table and type
   A1 to C3. Table Design > New Table Style: left border 3 pt red, right
   border 3 pt blue, top 1 pt, no inside borders. Apply it. Layout >
   Properties > Table > Table direction: "Right-to-left" (shown when an RTL
   editing language is enabled). Copy the table below and
   set that copy to left-to-right.
2. `doc-made-style-paragraph.doc` (Word). A 2 x 2 table. New Table Style >
   Format > Paragraph: centred, 24 pt before, 1.5 lines. Apply it. Leave row
   1 as it is; in row 2 set the paragraphs directly to left and 0 pt before.
3. `doc-made-cell-frame.doc` (Word). A 2 x 2 table. In A1 type two
   paragraphs. Select the first; Developer > Legacy Tools > Insert Frame (or
   the command InsertFrame). Format Frame: width exactly 1 in, horizontal
   0.5 in relative to column, vertical 0.25 in relative to paragraph, wrap
   around. Repeat in B2 with wrap none.
4. `doc-made-row-width.doc` (Word). A 3 x 3 table with autofit off. Drag only
   the left edge of row 2 inwards by 0.5 in and only the right edge of row 3
   inwards by 0.5 in.
5. `ppt-made-no-margin.ppt` (PowerPoint). One text box, five paragraphs with
   levels 1 to 5, bullets on, no ruler change. A second box with the same text
   and bullets off. PowerPoint always stores the margins of a new
   file, so its use is limited: the open case is text whose master states no
   margin, for which no public file is known.

Not possible by hand: sprmTIstd after other row properties, and a section
without margins. Word's own files in part A are the only source.
